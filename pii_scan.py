#!/usr/bin/env python3
"""
pii_scan.py - 高效能資料夾級 PII 掃描工具，輸出 Excel 報告

支援檔案類型：
    - 純文字 (.txt .csv .log .md .json)
    - PDF（文字層 + 必要時才 OCR，雙階段 DPI 快篩/精修）
    - Office 開放格式 (.docx .xlsx .pptx)（XML 文字 + 內嵌圖片 OCR）
    - 圖片 (.png .jpg .jpeg .tiff .bmp)（直接 OCR）

效能設計：
    1. 分層掃描：PDF 每頁先看文字層字元數，字元數足夠就不 OCR 該頁
    2. 兩階段 DPI：OCR 頁面先用低 DPI 快篩，只有命中可疑格式的頁面才用高 DPI 重跑
    3. 內嵌圖片以內容 hash 去重，同一張圖只 OCR 一次
    4. 所有 OCR 任務彙整成單一佇列，用執行緒池跨檔案統一平行執行
    5. 增量快取：以檔案路徑+大小+mtime 當 key，未變更的檔案直接套用快取結果

用法：
    python3 pii_scan.py --input <資料夾或檔案> --output report.xlsx [--workers 8] [--incremental]
"""

import os
import re
import io
import sys
import json
import hashlib
import argparse
import tempfile
import subprocess
import zipfile
import time
from pathlib import Path
from dataclasses import dataclass, asdict
from concurrent.futures import ThreadPoolExecutor, as_completed

if not getattr(sys, 'frozen', False):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_pii import scan_text, PATTERNS, Finding  # 複用既有偵測引擎

try:
    import pymupdf as fitz
except ImportError:
    fitz = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None


TEXT_EXTS = {'.txt', '.csv', '.log', '.md', '.json'}
IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.tiff', '.tif', '.bmp'}
OFFICE_EXTS = {'.docx', '.xlsx', '.pptx'}
LEGACY_OFFICE_EXTS = {'.doc', '.ppt', '.xls'}
PDF_EXT = '.pdf'

TEXT_DENSITY_THRESHOLD = 40   # 該頁文字層字元數高於此門檻，視為文字已足夠，不需 OCR
FAST_DPI = 150
FINE_DPI = 300
OCR_LANG = 'chi_tra+eng'  # 預設不含 chi_sim：純繁體中文文件下更快、也更準（避免簡繁混淆）

EXCLUDED_DIR_NAMES = {'.git', 'node_modules', '__pycache__', '.venv', 'venv'}
MAX_FILE_SIZE_MB = 200


def sh(msg: str):
    print(f"[pii_scan] {msg}", file=sys.stderr, flush=True)


# ---------------------------------------------------------------------------
# 隨附 Tesseract 執行檔／語言包的路徑解析
#
# 打包成 PyInstaller 執行檔後，sys.executable 是最終那個 .exe / 二進位檔的路徑
# （onefile 模式下不要用 sys._MEIPASS，那是執行期間的暫存解壓目錄，程式結束就消失，
# 不適合拿來當作「隨附檔案」的位置基準）。因此一律以執行檔本身所在的資料夾為基準，
# 去找同層的 tesseract-bin/ 與 tessdata/。開發模式（直接用 python3 執行 .py）則以
# 這支程式檔案所在資料夾為基準，若找不到隨附版本就 fallback 用系統 PATH 上的 tesseract。
# ---------------------------------------------------------------------------

def _base_dir() -> str:
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _resolve_tesseract_bin() -> str:
    base = _base_dir()
    for name in ('tesseract.exe', 'tesseract'):
        candidate = os.path.join(base, 'tesseract-bin', name)
        if os.path.isfile(candidate):
            return candidate
    return 'tesseract'  # 開發環境 fallback：假設系統 PATH 上已裝好


def _resolve_tessdata_dir():
    candidate = os.path.join(_base_dir(), 'tessdata')
    return candidate if os.path.isdir(candidate) else None


TESSERACT_BIN = _resolve_tesseract_bin()
TESSDATA_DIR = _resolve_tessdata_dir()


# ---------------------------------------------------------------------------
# OCR 執行（呼叫本機或隨附的 tesseract 執行檔）
# ---------------------------------------------------------------------------

def ocr_image_bytes(img_bytes: bytes, img_ext: str = 'png') -> str:
    with tempfile.NamedTemporaryFile(suffix=f'.{img_ext}', delete=False) as tmp_in:
        tmp_in.write(img_bytes)
        tmp_in_path = tmp_in.name
    out_base = tmp_in_path + '_out'
    env = os.environ.copy()
    if TESSDATA_DIR:
        env['TESSDATA_PREFIX'] = TESSDATA_DIR
    try:
        subprocess.run(
            [TESSERACT_BIN, tmp_in_path, out_base, '-l', OCR_LANG, '--psm', '3'],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120, env=env,
        )
        txt_path = out_base + '.txt'
        if os.path.exists(txt_path):
            with open(txt_path, 'r', encoding='utf-8', errors='ignore') as f:
                return f.read()
        return ''
    except Exception:
        return ''
    finally:
        for p in (tmp_in_path, out_base + '.txt'):
            try:
                os.remove(p)
            except OSError:
                pass


def quick_has_any_pattern(text: str) -> bool:
    """輕量檢查：這段文字是否含有任何 PII regex 命中（不做 checksum/信心分級），用於決定是否需要高 DPI 重跑。"""
    for pattern in PATTERNS.values():
        if pattern.search(text):
            return True
    return False


# ---------------------------------------------------------------------------
# 任務收集：每個檔案先做「輕量分析」，產出 (a) 已確定文字 chunk (b) 待 OCR 任務
# ---------------------------------------------------------------------------

@dataclass
class OcrTask:
    file_path: str
    location: str          # 例如 "page3" 或 "image:page3_0"
    img_bytes: bytes
    img_ext: str
    dpi_stage: str          # 'fast' or 'fine'


@dataclass
class TextChunk:
    file_path: str
    location: str           # 例如 "text-layer" / "page3(OCR)" / "image:page3_0(OCR)"
    text: str


def plan_pdf(path: str, image_hash_cache: dict):
    """回傳 (text_chunks, ocr_tasks, task_meta) — task_meta 讓 OCR 完成後知道要塞回哪個 chunk。"""
    text_chunks = []
    ocr_tasks = []
    task_meta = []  # 與 ocr_tasks 一一對應: dict(location=..., kind='page'/'image', dedupe_key=...)

    if fitz is None:
        sh(f"略過 {path}：未安裝 pymupdf")
        return text_chunks, ocr_tasks, task_meta

    doc = fitz.open(path)
    zoom_fast = FAST_DPI / 72.0
    mat_fast = fitz.Matrix(zoom_fast, zoom_fast)
    zoom_fine = FINE_DPI / 72.0
    mat_fine = fitz.Matrix(zoom_fine, zoom_fine)

    seen_image_hashes_in_file = set()

    for pno in range(len(doc)):
        page = doc[pno]
        page_text = page.get_text() or ''
        loc_page = f"page{pno+1}"
        page_images = page.get_images(full=True)

        needs_text_ocr = len(page_text.strip()) < TEXT_DENSITY_THRESHOLD
        # 該頁內嵌圖片數 >=2 時，通常代表除了固定頁首/背景圖外，還夾了內容截圖
        # （例如系統畫面、Notepad截圖），單張圖片 OCR 對密集小字表格的召回率較差，
        # 所以即使文字層字數已足夠，仍額外排一次整頁高解析度 OCR 當作補強。
        likely_has_content_screenshot = len(page_images) >= 2

        if needs_text_ocr or likely_has_content_screenshot:
            dpi_stage = 'fine' if likely_has_content_screenshot else 'fast'
            render_mat = mat_fine if likely_has_content_screenshot else mat_fast
            pix = page.get_pixmap(matrix=render_mat)
            img_bytes = pix.tobytes("png")
            ocr_tasks.append(OcrTask(path, loc_page, img_bytes, 'png', dpi_stage))
            task_meta.append({'kind': 'page', 'pno': pno, 'location': loc_page,
                               'force_fine': likely_has_content_screenshot})
            if page_text.strip() and needs_text_ocr:
                text_chunks.append(TextChunk(path, f"{loc_page}(text-layer-partial)", page_text))

        if not needs_text_ocr:
            text_chunks.append(TextChunk(path, f"{loc_page}(text-layer)", page_text))

        # 內嵌圖片：以內容 hash 去重（檔案內 + 跨檔案都去重）
        for i, img in enumerate(page_images):
            xref = img[0]
            try:
                base = doc.extract_image(xref)
            except Exception:
                continue
            data = base['image']
            ext = base.get('ext', 'png')
            h = hashlib.md5(data).hexdigest()
            loc_img = f"image:{loc_page}_{i}"
            if h in seen_image_hashes_in_file:
                continue  # 同一檔案內的重複圖（例如每頁的頁首圖）只排一次
            seen_image_hashes_in_file.add(h)

            if h in image_hash_cache:
                cached_text = image_hash_cache[h]
                if cached_text:
                    text_chunks.append(TextChunk(path, f"{loc_img}(image-OCR,cached)", cached_text))
                continue

            ocr_tasks.append(OcrTask(path, loc_img, data, ext, 'fast'))
            task_meta.append({'kind': 'image', 'pno': pno, 'location': loc_img, 'hash': h})

    doc.close()
    return text_chunks, ocr_tasks, task_meta


def extract_office_text_and_images(path: str):
    """docx/xlsx/pptx: 以 zip+xml 解析文字，並抓出 media/ 內的圖片。"""
    text_parts = []
    images = []  # list of (name, bytes, ext)
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if re.search(r'/(document|sheet\d*|slide\d*)\.xml$', name) or name.endswith('.xml') and ('word/' in name or 'xl/' in name or 'ppt/' in name):
                    try:
                        xml = z.read(name).decode('utf-8', errors='ignore')
                        texts = re.findall(r'<(?:a:t|t)[^>]*>([^<]*)</(?:a:t|t)>', xml)
                        if texts:
                            text_parts.append(' '.join(texts))
                        else:
                            stripped = re.sub(r'<[^>]+>', ' ', xml)
                            if stripped.strip():
                                text_parts.append(stripped)
                    except Exception:
                        continue
                if name.startswith(('word/media/', 'xl/media/', 'ppt/media/')):
                    try:
                        data = z.read(name)
                        ext = os.path.splitext(name)[1].lstrip('.') or 'png'
                        images.append((name, data, ext))
                    except Exception:
                        continue
    except zipfile.BadZipFile:
        sh(f"無法解析（非有效 Office 開放格式檔）：{path}")
    return '\n'.join(text_parts), images


def plan_office(path: str, image_hash_cache: dict):
    text_chunks = []
    ocr_tasks = []
    task_meta = []
    text, images = extract_office_text_and_images(path)
    if text.strip():
        text_chunks.append(TextChunk(path, "document-text", text))

    seen = set()
    for name, data, ext in images:
        h = hashlib.md5(data).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        if h in image_hash_cache:
            cached_text = image_hash_cache[h]
            if cached_text:
                text_chunks.append(TextChunk(path, f"image:{name}(image-OCR,cached)", cached_text))
            continue
        ocr_tasks.append(OcrTask(path, f"image:{name}", data, ext, 'fast'))
        task_meta.append({'kind': 'office_image', 'location': f"image:{name}", 'hash': h})

    return text_chunks, ocr_tasks, task_meta


def plan_plain_text(path: str):
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            text = f.read()
        return [TextChunk(path, "text", text)], [], []
    except OSError as e:
        sh(f"讀取失敗 {path}: {e}")
        return [], [], []


def plan_image_file(path: str, image_hash_cache: dict):
    try:
        with open(path, 'rb') as f:
            data = f.read()
    except OSError as e:
        sh(f"讀取失敗 {path}: {e}")
        return [], [], []
    h = hashlib.md5(data).hexdigest()
    ext = os.path.splitext(path)[1].lstrip('.').lower()
    if ext in ('jpg',):
        ext = 'jpg'
    if h in image_hash_cache:
        cached_text = image_hash_cache[h]
        chunks = [TextChunk(path, "image(OCR,cached)", cached_text)] if cached_text else []
        return chunks, [], []
    return [], [OcrTask(path, "image", data, ext, 'fast')], [{'kind': 'image_file', 'location': 'image', 'hash': h}]


# ---------------------------------------------------------------------------
# 檔案分類與走訪
# ---------------------------------------------------------------------------

def classify_and_plan(path: str, image_hash_cache: dict):
    ext = os.path.splitext(path)[1].lower()
    if ext == PDF_EXT:
        return plan_pdf(path, image_hash_cache)
    if ext in OFFICE_EXTS:
        return plan_office(path, image_hash_cache)
    if ext in TEXT_EXTS:
        return plan_plain_text(path)
    if ext in IMAGE_EXTS:
        return plan_image_file(path, image_hash_cache)
    if ext in LEGACY_OFFICE_EXTS:
        sh(f"略過（不支援的舊版 Office 格式，需先轉檔）：{path}")
        return [], [], []
    return [], [], []  # 其他類型（執行檔、媒體檔等）略過


def walk_folder(root: str):
    root_path = Path(root)
    if root_path.is_file():
        yield str(root_path)
        return
    for dirpath, dirnames, filenames in os.walk(root_path):
        dirnames[:] = [d for d in dirnames if d not in EXCLUDED_DIR_NAMES]
        for fn in filenames:
            full = os.path.join(dirpath, fn)
            try:
                if os.path.getsize(full) > MAX_FILE_SIZE_MB * 1024 * 1024:
                    sh(f"略過（檔案過大 >{MAX_FILE_SIZE_MB}MB）：{full}")
                    continue
            except OSError:
                continue
            yield full


# ---------------------------------------------------------------------------
# 增量快取
# ---------------------------------------------------------------------------

def file_cache_key(path: str) -> str:
    st = os.stat(path)
    raw = f"{path}:{st.st_size}:{int(st.st_mtime)}"
    return hashlib.sha256(raw.encode()).hexdigest()


def load_cache(cache_path: str) -> dict:
    if cache_path and os.path.exists(cache_path):
        try:
            with open(cache_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_cache(cache_path: str, cache: dict):
    if not cache_path:
        return
    with open(cache_path, 'w', encoding='utf-8') as f:
        json.dump(cache, f, ensure_ascii=False)


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def run_scan(input_path: str, workers: int, incremental: bool, cache_path: str):
    t0 = time.time()
    file_cache = load_cache(cache_path) if incremental else {}
    image_ocr_cache: dict = {}  # md5 -> ocr text（整個 run 共用，跨檔案去重）
    new_file_cache = {}

    all_files = list(walk_folder(input_path))
    sh(f"共發現 {len(all_files)} 個檔案")

    files_to_process = []
    skipped_cached = 0
    cached_findings: list[Finding] = []

    for path in all_files:
        ext = os.path.splitext(path)[1].lower()
        if ext not in TEXT_EXTS | IMAGE_EXTS | OFFICE_EXTS | LEGACY_OFFICE_EXTS | {PDF_EXT}:
            continue
        key = file_cache_key(path)
        if incremental and key in file_cache:
            skipped_cached += 1
            new_file_cache[key] = file_cache[key]
            for d in file_cache[key].get('findings', []):
                cached_findings.append(Finding(**d))
            continue
        files_to_process.append((path, key))

    sh(f"需要處理 {len(files_to_process)} 個檔案（{skipped_cached} 個命中增量快取略過）")

    # Phase A：為每個待處理檔案建立 text chunks + OCR 任務（快速、非OCR部分）
    per_file_chunks: dict[str, list] = {}
    all_ocr_tasks: list[OcrTask] = []
    task_owner: list[tuple] = []  # (file_path, task_meta)

    for path, key in files_to_process:
        chunks, tasks, metas = classify_and_plan(path, image_ocr_cache)
        per_file_chunks.setdefault(path, []).extend(chunks)
        for task, meta in zip(tasks, metas):
            all_ocr_tasks.append(task)
            task_owner.append((path, meta))

    sh(f"共需 OCR 的頁面/圖片任務數（快篩階段）：{len(all_ocr_tasks)}")

    # Phase B-1：低 DPI 快篩 OCR（全部任務一起平行跑）
    fast_results = {}  # idx -> ocr text
    if all_ocr_tasks:
        with ThreadPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(ocr_image_bytes, t.img_bytes, t.img_ext): i
                    for i, t in enumerate(all_ocr_tasks)}
            done = 0
            for fut in as_completed(futs):
                i = futs[fut]
                fast_results[i] = fut.result()
                done += 1
                if done % 20 == 0 or done == len(all_ocr_tasks):
                    sh(f"快篩 OCR 進度：{done}/{len(all_ocr_tasks)}")

    # 決定哪些頁面需要高 DPI 重跑：
    #   - 已經是 force_fine（疑似內容截圖頁）的任務，第一輪就已經用高 DPI 渲染過，不必重跑
    #   - 其餘頁面類任務，只有快篩文字命中可疑 pattern 時才重跑高 DPI 精修
    #   - 圖片類任務不重跑，快篩已足夠判斷
    refine_indices = []
    for i, task in enumerate(all_ocr_tasks):
        text = fast_results.get(i, '')
        meta = task_owner[i][1]
        if meta['kind'] == 'page' and not meta.get('force_fine') and text and quick_has_any_pattern(text):
            refine_indices.append(i)

    sh(f"快篩後需要高DPI重跑的頁面數：{len(refine_indices)}")

    fine_results = {}
    if refine_indices and fitz is not None:
        # 針對這些頁面重新渲染高解析度圖片
        doc_cache: dict[str, 'fitz.Document'] = {}
        zoom_fine = FINE_DPI / 72.0
        mat_fine = fitz.Matrix(zoom_fine, zoom_fine)

        def render_fine(i):
            path, meta = task_owner[i]
            doc = doc_cache.get(path)
            if doc is None:
                doc = fitz.open(path)
                doc_cache[path] = doc
            page = doc[meta['pno']]
            pix = page.get_pixmap(matrix=mat_fine)
            return i, pix.tobytes("png")

        rendered = [render_fine(i) for i in refine_indices]  # 渲染本身很快，序列即可

        with ThreadPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(ocr_image_bytes, img_bytes, 'png'): i for i, img_bytes in rendered}
            done = 0
            for fut in as_completed(futs):
                i = futs[fut]
                fine_results[i] = fut.result()
                done += 1
                if done % 10 == 0 or done == len(refine_indices):
                    sh(f"精修 OCR 進度：{done}/{len(refine_indices)}")

        for doc in doc_cache.values():
            doc.close()

    # 彙整 OCR 結果回 per_file_chunks，並更新圖片快取
    for i, task in enumerate(all_ocr_tasks):
        path, meta = task_owner[i]
        final_text = fine_results.get(i) or fast_results.get(i, '')
        if i in fine_results:
            stage_label = 'OCR精修'
        elif meta.get('force_fine'):
            stage_label = 'OCR精修(直接)'
        else:
            stage_label = 'OCR快篩'
        per_file_chunks.setdefault(path, []).append(
            TextChunk(path, f"{meta['location']}({stage_label})", final_text)
        )
        if meta['kind'] in ('image', 'office_image', 'image_file'):
            image_ocr_cache[meta['hash']] = final_text

    # Phase C：套用既有偵測引擎，整理成 Finding 清單；同時寫回增量快取
    all_findings: list[Finding] = list(cached_findings)
    for path, key in files_to_process:
        chunks = per_file_chunks.get(path, [])
        file_findings: list[Finding] = []
        for chunk in chunks:
            composite_name = f"{path}::{chunk.location}"
            found = scan_text(chunk.text, composite_name)
            file_findings.extend(found)
        all_findings.extend(file_findings)
        new_file_cache[key] = {
            'path': path,
            'findings': [asdict(f) for f in file_findings],
        }

    if incremental:
        save_cache(cache_path, new_file_cache)

    elapsed = time.time() - t0
    sh(f"掃描完成，共 {len(all_findings)} 筆命中，耗時 {elapsed:.1f} 秒")
    return all_findings


# ---------------------------------------------------------------------------
# Excel 報告
# ---------------------------------------------------------------------------

CONF_COLOR = {
    '高': 'FFC7CE',
    '中高': 'FFEB9C',
    '中(需視情境判斷是否為個資)': 'FFEB9C',
    '低(檢核碼不符)': 'D9D9D9',
    '低(格式常見，易誤判)': 'D9D9D9',
}

HIGH_RISK_KINDS = {'台灣身分證號', '居留證/統一證號', '信用卡卡號'}


def parse_composite_file(file_field: str):
    if '::' in file_field:
        path, location = file_field.split('::', 1)
    else:
        path, location = file_field, ''
    return path, location


def build_excel_report(findings: list[Finding], output_path: str):
    if Workbook is None:
        sh("未安裝 openpyxl，無法產生 Excel，改輸出 JSON")
        with open(output_path + '.json', 'w', encoding='utf-8') as f:
            json.dump([asdict(x) for x in findings], f, ensure_ascii=False, indent=2)
        return

    wb = Workbook()

    # ---- 詳細命中清單 ----
    ws = wb.active
    ws.title = "詳細命中清單"
    headers = ["檔案", "位置/來源", "個資類型", "遮罩後內容", "信心等級", "檢核碼"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center")

    by_file: dict[str, list[Finding]] = {}
    for f in findings:
        path, location = parse_composite_file(f.file)
        by_file.setdefault(path, []).append(f)
        row = [path, location, f.kind, f.masked, f.confidence,
               "" if f.checksum_valid is None else ("通過" if f.checksum_valid else "不通過")]
        ws.append(row)
        fill_color = CONF_COLOR.get(f.confidence)
        if fill_color:
            for col in range(1, len(headers) + 1):
                ws.cell(row=ws.max_row, column=col).fill = PatternFill("solid", fgColor=fill_color)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
    widths = [40, 28, 16, 20, 22, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---- 摘要 ----
    ws2 = wb.create_sheet("摘要")
    ws2.append(["檔案", "總命中數", "高信心", "中高信心", "低信心", "建議人工複核"])
    for cell in ws2[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")

    for path, items in sorted(by_file.items()):
        high = sum(1 for x in items if x.confidence == '高')
        midhigh = sum(1 for x in items if x.confidence in ('中高', '中(需視情境判斷是否為個資)'))
        low = sum(1 for x in items if x.confidence.startswith('低'))
        need_review = "是" if high > 0 or any(x.kind in HIGH_RISK_KINDS for x in items) else ""
        ws2.append([path, len(items), high, midhigh, low, need_review])
        if need_review:
            for col in range(1, 7):
                ws2.cell(row=ws2.max_row, column=col).fill = PatternFill("solid", fgColor="FFC7CE")

    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:F{ws2.max_row}"
    for i, w in enumerate([50, 12, 10, 12, 10, 14], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # ---- 高風險清單 ----
    ws3 = wb.create_sheet("高風險清單")
    ws3.append(["檔案", "位置/來源", "個資類型", "遮罩後內容", "檢核碼"])
    for cell in ws3[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="C00000")

    for f in findings:
        if f.confidence == '高' and f.kind in HIGH_RISK_KINDS:
            path, location = parse_composite_file(f.file)
            ws3.append([path, location, f.kind, f.masked,
                        "" if f.checksum_valid is None else ("通過" if f.checksum_valid else "不通過")])

    ws3.freeze_panes = "A2"
    if ws3.max_row > 1:
        ws3.auto_filter.ref = f"A1:E{ws3.max_row}"
    for i, w in enumerate([40, 28, 16, 20, 10], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)
    sh(f"Excel 報告已輸出：{output_path}")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    global OCR_LANG
    parser = argparse.ArgumentParser(description="高效能資料夾級 PII 掃描 + Excel 報告")
    parser.add_argument('--input', required=True, help="要掃描的資料夾或單一檔案路徑")
    parser.add_argument('--output', default='pii_scan_report.xlsx', help="輸出的 Excel 報告路徑")
    parser.add_argument('--workers', type=int, default=max(2, (os.cpu_count() or 4) - 2), help="OCR 平行工作數")
    parser.add_argument('--incremental', action='store_true', help="啟用增量快取，只處理有變動的檔案")
    parser.add_argument('--cache-file', default=None, help="增量快取檔路徑（預設為輸出檔旁 .pii_scan_cache.json）")
    parser.add_argument('--lang', default=OCR_LANG,
                         help=f"tesseract 語言包組合，用 + 連接（預設 {OCR_LANG}）。"
                              "文件含簡體中文時可加回 chi_sim，例如 chi_tra+chi_sim+eng；"
                              "語言包越多，OCR 越慢。")
    args = parser.parse_args()
    OCR_LANG = args.lang

    cache_path = args.cache_file or (os.path.splitext(args.output)[0] + '.cache.json')

    findings = run_scan(args.input, args.workers, args.incremental, cache_path)
    build_excel_report(findings, args.output)

    sys.exit(1 if findings else 0)


if __name__ == '__main__':
    main()
