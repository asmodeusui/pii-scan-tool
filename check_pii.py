#!/usr/bin/env python3
"""
check_pii.py - 掃描檔案中是否含有個人資料（PII）

用法:
    python3 check_pii.py <檔案路徑> [檔案路徑2 ...]
    python3 check_pii.py -           # 從 stdin 讀取
    python3 check_pii.py --json <檔案路徑>   # 以 JSON 格式輸出結果

偵測項目:
    - 台灣身分證號碼（含檢核碼驗證）
    - 台灣手機號碼 / 市話
    - Email 地址
    - 信用卡卡號（含 Luhn 檢核碼驗證）
    - 台灣居留證/統一證號（ARC，格式類似身分證）
    - IP 位址（v4）
    - 台灣護照號碼（簡易格式，低信心度）

注意事項:
    - 這是規則式（regex + checksum）掃描，無法偵測「姓名」「地址」等
      非結構化個資，也可能有誤判（false positive）或漏判（false negative）。
    - 結果僅供初步篩檢參考，重要用途請搭配人工複核。
"""

import re
import sys
import json
import argparse
from dataclasses import dataclass, field


# ---------------------------------------------------------------------------
# 檢核碼邏輯
# ---------------------------------------------------------------------------

_TW_ID_LETTER_MAP = {
    'A': 10, 'B': 11, 'C': 12, 'D': 13, 'E': 14, 'F': 15, 'G': 16, 'H': 17,
    'I': 34, 'J': 18, 'K': 19, 'L': 20, 'M': 21, 'N': 22, 'O': 35, 'P': 23,
    'Q': 24, 'R': 25, 'S': 26, 'T': 27, 'U': 28, 'V': 29, 'W': 32, 'X': 30,
    'Y': 31, 'Z': 33,
}


def is_valid_tw_id(id_str: str) -> bool:
    """驗證台灣身分證號（1 個大寫字母 + 9 個數字）的檢核碼。"""
    id_str = id_str.strip().upper()
    if not re.fullmatch(r'[A-Z][12]\d{8}', id_str):
        return False
    n = _TW_ID_LETTER_MAP.get(id_str[0])
    if n is None:
        return False
    d1, d2 = divmod(n, 10)
    digits = [d1, d2] + [int(c) for c in id_str[1:]]
    weights = [1, 9, 8, 7, 6, 5, 4, 3, 2, 1]
    total = sum(d * w for d, w in zip(digits, weights))
    return total % 10 == 0


def is_valid_tw_arc(id_str: str) -> bool:
    """驗證新式居留證/新式統一證號（2 個英文字母開頭的 10 碼）或舊式（1 字母+1 數字性別碼+8 碼）。
    舊式居留證沿用與身分證相同的檢核規則，僅第二碼允許 0(無性別別/外國人) 1 2，本函式採寬鬆檢查。
    """
    id_str = id_str.strip().upper()
    if re.fullmatch(r'[A-Z][A-D0-9]\d{8}', id_str) and id_str[0] in _TW_ID_LETTER_MAP:
        n = _TW_ID_LETTER_MAP[id_str[0]]
        d1, d2 = divmod(n, 10)
        digits = [d1, d2] + [int(c) for c in id_str[1:]]
        weights = [1, 9, 8, 7, 6, 5, 4, 3, 2, 1]
        total = sum(d * w for d, w in zip(digits, weights))
        return total % 10 == 0
    return False


def luhn_checksum(number: str) -> bool:
    """信用卡 Luhn 演算法檢核。"""
    digits = [int(c) for c in number if c.isdigit()]
    if len(digits) < 12:
        return False
    checksum = 0
    reversed_digits = digits[::-1]
    for i, d in enumerate(reversed_digits):
        if i % 2 == 1:
            d *= 2
            if d > 9:
                d -= 9
        checksum += d
    return checksum % 10 == 0


# ---------------------------------------------------------------------------
# 規則定義
# ---------------------------------------------------------------------------

PATTERNS = {
    "台灣身分證號": re.compile(r'\b[A-Za-z][12]\d{8}\b'),
    "台灣手機號碼": re.compile(r'\b09\d{2}[-\s]?\d{3}[-\s]?\d{3}\b'),
    "台灣市話": re.compile(r'\b0[2-8]\d?[-\s]?\d{3,4}[-\s]?\d{4}\b'),
    "Email": re.compile(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b'),
    "信用卡卡號": re.compile(r'\b(?:\d[ -]?){13,19}\b'),
    "IPv4位址": re.compile(r'\b(?:(?:25[0-5]|2[0-4]\d|1\d{2}|[1-9]?\d)\.){3}(?:25[0-5]|2[0-4]\d|1\d{2}|[1-9]?\d)\b'),
    "台灣護照號碼(低信心)": re.compile(r'\b\d{9}\b'),
}


def mask(value: str) -> str:
    """遮罩顯示，避免掃描報告本身外洩完整個資。"""
    v = re.sub(r'\s', '', value)
    if len(v) <= 4:
        return '*' * len(v)
    return v[:2] + '*' * (len(v) - 4) + v[-2:]


@dataclass
class Finding:
    file: str
    line_no: int
    kind: str
    raw: str
    masked: str
    confidence: str
    checksum_valid: bool | None = None


def scan_text(text: str, filename: str) -> list[Finding]:
    findings: list[Finding] = []
    seen = set()  # 避免同一個值在同一類別重複計入（例如身分證號同時符合護照規則）

    lines = text.splitlines()
    for line_no, line in enumerate(lines, start=1):
        for kind, pattern in PATTERNS.items():
            for m in pattern.finditer(line):
                raw = m.group(0)
                key = (kind, line_no, raw)
                if key in seen:
                    continue

                confidence = "高"
                checksum_valid = None

                if kind == "台灣身分證號":
                    checksum_valid = is_valid_tw_id(raw)
                    if not checksum_valid:
                        # 檢核碼不符，可能不是真的身分證號，降級為低信心並交給 ARC 規則判斷
                        if is_valid_tw_arc(raw):
                            kind = "居留證/統一證號"
                            checksum_valid = True
                        else:
                            confidence = "低(檢核碼不符)"

                elif kind == "信用卡卡號":
                    digits_only = re.sub(r'[ -]', '', raw)
                    if not (13 <= len(digits_only) <= 19):
                        continue
                    checksum_valid = luhn_checksum(digits_only)
                    if not checksum_valid:
                        confidence = "低(檢核碼不符)"

                elif kind == "台灣護照號碼(低信心)":
                    # 純 9 位數字，極易誤判（例如一般編號、金額），降為低信心，
                    # 且若已被身分證規則吃掉就跳過
                    if any(f.raw == raw and f.line_no == line_no and f.kind == "台灣身分證號"
                           for f in findings):
                        continue
                    confidence = "低(格式常見，易誤判)"

                elif kind in ("台灣手機號碼", "台灣市話"):
                    confidence = "中高"

                elif kind == "IPv4位址":
                    confidence = "中(需視情境判斷是否為個資)"

                seen.add(key)
                findings.append(Finding(
                    file=filename,
                    line_no=line_no,
                    kind=kind,
                    raw=raw,
                    masked=mask(raw),
                    confidence=confidence,
                    checksum_valid=checksum_valid,
                ))
    return findings


def scan_file(path: str) -> list[Finding]:
    if path == '-':
        text = sys.stdin.read()
        name = "<stdin>"
    else:
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            text = f.read()
        name = path
    return scan_text(text, name)


def print_human_report(all_findings: list[Finding]):
    if not all_findings:
        print("✅ 未偵測到可辨識的個資格式。（規則式掃描，仍可能有漏判）")
        return

    by_kind: dict[str, int] = {}
    for f in all_findings:
        by_kind[f.kind] = by_kind.get(f.kind, 0) + 1

    print(f"⚠️  共偵測到 {len(all_findings)} 筆可疑個資：\n")
    print(f"{'檔案':<20} {'行號':<6} {'類型':<16} {'遮罩後內容':<20} {'信心度'}")
    print("-" * 90)
    for f in all_findings:
        print(f"{f.file:<20} {f.line_no:<6} {f.kind:<16} {f.masked:<20} {f.confidence}")

    print("\n類型統計：")
    for kind, count in sorted(by_kind.items(), key=lambda x: -x[1]):
        print(f"  - {kind}: {count} 筆")

    print("\n⚠️  提醒：此工具僅為規則式初步篩檢（regex + 檢核碼），"
          "無法偵測姓名、地址等非結構化個資，請勿作為唯一判斷依據。")


def main():
    parser = argparse.ArgumentParser(description="掃描檔案中是否含有個人資料（PII）")
    parser.add_argument('files', nargs='+', help="要掃描的檔案路徑，使用 - 表示從 stdin 讀取")
    parser.add_argument('--json', action='store_true', help="以 JSON 格式輸出結果")
    args = parser.parse_args()

    all_findings: list[Finding] = []
    for path in args.files:
        try:
            all_findings.extend(scan_file(path))
        except FileNotFoundError:
            print(f"❌ 找不到檔案：{path}", file=sys.stderr)
            sys.exit(1)
        except OSError as e:
            print(f"❌ 讀取檔案失敗：{path} ({e})", file=sys.stderr)
            sys.exit(1)

    if args.json:
        print(json.dumps([f.__dict__ for f in all_findings], ensure_ascii=False, indent=2))
    else:
        print_human_report(all_findings)

    sys.exit(1 if all_findings else 0)


if __name__ == '__main__':
    main()
