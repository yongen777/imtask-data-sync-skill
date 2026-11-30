#!/usr/bin/env python3
"""通用三方报表清洗与字段映射工具。

把包含顶部大标题、不规范列名、手机号空格/科学计数法、空行或合计行的原始 CSV/XLSX，
按 mapping.json 自动清洗成 IMTask 可直接消费的标准 UTF-8 CSV。
"""
import argparse
import csv
import json
import re
from decimal import Decimal, InvalidOperation
from pathlib import Path

PHONE_RE = re.compile(r"1[3-9]\d{9}")


def clean_phone(val: str) -> str:
    s = str(val or "").strip()
    if re.fullmatch(r"\d+(?:\.\d+)?[eE][+-]?\d+", s):
        try:
            number = Decimal(s)
        except InvalidOperation:
            return ""
        if number.adjusted() not in (10, 12) or number != number.to_integral_value():
            return ""
        s = str(int(number))
    if s.endswith(".0"):
        s = s[:-2]
    digits = re.sub(r"[^0-9]", "", s)
    if digits.startswith("86") and len(digits) == 13:
        digits = digits[2:]
    return digits


def load_raw_rows(path: Path) -> list[list[str]]:
    ext = path.suffix.lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                with path.open("r", encoding=enc, newline="") as f:
                    return [[str(c or "").strip() for c in row] for row in csv.reader(f)]
            except UnicodeDecodeError:
                continue
        raise ValueError(f"无法识别 CSV 编码: {path}")
    if ext == ".xlsx":
        try:
            import openpyxl
        except ImportError:
            raise ValueError("处理 XLSX 需要 openpyxl，请用任务所用的 Python 执行 pip install openpyxl") from None
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            return [[("" if c is None else str(c).strip()) for c in row]
                    for row in wb.active.iter_rows(values_only=True)]
        finally:
            wb.close()
    raise ValueError(f"不支持的文件格式: {ext}")


def find_header_row(rows: list[list[str]], source_cols: list[str]) -> int:
    wanted = set(source_cols)
    for idx, row in enumerate(rows):
        row_set = {c.strip() for c in row if c.strip()}
        if wanted.issubset(row_set):
            return idx
    raise ValueError(f"未找到完整表头，期望包含列: {sorted(wanted)}")


def normalize(input_path: Path, mapping_path: Path, output_path: Path) -> int:
    cfg = json.loads(mapping_path.read_text(encoding="utf-8"))
    # mapping: {"目标列名": "源表列名", ...}，例如 {"手机号": "联系电话", "姓名": "员工姓名", "测试值": "今日进度说明"}
    col_map: dict[str, str] = cfg["columns"]
    phone_target = cfg.get("phone_column", "手机号")
    skip_keywords = set(cfg.get("skip_first_col_keywords", ["合计", "总计", "小计", "汇总"]))

    rows = load_raw_rows(input_path)
    hdr_idx = find_header_row(rows, list(col_map.values()))
    header = [c.strip() for c in rows[hdr_idx]]
    idx_by_name = {name: i for i, name in enumerate(header)}

    target_cols = list(col_map.keys())
    cleaned = []
    for row in rows[hdr_idx + 1:]:
        if not any(c.strip() for c in row):
            continue
        first_non_empty = next((c.strip() for c in row if c.strip()), "")
        if first_non_empty in skip_keywords:
            continue
        out_row = {}
        for tgt, src in col_map.items():
            pos = idx_by_name[src]
            val = row[pos].strip() if pos < len(row) else ""
            if tgt == phone_target:
                val = clean_phone(val)
            out_row[tgt] = val
        if phone_target in out_row and not PHONE_RE.fullmatch(out_row[phone_target]):
            continue
        cleaned.append([out_row[t] for t in target_cols])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = output_path.with_suffix(output_path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(target_cols)
        w.writerows(cleaned)
    tmp.replace(output_path)
    return len(cleaned)


def main():
    ap = argparse.ArgumentParser(description="清洗三方导出表格并映射为 IMTask 标准 CSV")
    ap.add_argument("--input", required=True, help="原始 CSV/XLSX 文件路径")
    ap.add_argument("--mapping", required=True, help="字段映射 JSON 配置文件路径")
    ap.add_argument("--output", required=True, help="清洗后输出 CSV 路径")
    args = ap.parse_args()
    count = normalize(Path(args.input), Path(args.mapping), Path(args.output))
    print(json.dumps({"ok": True, "rows": count, "output": str(Path(args.output).resolve())}, ensure_ascii=False))


if __name__ == "__main__":
    main()
