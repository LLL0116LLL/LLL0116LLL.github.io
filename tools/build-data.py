#!/usr/bin/env python3
"""把 书.xlsx + 排名.csv 转成网站用的 data.json。

用法（在仓库根目录执行一条命令即可）：
    python3 tools/build-data.py

以后更新藏书时：改完 书.xlsx / 排名.csv 后运行上面这条命令，
把生成的 data.json 和源文件一起提交即可。页面只读 data.json，
不再需要在浏览器里解析 Excel/CSV。

依赖：openpyxl（pip install openpyxl）。

单元格与页面元素的对应关系在 tools/mapping.json 里（[工作表, 单元格, 元素id, 格式]）。
如果 Excel 里增删了行导致数据错位，改 mapping.json 里对应的单元格地址即可；
脚本会对取不到值的映射打印警告，不会静默出错。
"""
import csv
import json
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "书.xlsx"
CSV_FILE = ROOT / "排名.csv"
MAPPING = ROOT / "tools" / "mapping.json"
READING_FILE = ROOT / "reading-records.json"
OUT = ROOT / "data.json"


def js_str(v):
    """复刻 JS 把值赋给 textContent 时的字符串形式。"""
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e21:
            return str(int(v))
        return repr(v)
    return str(v)


def fmt_number(v):
    """复刻 JS Number(v).toLocaleString('en-US')：千分位，最多 3 位小数。"""
    d = Decimal(str(float(v))).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
    s = f"{d:,.3f}".rstrip("0").rstrip(".")
    return s if s not in ("-0", "") else "0"


def fmt_fixed(v, digits):
    """复刻 JS Number(v).toFixed(digits)。"""
    q = Decimal(1).scaleb(-digits)
    d = Decimal(str(float(v))).quantize(q, rounding=ROUND_HALF_UP)
    return f"{d:.{digits}f}"


def apply_fmt(v, fmt):
    if fmt is None:
        return js_str(v)
    if fmt == "number":
        return fmt_number(v)
    if fmt == "fixed1":
        return fmt_fixed(v, 1)
    if fmt == "fixed2":
        return fmt_fixed(v, 2)
    if fmt == "stripSpace":
        return re.sub(r"\s", "", str(v))
    raise ValueError(f"未知格式: {fmt}")


def day_of_year(s):
    m, d = [int(x) for x in re.sub(r"\s", "", str(s)).split("/")]
    days = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    return days[m - 1] + d


def main():
    try:
        import openpyxl
    except ImportError:
        sys.exit("缺少 openpyxl，请先运行: pip install openpyxl")

    wb = openpyxl.load_workbook(XLSX, data_only=True)
    mapping = json.loads(MAPPING.read_text(encoding="utf-8"))

    values = {}
    warnings = []
    for sheet_name, addr, element_id, fmt in mapping:
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else None
        if ws is None:
            warnings.append(f"工作表不存在: {sheet_name}（元素 {element_id}）")
            continue
        v = ws[addr].value
        if v is None:
            warnings.append(f"单元格为空: {sheet_name}!{addr}（元素 {element_id}）")
            continue
        values[element_id] = apply_fmt(v, fmt)

    def cell(sheet_name, addr):
        return wb[sheet_name][addr].value

    # ---- 特殊计算（原 excel-loader.js 里的非 setCell 逻辑） ----
    total_price = cell("统计", "C13")
    total_books = cell("统计", "D10")
    if total_price is not None and total_books:
        values["priceAllAvg"] = fmt_fixed(total_price / total_books, 1)

    hardware = sum(
        float(cell("统计", a) or 0)
        for a in ("C14", "C15", "C16", "C17", "C18", "C19")
    )
    values["grandHardwareCost"] = fmt_number(hardware)

    read_books = cell("读书记录", "E2")
    read_words = cell("读书记录", "I2")
    read_pages = cell("读书记录", "M2")
    if read_books is not None:
        values["readTotalBooks"] = js_str(read_books)
    if read_words is not None:
        values["readTotalWords"] = js_str(read_words)
    if read_pages is not None:
        values["readTotalPages"] = js_str(read_pages)
        values["readAvgPages"] = fmt_fixed(read_pages / 504, 2)
    if read_words is not None:
        values["readAvgWordsSub"] = fmt_fixed(read_words / 504, 2)

    for prefix, row in (("read25", 12), ("read26", 26)):
        pages = cell("读书记录", f"D{row}")
        words = cell("读书记录", f"E{row}")
        books = cell("读书记录", f"B{row}")
        avg_pages = cell("读书记录", f"D{row + 1}")
        avg_words = cell("读书记录", f"E{row + 1}")
        if pages is not None:
            values[f"{prefix}Pages"] = fmt_fixed(pages, 0)
        if words is not None:
            values[f"{prefix}Words"] = fmt_fixed(words, 1)
        if books is not None:
            values[f"{prefix}Books"] = fmt_fixed(books, 0)
        if avg_pages is not None:
            values[f"{prefix}AvgPages"] = fmt_fixed(avg_pages, 2)
        if avg_words is not None:
            values[f"{prefix}AvgWords"] = fmt_fixed(avg_words, 2)

    # ---- 阅读甘特条位置 ----
    bar_specs = [
        ("g25bar1", 6), ("g25bar2", 7), ("g25bar3", 8),
        ("g25bar4a", 9), ("g25bar4b", 10), ("g25bar5", 11),
        ("g26bar1", 17), ("g26bar2", 18), ("g26bar3", 19),
        ("g26bar4a", 20), ("g26bar4b", 21), ("g26bar5a", 22),
        ("g26bar5b", 23), ("g26bar6", 24), ("g26bar7", 25),
    ]
    bars = {}
    for bar_id, row in bar_specs:
        start = cell("读书记录", f"F{row}")
        end = cell("读书记录", f"H{row}")
        if not start or not end:
            warnings.append(f"甘特条日期缺失: {bar_id}（读书记录 F{row}/H{row}）")
            continue
        s, e = day_of_year(start), day_of_year(end)
        if e < s:
            warnings.append(f"甘特条日期倒置: {bar_id}")
            continue
        bars[bar_id] = {
            "left": f"{(s - 1) / 365 * 100}%",
            "width": f"{(e - s + 1) / 365 * 100}%",
        }

    # ---- 阅读记录以 reading-records.json 为唯一维护源，避免旧工作簿缓存覆盖新年度 ----
    reading = json.loads(READING_FILE.read_text(encoding="utf-8"))
    total = reading["total"]
    values.update({
        "readTotalBooks": str(total["books"]),
        "readTotalPages": str(total["pages"]),
        "readTotalWords": f'{total["words"]:.1f}',
        "readAvgPages": f'{total["avgPages"]:.2f}',
        "readAvgWordsSub": f'{total["avgWords"]:.2f}',
    })
    bars = {}
    for year, year_data in reading["years"].items():
        yy = year[-2:]
        summary = year_data["summary"]
        values.update({
            f"read{yy}Books": str(summary["books"]),
            f"read{yy}Pages": str(summary["pages"]),
            f"read{yy}Words": f'{summary["words"]:.1f}',
            f"read{yy}AvgPages": f'{summary["avgPages"]:.2f}',
            f"read{yy}AvgWords": f'{summary["avgWords"]:.2f}',
        })
        for index, record in enumerate(year_data["records"], 1):
            prefix = f"g{yy}book{index}"
            values[f"{prefix}Name"] = record["name"]
            values[f"{prefix}Pages"] = str(record["pages"])
            values[f"{prefix}Words"] = str(record["words"])
            values[f"{prefix}Status"] = record.get("status", "已读完")
            for segment, (start, end, bar_id) in enumerate(record["periods"]):
                values[f"{prefix}Date{segment * 2 + 1}"] = start
                values[f"{prefix}Date{segment * 2 + 2}"] = end
                s, e = day_of_year(start), day_of_year(end)
                if e < s:
                    warnings.append(f"甘特条日期倒置: {bar_id}")
                    continue
                bars[bar_id] = {
                    "left": f"{(s - 1) / 365 * 100}%",
                    "width": f"{(e - s + 1) / 365 * 100}%",
                }

    # ---- 排行榜（排名.csv） ----
    ranking = []
    with CSV_FILE.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            if not any((v or "").strip() for v in row.values()):
                continue
            green_raw = str(row.get("是否绿底") or "").strip().lower()
            ranking.append({
                "no": row.get("序号") or "",
                "name": row.get("书") or "",
                "vol": row.get("分册") or "",
                "nat": row.get("国籍") or "",
                "author": row.get("作者") or "",
                "words": row.get("字数-w") or 0,
                "pages": row.get("页数") or 0,
                "price": row.get("价格") or 0,
                "wpp": row.get("每页字数") or 0,
                "ppw": row.get("每个字价格") or 0,
                "wRatio": row.get("字数占比") or 0,
                "pRatio": row.get("页数占比") or 0,
                "prRatio": row.get("价格占比") or 0,
                "wppRatio": row.get("每页字数占比") or 0,
                "ppwRatio": row.get("每个字价格占比") or 0,
                "total": row.get("总比例") or 0,
                "rank": row.get("排名") or 0,
                "edgeType": row.get("刷边类型") or "",
                "leatherType": row.get("皮类型") or "",
                "readStatus": row.get("是否已读") or "",
                "green": green_raw in ("true", "1", "是", "yes", "绿色", "绿"),
            })

    data = {"values": values, "bars": bars, "ranking": ranking}
    OUT.write_text(
        json.dumps(data, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )
    print(f"已生成 {OUT.name}: {len(values)} 个数值, {len(bars)} 个甘特条, "
          f"{len(ranking)} 条排行, {OUT.stat().st_size / 1024:.0f} KB")
    if warnings:
        print(f"警告 {len(warnings)} 条（对应位置页面会保留占位符）:")
        for w in warnings[:20]:
            print("  -", w)
        if len(warnings) > 20:
            print(f"  ……其余 {len(warnings) - 20} 条略")


if __name__ == "__main__":
    main()
