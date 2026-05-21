"""
Task 2: 整理未归档的工人进场承诺书与个人工资卡保管承诺书
===========================================================
模拟50名工人的两份承诺书签署记录，筛选未归档项并输出清单

三种运行模式:
  python task2_commitment.py             模拟数据（练习）
  python task2_commitment.py -t          生成空模板
  python task2_commitment.py -i data.csv 从真实数据读取
"""
import csv
import random
import datetime
import argparse
from pathlib import Path
from collections import defaultdict, Counter

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("请先安装 openpyxl: pip install openpyxl")
    exit(1)

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "data" / "commitment_letters"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "templates"
TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = [
    "序号", "姓名", "身份证号", "工种", "进场日期",
    "承诺书类型", "签署日期", "是否归档", "归档日期", "备注",
]


# ─────────────────────────── 参数解析 & 数据接口 ───────────────────────────
def parse_args():
    parser = argparse.ArgumentParser(
        description="Task 2: 整理未归档承诺书",
        epilog="示例: python %(prog)s -t  |  python %(prog)s -i data.csv  |  python %(prog)s (模拟)",
    )
    parser.add_argument("-t", "--template", action="store_true",
                        help="生成空模板 CSV，填数据后运行 --input")
    parser.add_argument("-i", "--input",
                        help="从 CSV/Excel 读取真实承诺书记录")
    return parser.parse_args()


def generate_template():
    """生成空模板"""
    tpl = TEMPLATES_DIR / "task2_承诺书模板.csv"
    with open(tpl, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS)
        # 5行示例
        for i in range(5):
            writer.writerow([
                i + 1, "", "", "", "",
                "工人进场承诺书", "", "是", "", "",
            ])
    print(f"模板已生成: {tpl}")
    print("字段: " + ", ".join(HEADERS))
    print("填写后运行: python task2_commitment.py -i <模板文件>")


def read_input_data(filepath: str) -> tuple:
    """从 CSV/Excel 读取真实记录，返回 (全部记录, 未归档列表)"""
    ext = Path(filepath).suffix.lower()
    records = []

    if ext == ".csv":
        with open(filepath, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                records.append({
                    "序号": int(row.get("序号", 0)),
                    "姓名": row.get("姓名", ""),
                    "身份证号": row.get("身份证号", ""),
                    "工种": row.get("工种", ""),
                    "进场日期": datetime.datetime.strptime(row["进场日期"], "%Y-%m-%d").date(),
                    "承诺书类型": row.get("承诺书类型", ""),
                    "签署日期": datetime.datetime.strptime(row["签署日期"], "%Y-%m-%d").date(),
                    "是否归档": row.get("是否归档", "否"),
                    "归档日期": row.get("归档日期", "—"),
                    "备注": row.get("备注", ""),
                })
    else:
        print(f"不支持: {ext}，请使用 CSV")
        exit(1)

    print(f"从 {filepath} 读取了 {len(records)} 条记录")
    unarchived = [r for r in records if r["是否归档"] == "否"]
    return records, unarchived


# ─────────────────────────── 生成模拟数据 ───────────────────────────
TRADES = [
    "钢筋工", "木工", "混凝土工", "砌筑工", "架子工",
    "电工", "焊工", "水暖工", "油漆工", "普工",
    "塔吊司机", "信号工", "抹灰工", "防水工", "安装工",
]


def mock_id_number(worker_id: int) -> str:
    area = random.choice(["110101", "320102", "440301", "510108", "420106"])
    birth = random.choice(["1975", "1982", "1988", "1990", "1993", "1995", "1998", "2000"])
    birth += f"{random.randint(1, 12):02d}{random.randint(1, 28):02d}"
    seq = f"{worker_id:03d}"
    return f"{area}{birth}{seq}{random.randint(0, 9)}"


def mock_phone() -> str:
    prefixes = ["138", "139", "150", "151", "152", "156", "158", "159", "186", "188"]
    return f"{random.choice(prefixes)}{random.randint(10000000, 99999999)}"


def generate_mock_data() -> tuple:
    """生成模拟的工人和承诺书数据"""
    random.seed(123)
    workers = []
    for i in range(1, 51):
        entry_date = datetime.date(2025, 1, 1) + datetime.timedelta(days=random.randint(0, 120))
        workers.append({
            "序号": i, "姓名": f"工人{i:03d}",
            "身份证号": mock_id_number(i), "联系电话": mock_phone(),
            "工种": random.choice(TRADES), "进场日期": entry_date,
        })

    records = []
    for w in workers:
        for doc_type in ["工人进场承诺书", "个人工资卡保管承诺书"]:
            sign_date = w["进场日期"] + datetime.timedelta(days=random.randint(-2, 7))
            if sign_date > datetime.date(2025, 12, 31):
                sign_date = datetime.date(2025, 12, 31)

            archived = random.random() < 0.70
            archive_date = None
            if archived:
                archive_date = sign_date + datetime.timedelta(days=random.randint(1, 15))
                if archive_date > datetime.date(2025, 12, 31):
                    archive_date = datetime.date(2025, 12, 31)

            records.append({
                "序号": w["序号"], "姓名": w["姓名"],
                "身份证号": w["身份证号"], "工种": w["工种"],
                "进场日期": w["进场日期"], "承诺书类型": doc_type,
                "签署日期": sign_date,
                "是否归档": "是" if archived else "否",
                "归档日期": archive_date.strftime("%Y-%m-%d") if archive_date else "—",
                "备注": "" if archived else "未归档，请联系工人补交",
            })

    unarchived = [r for r in records if r["是否归档"] == "否"]
    return records, unarchived


# ─────────────────────────── Excel 输出 ───────────────────────────
def write_excel(commitment_records, unarchived):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="C55A11", end_color="C55A11", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    data_font = Font(name="微软雅黑", size=10)
    center_align = Alignment(horizontal="center", vertical="center")
    unarchived_fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
    archived_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    col_widths = [8, 10, 22, 12, 14, 22, 14, 10, 14, 24]

    # Sheet 1: 全部记录
    ws_all = wb.create_sheet("全部承诺书")
    for col, h in enumerate(HEADERS, 1):
        cell = ws_all.cell(row=1, column=col, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = header_align; cell.border = thin_border
    for col, w in enumerate(col_widths, 1):
        ws_all.column_dimensions[get_column_letter(col)].width = w

    for row_idx, rec in enumerate(commitment_records, 2):
        values = [
            rec["序号"], rec["姓名"], rec["身份证号"], rec["工种"],
            rec["进场日期"].strftime("%Y-%m-%d"),
            rec["承诺书类型"], rec["签署日期"].strftime("%Y-%m-%d"),
            rec["是否归档"], rec["归档日期"], rec["备注"],
        ]
        for col, val in enumerate(values, 1):
            cell = ws_all.cell(row=row_idx, column=col, value=val)
            cell.font = data_font; cell.alignment = center_align; cell.border = thin_border
        fill = unarchived_fill if rec["是否归档"] == "否" else archived_fill
        for col in range(1, len(HEADERS) + 1):
            ws_all.cell(row=row_idx, column=col).fill = fill
    ws_all.freeze_panes = "A2"
    ws_all.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{len(commitment_records) + 1}"

    # Sheet 2: 未归档清单
    ws_ua = wb.create_sheet("未归档清单")
    ua_fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    for col, h in enumerate(HEADERS, 1):
        cell = ws_ua.cell(row=1, column=col, value=h)
        cell.font = header_font; cell.fill = ua_fill
        cell.alignment = header_align; cell.border = thin_border
    for col, w in enumerate(col_widths, 1):
        ws_ua.column_dimensions[get_column_letter(col)].width = w
    for row_idx, rec in enumerate(unarchived, 2):
        for col, val in enumerate([
            rec["序号"], rec["姓名"], rec["身份证号"], rec["工种"],
            rec["进场日期"].strftime("%Y-%m-%d"),
            rec["承诺书类型"], rec["签署日期"].strftime("%Y-%m-%d"),
            rec["是否归档"], rec["归档日期"], rec["备注"],
        ], 1):
            cell = ws_ua.cell(row=row_idx, column=col, value=val)
            cell.font = data_font; cell.alignment = center_align
            cell.border = thin_border; cell.fill = unarchived_fill
    ws_ua.freeze_panes = "A2"

    # Sheet 3: 统计
    ws_stats = wb.create_sheet("归档统计")
    stats_headers = ["承诺书类型", "总份数", "已归档", "未归档", "归档率(%)"]
    for col, h in enumerate(stats_headers, 1):
        cell = ws_stats.cell(row=1, column=col, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = header_align; cell.border = thin_border
    stats_widths = [24, 10, 10, 10, 12]
    for col, w in enumerate(stats_widths, 1):
        ws_stats.column_dimensions[get_column_letter(col)].width = w

    type_total = Counter(r["承诺书类型"] for r in commitment_records)
    type_archived = Counter(r["承诺书类型"] for r in commitment_records if r["是否归档"] == "是")
    for row_idx, doc_type in enumerate(sorted(type_total.keys()), 2):
        total = type_total[doc_type]
        archived_cnt = type_archived[doc_type]
        rate = round(archived_cnt / total * 100, 1)
        for col, val in enumerate([doc_type, total, archived_cnt, total - archived_cnt, rate], 1):
            cell = ws_stats.cell(row=row_idx, column=col, value=val)
            cell.font = data_font; cell.alignment = center_align; cell.border = thin_border

    excel_path = OUTPUT_DIR / "承诺书归档清单.xlsx"
    wb.save(str(excel_path))
    print(f"Excel 已输出: {excel_path}")


# ─────────────────────────── CSV 输出 ───────────────────────────
def write_csv(commitment_records, unarchived):
    csv_path = OUTPUT_DIR / "承诺书全部记录.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=HEADERS)
        writer.writeheader()
        for r in commitment_records:
            writer.writerow({
                "序号": r["序号"], "姓名": r["姓名"], "身份证号": r["身份证号"],
                "工种": r["工种"], "进场日期": r["进场日期"].strftime("%Y-%m-%d"),
                "承诺书类型": r["承诺书类型"],
                "签署日期": r["签署日期"].strftime("%Y-%m-%d"),
                "是否归档": r["是否归档"], "归档日期": r["归档日期"], "备注": r["备注"],
            })
    print(f"CSV 已输出: {csv_path}")

    ua_path = OUTPUT_DIR / "承诺书未归档清单.csv"
    with open(ua_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=HEADERS)
        writer.writeheader()
        for r in unarchived:
            writer.writerow({
                "序号": r["序号"], "姓名": r["姓名"], "身份证号": r["身份证号"],
                "工种": r["工种"], "进场日期": r["进场日期"].strftime("%Y-%m-%d"),
                "承诺书类型": r["承诺书类型"],
                "签署日期": r["签署日期"].strftime("%Y-%m-%d"),
                "是否归档": r["是否归档"], "归档日期": r["归档日期"], "备注": r["备注"],
            })
    print(f"CSV 已输出: {ua_path}")


# ─────────────────────────── 主流程 ───────────────────────────
def main():
    args = parse_args()

    # 模式1：生成模板
    if args.template:
        print("=" * 50)
        print("Task 2: 生成承诺书模板")
        print("=" * 50)
        generate_template()
        return

    # 模式2：从真实数据读取
    if args.input:
        print("=" * 50)
        print("Task 2: 从真实数据处理")
        print("=" * 50)
        commitment_records, unarchived = read_input_data(args.input)
    else:
        # 模式3：模拟数据
        print("=" * 50)
        print("Task 2: 整理未归档承诺书（模拟模式）")
        print("=" * 50)
        print("提示: 使用 -t 生成模板，填入真实数据后用 -i 处理\n")
        commitment_records, unarchived = generate_mock_data()

    print(f"承诺书总记录: {len(commitment_records)} 条")
    print(f"未归档: {len(unarchived)} 条 ({len(unarchived)/len(commitment_records)*100:.1f}%)")
    print(f"已归档: {len(commitment_records) - len(unarchived)} 条")

    type_unarchived = Counter(r["承诺书类型"] for r in unarchived)
    for doc_type, count in sorted(type_unarchived.items()):
        total_type = len([r for r in commitment_records if r["承诺书类型"] == doc_type])
        print(f"  {doc_type}: 未归档 {count}/{total_type}")

    print("\n正在写入 Excel...")
    write_excel(commitment_records, unarchived)

    print("\n正在写入 CSV...")
    write_csv(commitment_records, unarchived)

    print(f"\n✓ 全部完成！数据已输出至: {OUTPUT_DIR}")
    print("  请根据未归档清单联系相应工人补交承诺书")


if __name__ == "__main__":
    main()
