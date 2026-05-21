"""
Task 3: 录入空调安装班组的农民工台账信息
============================================
模拟空调安装班组人员信息，生成规范化台账

三种运行模式:
  python task3_worker_account.py             模拟数据（练习）
  python task3_worker_account.py -t          生成空模板
  python task3_worker_account.py -i data.csv 从真实数据读取
"""
import csv
import random
import datetime
import argparse
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("请先安装 openpyxl: pip install openpyxl")
    exit(1)

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "data" / "worker_account"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "templates"
TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = [
    "序号", "姓名", "身份证号", "性别", "工种",
    "进场日期", "退场日期", "工资卡号", "开户行",
    "联系电话", "家庭住址", "备注",
]


# ─────────────────────────── 参数解析 & 数据接口 ───────────────────────────
def parse_args():
    parser = argparse.ArgumentParser(
        description="Task 3: 空调安装班组农民工台账",
        epilog="示例: python %(prog)s -t  |  python %(prog)s -i data.csv  |  python %(prog)s (模拟)",
    )
    parser.add_argument("-t", "--template", action="store_true",
                        help="生成空模板 CSV，填数据后运行 --input")
    parser.add_argument("-i", "--input",
                        help="从 CSV 读取真实台账数据")
    return parser.parse_args()


def generate_template():
    """生成空模板"""
    tpl = TEMPLATES_DIR / "task3_农民工台账模板.csv"
    with open(tpl, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS)
        for i in range(5):
            writer.writerow([i + 1, "", "", "", "", "2025-01-01", "", "", "", "", "", ""])
    print(f"模板已生成: {tpl}")
    print("字段: " + ", ".join(HEADERS))
    print("填写后运行: python task3_worker_account.py -i <模板文件>")


def read_input_data(filepath: str) -> list:
    """从 CSV 读取真实台账数据"""
    ext = Path(filepath).suffix.lower()
    workers = []

    if ext == ".csv":
        with open(filepath, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                leave_str = row.get("退场日期", "").strip()
                leave_date = None
                if leave_str and leave_str != "在岗":
                    try:
                        leave_date = datetime.datetime.strptime(leave_str, "%Y-%m-%d").date()
                    except ValueError:
                        pass

                workers.append({
                    "序号": int(row.get("序号", 0)),
                    "姓名": row.get("姓名", ""),
                    "身份证号": row.get("身份证号", ""),
                    "性别": row.get("性别", ""),
                    "工种": row.get("工种", ""),
                    "进场日期": datetime.datetime.strptime(row["进场日期"], "%Y-%m-%d").date(),
                    "退场日期": leave_date,
                    "工资卡号": row.get("工资卡号", ""),
                    "开户行": row.get("开户行", ""),
                    "联系电话": row.get("联系电话", ""),
                    "家庭住址": row.get("家庭住址", ""),
                    "备注": row.get("备注", ""),
                })
    else:
        print(f"不支持: {ext}，请使用 CSV")
        exit(1)

    print(f"从 {filepath} 读取了 {len(workers)} 条台账记录")
    return workers


# ─────────────────────────── 生成模拟数据 ───────────────────────────
BANZU_NAME = "空调安装班组"

POSITIONS = [
    "班组长", "空调安装工", "空调安装工", "空调安装工",
    "空调安装工", "空调维修工", "空调维修工",
    "管道工", "管道工", "管道工",
    "电工", "电工", "普工", "普工", "普工", "普工",
]

BANKS = [
    "中国建设银行", "中国农业银行", "中国工商银行",
    "中国银行", "中国邮政储蓄银行", "农村商业银行",
]

CITIES = [
    "四川省成都市锦江区", "四川省绵阳市涪城区", "湖南省长沙市雨花区",
    "湖北省武汉市洪山区", "河南省信阳市平桥区", "贵州省遵义市红花岗区",
    "重庆市渝北区", "云南省昆明市官渡区", "陕西省西安市雁塔区",
    "安徽省合肥市包河区", "江西省南昌市青山湖区", "广西南宁市青秀区",
    "福建省福州市鼓楼区", "浙江省温州市鹿城区", "江苏省南京市江宁区",
    "山东省菏泽市牡丹区",
]


def mock_id() -> str:
    area = random.choice([
        "510108", "510105", "420104", "410102", "500101",
        "530102", "610103", "340102", "440301", "320102",
    ])
    year = random.choice(["1978", "1982", "1985", "1988", "1991", "1993", "1995", "1998"])
    month = random.randint(1, 12)
    day = random.randint(1, 28)
    seq = random.randint(1, 99)
    check = random.randint(0, 9)
    return f"{area}{year}{month:02d}{day:02d}{seq:03d}{check}"


def mock_phone() -> str:
    prefixes = ["137", "138", "139", "150", "151", "152", "155", "156", "157", "158", "159", "187", "188"]
    return f"{random.choice(prefixes)}{random.randint(10000000, 99999999)}"


def mock_bank_card() -> str:
    prefixes = ["621700", "622848", "621226", "621661", "621098", "621599"]
    prefix = random.choice(prefixes)
    mid = "".join(str(random.randint(0, 9)) for _ in range(10))
    return prefix + mid


def generate_mock_data() -> list:
    """生成模拟台账数据"""
    random.seed(789)
    workers = []
    for idx in range(len(POSITIONS)):
        join_date = datetime.date(2025, 3, 1) + datetime.timedelta(days=random.randint(-20, 60))
        if join_date < datetime.date(2025, 1, 1):
            join_date = datetime.date(2025, 1, 1)

        has_left = random.random() < 0.2
        leave_date = None
        if has_left:
            leave_date = join_date + datetime.timedelta(days=random.randint(30, 90))
            if leave_date > datetime.date(2025, 12, 31):
                leave_date = datetime.date(2025, 12, 31)

        bank_name = random.choice(BANKS)
        remark = ""
        if leave_date:
            remark = f"已于{leave_date.strftime('%Y-%m-%d')}退场"
        elif POSITIONS[idx] == "班组长":
            remark = "班组负责人"

        workers.append({
            "序号": idx + 1,
            "姓名": f"空调工{idx + 1:02d}",
            "身份证号": mock_id(),
            "性别": random.choice(["男", "男", "男", "女"]),
            "工种": POSITIONS[idx],
            "进场日期": join_date,
            "退场日期": leave_date,
            "工资卡号": mock_bank_card(),
            "开户行": bank_name,
            "联系电话": mock_phone(),
            "家庭住址": random.choice(CITIES) + f"第{random.randint(1, 30)}号",
            "备注": remark,
        })
    return workers


# ─────────────────────────── Excel 输出 ───────────────────────────
def write_excel(workers):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    data_font = Font(name="微软雅黑", size=10)
    center_align = Alignment(horizontal="center", vertical="center")
    title_font = Font(name="微软雅黑", bold=True, size=14)
    title_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    col_widths = [6, 10, 22, 6, 14, 14, 14, 22, 18, 14, 28, 24]

    in_site = [w for w in workers if not w["退场日期"]]

    # Sheet 1
    ws = wb.create_sheet(f"{BANZU_NAME}台账明细")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))
    title_cell = ws.cell(row=1, column=1, value=f"{BANZU_NAME}农民工台账")
    title_cell.font = title_font; title_cell.alignment = title_align

    for col, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = header_align; cell.border = thin_border
    for col, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    for row_idx, w in enumerate(workers, 3):
        values = [
            w["序号"], w["姓名"], w["身份证号"], w["性别"], w["工种"],
            w["进场日期"].strftime("%Y-%m-%d"),
            w["退场日期"].strftime("%Y-%m-%d") if w["退场日期"] else "在岗",
            w["工资卡号"], w["开户行"], w["联系电话"], w["家庭住址"], w["备注"],
        ]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.font = data_font
            cell.alignment = center_align if col in (1, 4, 5, 6, 7, 9, 10) else Alignment(vertical="center")
            cell.border = thin_border
        if w["退场日期"]:
            gray = PatternFill(start_color="E8E8E8", end_color="E8E8E8", fill_type="solid")
            for col in range(1, len(HEADERS) + 1):
                ws.cell(row=row_idx, column=col).fill = gray
        if w["工种"] == "班组长":
            for col in range(1, len(HEADERS) + 1):
                ws.cell(row=row_idx, column=col).font = Font(name="微软雅黑", size=10, bold=True)
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{len(workers) + 2}"

    # Sheet 2: 在岗人员
    ws2 = wb.create_sheet("在岗人员")
    green_fill = PatternFill(start_color="548235", end_color="548235", fill_type="solid")
    for col, h in enumerate(HEADERS, 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.font = header_font; cell.fill = green_fill
        cell.alignment = header_align; cell.border = thin_border
    for col, w in enumerate(col_widths, 1):
        ws2.column_dimensions[get_column_letter(col)].width = w
    for row_idx, w in enumerate(in_site, 2):
        for col, val in enumerate([
            w["序号"], w["姓名"], w["身份证号"], w["性别"], w["工种"],
            w["进场日期"].strftime("%Y-%m-%d"), "在岗",
            w["工资卡号"], w["开户行"], w["联系电话"], w["家庭住址"], w["备注"],
        ], 1):
            cell = ws2.cell(row=row_idx, column=col, value=val)
            cell.font = data_font
            cell.alignment = center_align if col in (1, 4, 5, 6, 7, 9, 10) else Alignment(vertical="center")
            cell.border = thin_border
    ws2.freeze_panes = "A2"

    # Sheet 3: 统计
    ws3 = wb.create_sheet("统计信息")
    for col, h in enumerate(["统计项", "数值"], 1):
        cell = ws3.cell(row=1, column=col, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = header_align; cell.border = thin_border
    ws3.column_dimensions["A"].width = 20
    ws3.column_dimensions["B"].width = 16

    from collections import Counter
    trade_counts = Counter(w["工种"] for w in workers)
    left_site = [w for w in workers if w["退场日期"]]
    stats_rows = [
        ("班组名称", BANZU_NAME),
        ("总人数", len(workers)),
        ("在岗人数", len(in_site)),
        ("已退场人数", len(left_site)),
        ("", ""),
        ("工种分布", ""),
    ]
    for trade, count in sorted(trade_counts.items()):
        stats_rows.append((f"  {trade}", count))

    for row_idx, (label, value) in enumerate(stats_rows, 2):
        ws3.cell(row=row_idx, column=1, value=label).font = data_font
        ws3.cell(row=row_idx, column=1).border = thin_border
        ws3.cell(row=row_idx, column=2, value=value).font = data_font
        ws3.cell(row=row_idx, column=2).alignment = center_align
        ws3.cell(row=row_idx, column=2).border = thin_border

    excel_path = OUTPUT_DIR / "空调安装班组农民工台账.xlsx"
    wb.save(str(excel_path))
    print(f"Excel 已输出: {excel_path}")


# ─────────────────────────── CSV 输出 ───────────────────────────
def write_csv(workers):
    csv_path = OUTPUT_DIR / "空调安装班组农民工台账.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=HEADERS)
        writer.writeheader()
        for w in workers:
            writer.writerow({
                h: w[h] if h != "退场日期" else (
                    w["退场日期"].strftime("%Y-%m-%d") if w["退场日期"] else "在岗"
                )
                for h in HEADERS
            })
    print(f"CSV 已输出: {csv_path}")

    onsite_path = OUTPUT_DIR / "空调安装班组在岗人员.csv"
    in_site = [w for w in workers if not w["退场日期"]]
    with open(onsite_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=HEADERS)
        writer.writeheader()
        for w in in_site:
            writer.writerow({
                h: w[h] if h != "退场日期" else "在岗"
                for h in HEADERS
            })
    print(f"CSV 已输出: {onsite_path}")


# ─────────────────────────── 主流程 ───────────────────────────
def main():
    args = parse_args()

    if args.template:
        print("=" * 50)
        print("Task 3: 生成农民工台账模板")
        print("=" * 50)
        generate_template()
        return

    if args.input:
        print("=" * 50)
        print("Task 3: 从真实数据处理")
        print("=" * 50)
        workers = read_input_data(args.input)
    else:
        print("=" * 50)
        print("Task 3: 录入空调安装班组农民工台账（模拟模式）")
        print("=" * 50)
        print("提示: 使用 -t 生成模板，填入真实数据后用 -i 处理\n")
        workers = generate_mock_data()

    in_site = [w for w in workers if not w["退场日期"]]
    left_site = [w for w in workers if w["退场日期"]]

    print(f"班组: {BANZU_NAME}")
    print(f"总人数: {len(workers)}")
    print(f"在岗: {len(in_site)} 人 | 已退场: {len(left_site)} 人")

    from collections import Counter
    trade_counts = Counter(w["工种"] for w in workers)
    for trade, count in sorted(trade_counts.items(), key=lambda x: -x[1]):
        print(f"  {trade}: {count} 人")

    print("\n正在写入 Excel...")
    write_excel(workers)

    print("\n正在写入 CSV...")
    write_csv(workers)

    print(f"\n✓ 全部完成！数据已输出至: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
