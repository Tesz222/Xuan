"""
Task 1: 2025全年公司正式员工绩效考勤
======================================
模拟公司6个部门员工的打卡数据，输出 Excel（每月Sheet+年度汇总）+ CSV
"""
import csv
import random
import datetime
import argparse
import os
from pathlib import Path
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("请先安装 openpyxl: pip install openpyxl")
    exit(1)

# ─────────────────────────── 配置 ───────────────────────────
OUTPUT_DIR = Path(__file__).resolve().parent.parent / "data" / "attendance"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

random.seed(42)

# ─────────────────────────── 公司组织架构 ───────────────────────────
DEPARTMENTS = {
    "管理部": ["总经理", "副总经理", "行政主管", "人事专员", "行政文员"],
    "工程部": ["工程经理", "土建工程师", "电气工程师", "给排水工程师", "资料员"],
    "技术部": ["技术总监", "BIM工程师", "方案设计师", "深化设计师"],
    "财务部": ["财务总监", "会计", "出纳"],
    "商务部": ["商务经理", "预算员", "合同管理员", "招投标专员"],
    "安全部": ["安全总监", "安全员", "安全资料员"],
}

# 生成员工列表（工号 + 姓名 + 部门 + 岗位）
EMPLOYEES = []  # list of dict
emp_id = 1
for dept, positions in DEPARTMENTS.items():
    for pos in positions:
        EMPLOYEES.append({
            "工号": f"E{emp_id:04d}",
            "姓名": f"员工{emp_id:02d}",
            "部门": dept,
            "岗位": pos,
        })
        emp_id += 1

print(f"共 {len(EMPLOYEES)} 名员工")

# ─────────────────────────── 2025年日历数据 ───────────────────────────
# 法定节假日（调休补班已考虑）
HOLIDAYS = {
    # 元旦
    datetime.date(2025, 1, 1),
    # 春节
    datetime.date(2025, 1, 28), datetime.date(2025, 1, 29),
    datetime.date(2025, 1, 30), datetime.date(2025, 1, 31),
    datetime.date(2025, 2, 1), datetime.date(2025, 2, 2), datetime.date(2025, 2, 3),
    # 清明节
    datetime.date(2025, 4, 4), datetime.date(2025, 4, 5), datetime.date(2025, 4, 6),
    # 劳动节
    datetime.date(2025, 5, 1), datetime.date(2025, 5, 2), datetime.date(2025, 5, 3),
    # 端午节
    datetime.date(2025, 5, 31), datetime.date(2025, 6, 1), datetime.date(2025, 6, 2),
    # 中秋节 + 国庆节
    datetime.date(2025, 10, 1), datetime.date(2025, 10, 2), datetime.date(2025, 10, 3),
    datetime.date(2025, 10, 4), datetime.date(2025, 10, 5), datetime.date(2025, 10, 6),
    datetime.date(2025, 10, 7), datetime.date(2025, 10, 8),
}

# 调休上班日（补班）
WORKDAYS_ON_HOLIDAY = {
    datetime.date(2025, 1, 26),  # 周日补春节
    datetime.date(2025, 2, 8),   # 周六补春节
    datetime.date(2025, 4, 27),  # 周日补劳动节
    datetime.date(2025, 9, 28),  # 周日补国庆
    datetime.date(2025, 10, 11), # 周六补国庆
}


def is_workday(d: datetime.date) -> bool:
    """判断是否为工作日（考虑法定假日和调休）"""
    if d in HOLIDAYS:
        return False
    if d in WORKDAYS_ON_HOLIDAY:
        return True
    return d.weekday() < 5  # 周一至周五


# ─────────────────────────── 参数解析 & 数据接口 ───────────────────────────
def parse_args():
    parser = argparse.ArgumentParser(
        description="Task 1: 2025全年公司正式员工绩效考勤",
        epilog="示例: python %(prog)s -t  |  python %(prog)s -i data.csv  |  python %(prog)s (模拟模式)",
    )
    parser.add_argument("-t", "--template", action="store_true",
                        help="生成空模板 CSV（表头 + 员工列表 + 工作日日期），填完数据后可传回 --input")
    parser.add_argument("-i", "--input",
                        help="从指定 CSV/Excel 文件读取真实打卡记录，跳过模拟")
    return parser.parse_args()


def generate_template():
    """生成空模板 CSV，供用户填写真实数据"""
    tpl_dir = Path(__file__).resolve().parent.parent / "templates"
    tpl_dir.mkdir(parents=True, exist_ok=True)
    tpl_path = tpl_dir / "task1_考勤打卡模板.csv"

    headers = ["工号", "姓名", "部门", "岗位", "日期", "上班打卡", "下班打卡", "出勤状态", "备注"]

    # 计算所有工作日的日期
    workdates = []
    d = datetime.date(2025, 1, 1)
    end = datetime.date(2025, 12, 31)
    while d <= end:
        if is_workday(d):
            workdates.append(d)
        d += datetime.timedelta(days=1)

    with open(tpl_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        # 为每个员工每一天生成一行空数据
        for emp in EMPLOYEES:
            for wd in workdates[:5]:  # 每个员工只生成5天示例（用户可自行补全）
                writer.writerow([
                    emp["工号"], emp["姓名"], emp["部门"], emp["岗位"],
                    wd.strftime("%Y-%m-%d"),
                    "", "", "", "",
                ])
                break  # 只生成一行示例

    print(f"模板已生成: {tpl_path}")
    print(f"字段说明: {', '.join(headers)}")
    print(f"员工列表: {len(EMPLOYEES)} 人, 工作日总数: {len(workdates)} 天")
    print("请在模板中填入实际的打卡时间，然后运行: python task1_attendance.py -i <模板文件>")


def read_input_data(filepath: str) -> list:
    """从 CSV/Excel 读取真实打卡记录"""
    ext = Path(filepath).suffix.lower()
    records = []

    if ext == ".csv":
        with open(filepath, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                records.append({
                    "工号": row.get("工号", ""),
                    "姓名": row.get("姓名", ""),
                    "部门": row.get("部门", ""),
                    "岗位": row.get("岗位", ""),
                    "日期": datetime.datetime.strptime(row["日期"], "%Y-%m-%d").date(),
                    "上班打卡": row.get("上班打卡", ""),
                    "下班打卡": row.get("下班打卡", ""),
                    "出勤状态": row.get("出勤状态", ""),
                    "备注": row.get("备注", ""),
                })
    elif ext in (".xlsx", ".xls"):
        import openpyxl
        wb = openpyxl.load_workbook(filepath)
        ws = wb.active
        header_row = [cell.value for cell in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            row_dict = dict(zip(header_row, row))
            records.append({
                "工号": row_dict.get("工号", ""),
                "姓名": row_dict.get("姓名", ""),
                "部门": row_dict.get("部门", ""),
                "岗位": row_dict.get("岗位", ""),
                "日期": row_dict["日期"] if isinstance(row_dict.get("日期"), datetime.date)
                        else datetime.datetime.strptime(str(row_dict.get("日期", "")), "%Y-%m-%d").date(),
                "上班打卡": row_dict.get("上班打卡", ""),
                "下班打卡": row_dict.get("下班打卡", ""),
                "出勤状态": row_dict.get("出勤状态", ""),
                "备注": row_dict.get("备注", ""),
            })
    else:
        print(f"不支持的文件格式: {ext}，请使用 CSV 或 Excel")
        exit(1)

    print(f"从 {filepath} 读取了 {len(records)} 条真实打卡记录")
    return records


# ─────────────────────────── 考勤模拟 ───────────────────────────
def simulate_check_in(emp_idx: int, d: datetime.date) -> dict:
    """模拟单个员工某一天的打卡记录"""
    # 员工基础属性影响出勤概率
    base_punctuality = 0.85 - (emp_idx % 5) * 0.02  # 0.75 ~ 0.85

    # 周末加班概率
    if d.weekday() >= 6 and d not in WORKDAYS_ON_HOLIDAY:
        if random.random() < 0.15:  # 15% 概率周末加班
            check_in = f"{random.randint(7, 9):02d}:{random.randint(0, 59):02d}"
            check_out = f"{random.randint(16, 20):02d}:{random.randint(0, 59):02d}"
            return {
                "日期": d,
                "上班打卡": check_in,
                "下班打卡": check_out,
                "出勤状态": "加班",
                "备注": "周末加班",
            }
        else:
            return None  # 周末休息

    # 法定节假日休息
    if d in HOLIDAYS:
        return None

    # 工作日
    # 请假概率（季节波动：春节前后、国庆前后请假多）
    month = d.month
    leave_base = 0.03
    if month in (1, 2, 9, 10):
        leave_base = 0.06
    # 每个员工个性差异
    leave_prob = leave_base * (0.5 + (emp_idx % 10) * 0.1)

    if random.random() < leave_prob:
        leave_types = ["事假", "病假", "年假"]
        weights = [0.3, 0.2, 0.5]
        lt = random.choices(leave_types, weights=weights, k=1)[0]
        return {
            "日期": d,
            "上班打卡": "—",
            "下班打卡": "—",
            "出勤状态": lt,
            "备注": f"{lt}{random.randint(1, 3)}天" if random.random() < 0.3 else lt,
        }

    # 缺勤概率
    if random.random() < 0.008:
        return {
            "日期": d,
            "上班打卡": "—",
            "下班打卡": "—",
            "出勤状态": "缺勤",
            "备注": "无故缺勤",
        }

    # 正常出勤或迟到/早退
    punctuality = base_punctuality + random.gauss(0, 0.05)
    punctuality = max(0.5, min(0.98, punctuality))

    # 生成打卡时间
    if random.random() < punctuality:
        # 正常打卡
        check_in_hour = 7 + random.random() * 1.25  # 7:00 ~ 8:15
        check_in = f"{int(check_in_hour):02d}:{int((check_in_hour % 1) * 60):02d}"
        # 下班
        check_out_hour = 17 + random.random() * 1.0  # 17:00 ~ 18:00
        check_out = f"{int(check_out_hour):02d}:{int((check_out_hour % 1) * 60):02d}"
        status = "正常"
        remark = ""
    else:
        roll = random.random()
        if roll < 0.4:
            # 迟到
            delay = random.randint(15, 120)
            check_in_hour = 8 + delay / 60
            check_in = f"{int(check_in_hour):02d}:{int((check_in_hour % 1) * 60):02d}"
            check_out_hour = 17 + random.random() * 0.5
            check_out = f"{int(check_out_hour):02d}:{int((check_out_hour % 1) * 60):02d}"
            status = "迟到"
            remark = f"迟到{delay}分钟"
        elif roll < 0.7:
            # 早退
            check_in_hour = 7 + random.random() * 1.0
            check_in = f"{int(check_in_hour):02d}:{int((check_in_hour % 1) * 60):02d}"
            early = random.randint(15, 90)
            check_out_hour = 16 + early / 60
            check_out = f"{int(check_out_hour):02d}:{int((check_out_hour % 1) * 60):02d}"
            status = "早退"
            remark = f"早退{early}分钟"
        elif roll < 0.85:
            # 迟到+早退
            check_in = f"{random.randint(9, 11):02d}:{random.randint(0, 59):02d}"
            check_out = f"{random.randint(14, 16):02d}:{random.randint(0, 59):02d}"
            status = "迟到早退"
            remark = "迟到且早退"
        else:
            # 工作日加班
            check_in = f"{random.randint(7, 9):02d}:{random.randint(0, 59):02d}"
            check_out = f"{random.randint(19, 21):02d}:{random.randint(0, 59):02d}"
            status = "加班"
            remark = "工作日加班"

    return {
        "日期": d,
        "上班打卡": check_in,
        "下班打卡": check_out,
        "出勤状态": status,
        "备注": remark,
    }


def generate_year_data() -> list:
    """生成2025全年考勤数据"""
    start = datetime.date(2025, 1, 1)
    end = datetime.date(2025, 12, 31)
    all_records = []

    current = start
    while current <= end:
        # 只有工作日或补班日才生成记录
        if is_workday(current):
            for idx, emp in enumerate(EMPLOYEES):
                rec = simulate_check_in(idx, current)
                if rec is not None:
                    all_records.append({
                        "工号": emp["工号"],
                        "姓名": emp["姓名"],
                        "部门": emp["部门"],
                        "岗位": emp["岗位"],
                        **rec,
                    })
        current += datetime.timedelta(days=1)

    # 按日期排序
    all_records.sort(key=lambda r: (r["日期"], r["工号"]))
    return all_records


# ─────────────────────────── Excel 输出 ───────────────────────────
def write_excel(records: list):
    """写入 Excel，每月一个 Sheet + 年度汇总"""
    wb = openpyxl.Workbook()
    # 删除默认Sheet
    wb.remove(wb.active)

    # 样式定义
    header_font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")

    data_font = Font(name="微软雅黑", size=10)
    center_align = Alignment(horizontal="center", vertical="center")

    status_fills = {
        "正常": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
        "迟到": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
        "早退": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
        "迟到早退": PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid"),
        "缺勤": PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid"),
        "事假": PatternFill(start_color="D6DCE4", end_color="D6DCE4", fill_type="solid"),
        "病假": PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid"),
        "年假": PatternFill(start_color="E8D1FF", end_color="E8D1FF", fill_type="solid"),
        "加班": PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid"),
    }

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    headers = ["工号", "姓名", "部门", "岗位", "日期", "上班打卡", "下班打卡", "出勤状态", "备注"]
    col_widths = [10, 10, 10, 14, 14, 12, 12, 12, 18]

    # 按月份分组
    monthly = defaultdict(list)
    for r in records:
        month_key = r["日期"].strftime("%Y年%m月")
        monthly[month_key].append(r)

    # 写入按月Sheet
    for month_name in sorted(monthly.keys()):
        ws = wb.create_sheet(title=month_name)
        month_records = monthly[month_name]

        # 写表头
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            cell.border = thin_border

        # 设置列宽
        for col, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(col)].width = w

        # 写数据
        for row_idx, rec in enumerate(month_records, 2):
            values = [
                rec["工号"], rec["姓名"], rec["部门"], rec["岗位"],
                rec["日期"].strftime("%Y-%m-%d"),
                rec["上班打卡"], rec["下班打卡"],
                rec["出勤状态"], rec["备注"],
            ]
            for col, val in enumerate(values, 1):
                cell = ws.cell(row=row_idx, column=col, value=val)
                cell.font = data_font
                cell.alignment = center_align
                cell.border = thin_border

            # 出勤状态列着色
            status_cell = ws.cell(row=row_idx, column=8)
            sf = status_fills.get(rec["出勤状态"])
            if sf:
                status_cell.fill = sf

        # 冻结首行
        ws.freeze_panes = "A2"
        # 自动筛选
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(month_records) + 1}"

    # ── 年度汇总Sheet ──
    ws_summary = wb.create_sheet(title="年度汇总")

    # 统计每个人全年情况
    from collections import Counter
    summary_headers = [
        "工号", "姓名", "部门", "岗位",
        "应出勤天数", "正常天数", "迟到次数", "早退次数",
        "缺勤天数", "事假天数", "病假天数", "年假天数",
        "加班天数", "出勤率(%)", "考勤扣分",
    ]
    for col, h in enumerate(summary_headers, 1):
        cell = ws_summary.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    summary_col_widths = [10, 10, 10, 14, 12, 10, 10, 10, 10, 10, 10, 10, 10, 12, 10]
    for col, w in enumerate(summary_col_widths, 1):
        ws_summary.column_dimensions[get_column_letter(col)].width = w

    # 计算每个员工的年度统计
    from collections import Counter
    emp_stats = {}
    for r in records:
        eid = r["工号"]
        if eid not in emp_stats:
            emp_stats[eid] = Counter()
        emp_stats[eid][r["出勤状态"]] += 1

    # 计算应出勤天数
    # 用实际产生的记录推算应出勤天数
    total_workdays = 0
    d = datetime.date(2025, 1, 1)
    while d <= datetime.date(2025, 12, 31):
        if is_workday(d):
            total_workdays += 1
        d += datetime.timedelta(days=1)

    for row_idx, emp in enumerate(EMPLOYEES, 2):
        eid = emp["工号"]
        stats = emp_stats.get(eid, Counter())
        normal = stats.get("正常", 0)
        late = stats.get("迟到", 0)
        early = stats.get("早退", 0)
        late_early = stats.get("迟到早退", 0)
        absent = stats.get("缺勤", 0)
        personal_leave = stats.get("事假", 0)
        sick_leave = stats.get("病假", 0)
        annual_leave = stats.get("年假", 0)
        overtime = stats.get("加班", 0)

        total_present = normal + late + early + late_early + overtime
        attendance_rate = round(total_present / total_workdays * 100, 1) if total_workdays else 0

        # 考勤扣分（简化的绩效规则）
        deduction = late * 0.5 + early * 0.5 + late_early * 1.5 + absent * 3 + personal_leave * 0.5

        values = [
            eid, emp["姓名"], emp["部门"], emp["岗位"],
            total_workdays, normal, late + late_early, early,
            absent, personal_leave, sick_leave, annual_leave,
            overtime, attendance_rate, deduction,
        ]
        for col, val in enumerate(values, 1):
            cell = ws_summary.cell(row=row_idx, column=col, value=val)
            cell.font = data_font
            cell.alignment = center_align
            cell.border = thin_border

    ws_summary.freeze_panes = "A2"
    ws_summary.auto_filter.ref = f"A1:{get_column_letter(len(summary_headers))}{len(EMPLOYEES) + 1}"

    # 保存
    excel_path = OUTPUT_DIR / "2025年度绩效考勤.xlsx"
    wb.save(str(excel_path))
    print(f"Excel 已输出: {excel_path}")
    return excel_path


# ─────────────────────────── CSV 输出 ───────────────────────────
def write_csv(records: list):
    """按月度输出 CSV 文件"""
    monthly = defaultdict(list)
    for r in records:
        month_key = r["日期"].strftime("%Y%m")
        monthly[month_key].append(r)

    csv_headers = ["工号", "姓名", "部门", "岗位", "日期", "上班打卡", "下班打卡", "出勤状态", "备注"]
    for month_key in sorted(monthly.keys()):
        month_records = monthly[month_key]
        csv_path = OUTPUT_DIR / f"2025年{month_key}月考勤.csv"
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=csv_headers)
            writer.writeheader()
            for r in month_records:
                writer.writerow({
                    "工号": r["工号"], "姓名": r["姓名"], "部门": r["部门"],
                    "岗位": r["岗位"], "日期": r["日期"].strftime("%Y-%m-%d"),
                    "上班打卡": r["上班打卡"], "下班打卡": r["下班打卡"],
                    "出勤状态": r["出勤状态"], "备注": r["备注"],
                })
        print(f"CSV 已输出: {csv_path}")

    # 年度汇总 CSV
    summary_path = OUTPUT_DIR / "2025年度考勤汇总.csv"
    from collections import Counter
    emp_stats = {}
    for r in records:
        eid = r["工号"]
        if eid not in emp_stats:
            emp_stats[eid] = Counter()
        emp_stats[eid][r["出勤状态"]] += 1

    total_workdays = 0
    d = datetime.date(2025, 1, 1)
    while d <= datetime.date(2025, 12, 31):
        if is_workday(d):
            total_workdays += 1
        d += datetime.timedelta(days=1)

    summary_headers = [
        "工号", "姓名", "部门", "岗位",
        "应出勤天数", "正常天数", "迟到次数", "早退次数",
        "缺勤天数", "事假天数", "病假天数", "年假天数",
        "加班天数", "出勤率(%)", "考勤扣分",
    ]
    with open(summary_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(summary_headers)
        for emp in EMPLOYEES:
            eid = emp["工号"]
            stats = emp_stats.get(eid, Counter())
            normal = stats.get("正常", 0)
            late = stats.get("迟到", 0) + stats.get("迟到早退", 0)
            early = stats.get("早退", 0)
            absent = stats.get("缺勤", 0)
            personal_leave = stats.get("事假", 0)
            sick_leave = stats.get("病假", 0)
            annual_leave = stats.get("年假", 0)
            overtime = stats.get("加班", 0)
            total_present = normal + stats.get("迟到", 0) + stats.get("早退", 0) + stats.get("迟到早退", 0) + overtime
            attendance_rate = round(total_present / total_workdays * 100, 1) if total_workdays else 0
            deduction = late * 0.5 + early * 0.5 + stats.get("迟到早退", 0) * 1.5 + absent * 3 + personal_leave * 0.5
            writer.writerow([
                eid, emp["姓名"], emp["部门"], emp["岗位"],
                total_workdays, normal, late, early,
                absent, personal_leave, sick_leave, annual_leave,
                overtime, attendance_rate, deduction,
            ])
    print(f"CSV 已输出: {summary_path}")


# ─────────────────────────── 主流程 ───────────────────────────
def main():
    args = parse_args()

    # 模式1：生成模板
    if args.template:
        print("=" * 50)
        print("Task 1: 生成考勤打卡模板")
        print("=" * 50)
        generate_template()
        return

    # 模式2：从真实数据文件读取
    if args.input:
        print("=" * 50)
        print("Task 1: 从真实数据处理")
        print("=" * 50)
        records = read_input_data(args.input)
    else:
        # 模式3：模拟数据（原行为）
        print("=" * 50)
        print("Task 1: 2025全年公司正式员工绩效考勤（模拟模式）")
        print("=" * 50)
        print("\n提示: 使用 python task1_attendance.py -t 生成模板，填入真实数据后")
        print("     再运行: python task1_attendance.py -i <模板文件>\n")

        print("正在模拟生成考勤数据...")
        records = generate_year_data()
        print(f"共生成 {len(records)} 条考勤记录")

    print("\n正在写入 Excel...")
    write_excel(records)

    print("\n正在写入 CSV...")
    write_csv(records)

    print(f"\n✓ 全部完成！数据已输出至: {OUTPUT_DIR}")
    if args.input:
        print(f"  共 {len(records)} 条真实打卡记录")
    else:
        print(f"  记录详情: {len(records)} 条, {len(EMPLOYEES)} 名员工, 12个月份")

    # 打印摘要
    from collections import Counter
    status_counter = Counter(r["出勤状态"] for r in records)
    print(f"\n  出勤状态分布:")
    for status, count in sorted(status_counter.items(), key=lambda x: -x[1]):
        print(f"    {status}: {count} 次 ({count/len(records)*100:.1f}%)")


if __name__ == "__main__":
    main()
