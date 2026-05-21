"""
Task 4: 整理2家设备安装班组的考勤表并录入电子版
===================================================
模拟两家设备安装班组的月度考勤，输出横向考勤表（每人一行，每天一列）

三种运行模式:
  python task4_equipment_attendance.py             模拟数据（练习）
  python task4_equipment_attendance.py -t          生成空模板
  python task4_equipment_attendance.py -i data.csv 从真实数据读取
"""
import csv
import random
import datetime
import argparse
from pathlib import Path
from collections import Counter

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule
except ImportError:
    print("请先安装 openpyxl: pip install openpyxl")
    exit(1)

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "data" / "equipment_team"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "templates"
TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)

YEAR = 2025
MONTH = 6
DAYS = 30

# 考勤符号（与 Excel 表一致）
SYMBOL_MAP = {
    "✓": "出勤", "○": "加班", "△": "迟到",
    "▲": "早退", "×": "缺勤", "病": "病假",
    "事": "事假", "年": "年假", "—": "休息",
}
SYMBOLS = {v: k for k, v in SYMBOL_MAP.items()}  # 反向映射


# ─────────────────────────── 参数解析 & 数据接口 ───────────────────────────
def parse_args():
    parser = argparse.ArgumentParser(
        description="Task 4: 设备安装班组考勤表",
        epilog="示例: python %(prog)s -t  |  python %(prog)s -i data.csv  |  python %(prog)s (模拟)",
    )
    parser.add_argument("-t", "--template", action="store_true",
                        help="生成空考勤模板 CSV，填数据后运行 --input")
    parser.add_argument("-i", "--input",
                        help="从 CSV 读取真实考勤数据（横向格式：每人一行，1-30日为列）")
    return parser.parse_args()


def generate_template():
    """生成空考勤模板（横向格式：每人一行，每天一列）"""
    tpl = TEMPLATES_DIR / "task4_考勤模板.csv"
    headers = ["班组", "序号", "姓名", "工种"] + [str(d) for d in range(1, DAYS + 1)]

    # 示例数据：两个班组各3行
    with open(tpl, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for i, team in enumerate(["设备安装一班"] * 3 + ["设备安装二班"] * 3, 1):
            writer.writerow([team, i, "", "", *[""] * DAYS])

    print(f"模板已生成: {tpl}")
    print("填写说明:")
    print("  - 每天使用符号: ✓出勤 ○加班 △迟到 ▲早退 ×缺勤 病 事 —休息")
    print("  - 同名班组自动归为一个Sheet，不同班组自动分Sheet")
    print("运行: python task4_equipment_attendance.py -i <模板文件>")


def read_input_data(filepath: str) -> dict:
    """从 CSV 读取横向格式考勤数据"""
    ext = Path(filepath).suffix.lower()
    teams = {}

    if ext == ".csv":
        with open(filepath, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                team_name = row.get("班组", "").strip()
                if not team_name:
                    continue
                if team_name not in teams:
                    teams[team_name] = []

                daily = []
                for d in range(1, DAYS + 1):
                    sym = row.get(str(d), "").strip()
                    if sym in SYMBOL_MAP:
                        daily.append(SYMBOL_MAP[sym])
                    else:
                        daily.append("出勤")  # 默认

                teams[team_name].append({
                    "序号": int(row.get("序号", 0)),
                    "姓名": row.get("姓名", ""),
                    "工种": row.get("工种", ""),
                    "daily": daily,
                })
    else:
        print(f"不支持: {ext}")
        exit(1)

    print(f"从 {filepath} 读取了 {sum(len(v) for v in teams.values())} 人考勤数据")
    return teams


# ─────────────────────────── 日历 ───────────────────────────
HOLIDAYS_2025 = {
    datetime.date(2025, 6, 1),
    datetime.date(2025, 6, 7), datetime.date(2025, 6, 8),
    datetime.date(2025, 6, 14), datetime.date(2025, 6, 15),
    datetime.date(2025, 6, 21), datetime.date(2025, 6, 22),
    datetime.date(2025, 6, 28), datetime.date(2025, 6, 29),
    datetime.date(2025, 5, 31), datetime.date(2025, 6, 1), datetime.date(2025, 6, 2),
}


def is_rest_day(d: datetime.date) -> bool:
    return d in HOLIDAYS_2025


# ─────────────────────────── 生成模拟数据 ───────────────────────────
TEAMS = {
    "设备安装一班": {
        "工种": ["班组长", "安装工", "安装工", "安装工", "焊工", "焊工",
                  "电工", "电工", "起重工", "普工", "普工", "普工", "信号工"],
    },
    "设备安装二班": {
        "工种": ["班组长", "安装工", "安装工", "安装工", "安装工",
                  "焊工", "焊工", "电工", "起重工", "起重工", "普工", "普工", "普工"],
    },
}


def generate_mock_data() -> dict:
    """生成两个班组的模拟考勤数据"""
    random.seed(246)
    teams_data = {}

    for team_name, info in TEAMS.items():
        members = []
        for idx, pos in enumerate(info["工种"]):
            daily = []
            for day in range(1, DAYS + 1):
                date = datetime.date(YEAR, MONTH, day)
                if is_rest_day(date):
                    daily.append("加班" if random.random() < 0.35 else "休息")
                else:
                    roll = random.random()
                    if roll < 0.78:
                        daily.append("出勤")
                    elif roll < 0.82:
                        daily.append("加班")
                    elif roll < 0.85:
                        daily.append("迟到")
                    elif roll < 0.88:
                        daily.append("缺勤")
                    elif roll < 0.92:
                        daily.append("事假")
                    elif roll < 0.95:
                        daily.append("病假")
                    elif roll < 0.97:
                        daily.append("早退")
                    else:
                        daily.append("出勤")
            members.append({
                "序号": idx + 1,
                "姓名": f"{team_name[0]}安{idx + 1:02d}",
                "工种": pos,
                "daily": daily,
            })
        teams_data[team_name] = members

    return teams_data


# ─────────────────────────── 统计辅助 ───────────────────────────
def calc_stats(member: dict) -> dict:
    counts = Counter(member["daily"])
    return {
        "出勤天数": counts.get("出勤", 0),
        "加班天数": counts.get("加班", 0),
        "迟到次数": counts.get("迟到", 0),
        "缺勤天数": counts.get("缺勤", 0),
        "事假天数": counts.get("事假", 0),
        "病假天数": counts.get("病假", 0),
        "早退次数": counts.get("早退", 0),
    }


DAY_FILLS = {
    "出勤": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
    "加班": PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid"),
    "迟到": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
    "早退": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
    "缺勤": PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid"),
    "病假": PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid"),
    "事假": PatternFill(start_color="D6DCE4", end_color="D6DCE4", fill_type="solid"),
    "休息": PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),
}

WEEKEND_FILL = PatternFill(start_color="E8E8E8", end_color="E8E8E8", fill_type="solid")


# ─────────────────────────── Excel 输出 ───────────────────────────
def write_excel(teams_data: dict):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    hf = Font(name="微软雅黑", bold=True, size=10, color="FFFFFF")
    hf_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    ha = Alignment(horizontal="center", vertical="center", wrap_text=True)
    df = Font(name="微软雅黑", size=9)
    sf = Font(name="微软雅黑", size=10, bold=True)
    ca = Alignment(horizontal="center", vertical="center")
    tf = Font(name="微软雅黑", bold=True, size=14)
    ta = Alignment(horizontal="center", vertical="center")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))

    fixed_h = ["序号", "姓名", "工种"]
    fixed_w = [6, 10, 12]
    day_h = [str(d) for d in range(1, DAYS + 1)]
    sum_h = ["出勤天数", "加班天数", "迟到次数", "缺勤天数", "事假天数", "病假天数", "出勤率(%)"]
    sum_w = [10, 10, 10, 10, 10, 10, 10]
    all_h = fixed_h + day_h + sum_h
    total_cols = len(all_h)

    # 周末标记
    day_we = []
    for day in range(1, DAYS + 1):
        date = datetime.date(YEAR, MONTH, day)
        day_we.append(date.weekday() >= 5)

    for team_name, members in teams_data.items():
        ws = wb.create_sheet(team_name)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        tc = ws.cell(row=1, column=1, value=f"{team_name} — {YEAR}年{MONTH}月考勤表")
        tc.font = tf; tc.alignment = ta

        for col, w in enumerate(fixed_w + [3.5] * DAYS + sum_w, 1):
            ws.column_dimensions[get_column_letter(col)].width = w

        for col, h in enumerate(all_h, 1):
            cell = ws.cell(row=2, column=col, value=h)
            cell.font = hf; cell.fill = hf_fill; cell.alignment = ha; cell.border = tb

        for col_idx, is_we in enumerate(day_we, len(fixed_h) + 1):
            if is_we:
                ws.cell(row=2, column=col_idx).fill = PatternFill(
                    start_color="A0A0A0", end_color="A0A0A0", fill_type="solid")

        for row_idx, m in enumerate(members, 3):
            stats = calc_stats(m)
            total_present = stats["出勤天数"] + stats["加班天数"]
            rate = round(total_present / DAYS * 100, 1)

            vals = [m["序号"], m["姓名"], m["工种"]]
            for status in m["daily"]:
                vals.append(SYMBOLS.get(status, " "))
            vals += [stats["出勤天数"], stats["加班天数"], stats["迟到次数"],
                     stats["缺勤天数"], stats["事假天数"], stats["病假天数"], rate]

            for col, val in enumerate(vals, 1):
                cell = ws.cell(row=row_idx, column=col, value=val)
                if col <= len(fixed_h):
                    cell.font = Font(name="微软雅黑", size=9, bold=(m["工种"] == "班组长"))
                    cell.alignment = ca
                elif col <= len(fixed_h) + DAYS:
                    cell.font = sf; cell.alignment = ca
                    day_idx = col - len(fixed_h) - 1
                    status = m["daily"][day_idx]
                    fill = DAY_FILLS.get(status)
                    if fill:
                        cell.fill = fill
                    if day_we[day_idx]:
                        cell.fill = WEEKEND_FILL
                else:
                    cell.font = df; cell.alignment = ca
                cell.border = tb

            if rate < 80:
                rate_col = total_cols
                ws.cell(row=row_idx, column=rate_col).font = Font(
                    name="微软雅黑", size=9, color="FF0000", bold=True)

        ws.freeze_panes = "D3"
        ws.auto_filter.ref = f"A2:{get_column_letter(total_cols)}{len(members) + 2}"
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 20

    # 汇总Sheet
    ws_sum = wb.create_sheet("两班组对比")
    sum_headers = ["班组", "总人数", "总出勤人次", "总加班人次", "总迟到次数",
                   "总缺勤人次", "总病假人次", "总事假人次", "平均出勤率(%)"]
    for col, h in enumerate(sum_headers, 1):
        cell = ws_sum.cell(row=1, column=col, value=h)
        cell.font = hf; cell.fill = hf_fill; cell.alignment = ha; cell.border = tb
    for col, w in enumerate([18, 8, 12, 12, 12, 12, 12, 12, 14], 1):
        ws_sum.column_dimensions[get_column_letter(col)].width = w

    for row_idx, (team_name, members) in enumerate(teams_data.items(), 2):
        totals = {k: 0 for k in ["出勤天数", "加班天数", "迟到次数", "缺勤天数", "病假天数", "事假天数"]}
        rates = []
        for m in members:
            s = calc_stats(m)
            for k in totals:
                totals[k] += s[k]
            rates.append((s["出勤天数"] + s["加班天数"]) / DAYS * 100)
        avg_rate = round(sum(rates) / len(rates), 1)
        for col, val in enumerate([
            team_name, len(members),
            totals["出勤天数"], totals["加班天数"], totals["迟到次数"],
            totals["缺勤天数"], totals["病假天数"], totals["事假天数"], avg_rate,
        ], 1):
            cell = ws_sum.cell(row=row_idx, column=col, value=val)
            cell.font = df; cell.alignment = ca; cell.border = tb
    ws_sum.freeze_panes = "A2"

    excel_path = OUTPUT_DIR / "设备安装班组考勤表.xlsx"
    wb.save(str(excel_path))
    print(f"Excel 已输出: {excel_path}")


# ─────────────────────────── CSV 输出 ───────────────────────────
def write_csv(teams_data: dict):
    for team_name, members in teams_data.items():
        headers = ["序号", "姓名", "工种"] + [str(d) for d in range(1, DAYS + 1)]
        headers += ["出勤天数", "加班天数", "迟到次数", "缺勤天数", "出勤率(%)"]

        csv_path = OUTPUT_DIR / f"{team_name}{YEAR}年{MONTH}月考勤表.csv"
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            for m in members:
                stats = calc_stats(m)
                rate = round((stats["出勤天数"] + stats["加班天数"]) / DAYS * 100, 1)
                row = [m["序号"], m["姓名"], m["工种"]]
                row += [SYMBOLS.get(s, " ") for s in m["daily"]]
                row += [stats["出勤天数"], stats["加班天数"], stats["迟到次数"],
                        stats["缺勤天数"], rate]
                writer.writerow(row)
        print(f"CSV 已输出: {csv_path}")

    summary_path = OUTPUT_DIR / "设备安装班组考勤汇总.csv"
    sum_h = ["班组", "总人数", "总出勤人次", "总加班人次", "总迟到次数",
             "总缺勤人次", "总事假天数", "平均出勤率(%)"]
    with open(summary_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(sum_h)
        for team_name, members in teams_data.items():
            totals = {k: 0 for k in ["出勤天数", "加班天数", "迟到次数", "缺勤天数", "事假天数"]}
            rates = []
            for m in members:
                s = calc_stats(m)
                for k in totals:
                    totals[k] += s[k]
                rates.append((s["出勤天数"] + s["加班天数"]) / DAYS * 100)
            avg_rate = round(sum(rates) / len(rates), 1)
            writer.writerow([
                team_name, len(members),
                totals["出勤天数"], totals["加班天数"], totals["迟到次数"],
                totals["缺勤天数"], totals["事假天数"], avg_rate,
            ])
    print(f"CSV 已输出: {summary_path}")


# ─────────────────────────── 主流程 ───────────────────────────
def main():
    args = parse_args()

    if args.template:
        print("=" * 50)
        print("Task 4: 生成考勤模板")
        print("=" * 50)
        generate_template()
        return

    if args.input:
        print("=" * 50)
        print("Task 4: 从真实数据处理")
        print("=" * 50)
        teams_data = read_input_data(args.input)
    else:
        print("=" * 50)
        print("Task 4: 整理2家设备安装班组考勤表（模拟模式）")
        print("=" * 50)
        print("提示: 使用 -t 生成模板，填入真实数据后用 -i 处理\n")
        teams_data = generate_mock_data()

    print(f"考勤月份: {YEAR}年{MONTH}月")
    for team_name, members in teams_data.items():
        print(f"\n{team_name}: {len(members)} 人")
        total_att = sum(calc_stats(m)["出勤天数"] for m in members)
        total_ot = sum(calc_stats(m)["加班天数"] for m in members)
        total_late = sum(calc_stats(m)["迟到次数"] for m in members)
        total_absent = sum(calc_stats(m)["缺勤天数"] for m in members)
        print(f"  总出勤: {total_att} 天 | 加班: {total_ot} 天 | 迟到: {total_late} 次 | 缺勤: {total_absent} 天")

    print("\n正在写入 Excel...")
    write_excel(teams_data)

    print("\n正在写入 CSV...")
    write_csv(teams_data)

    print(f"\n✓ 全部完成！数据已输出至: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
