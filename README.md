# Xuan — 工地劳务管理 Python 实战项目

四个独立的 Python 脚本，覆盖工地人员考勤、承诺书归档、班组台账三大场景。

## 项目结构

```
Xuan/
├── requirements.txt              # 依赖：openpyxl
├── README.md
├── scripts/
│   ├── task1_attendance.py       # 2025全年公司正式员工绩效考勤
│   ├── task2_commitment.py       # 整理未归档承诺书
│   ├── task3_worker_account.py   # 空调安装班组农民工台账
│   └── task4_equipment_attendance.py  # 设备安装班组考勤表
├── data/                         # 输出目录（运行后自动生成）
│   ├── attendance/               # Task 1 输出
│   ├── commitment_letters/       # Task 2 输出
│   ├── worker_account/           # Task 3 输出
│   └── equipment_team/           # Task 4 输出
└── templates/                    # 预留模板目录
```

## 环境要求

- Python 3.8+
- pip install openpyxl

## 任务说明

### Task 1: 2025全年公司正式员工绩效考勤

模拟6个部门（管理部、工程部、技术部、财务部、商务部、安全部）24名员工的全年打卡记录。

- 考勤维度：正常、迟到、早退、缺勤、事假、病假、年假、加班
- 节假日：元旦、春节、清明节、劳动节、端午节、国庆+中秋节（含调休补班）
- Excel 输出：12个月Sheet + 年度汇总Sheet（出勤率、考勤扣分）
- CSV 输出：每月一个文件 + 年度汇总

**运行：** `python scripts/task1_attendance.py`

### Task 2: 整理未归档的工人进场承诺书与个人工资卡保管承诺书

模拟50名工人，每人两份承诺书（进场承诺书 + 工资卡保管承诺书），约30%未归档。

- Excel：全部记录Sheet（绿色=已归档/红色=未归档） + 未归档清单 + 归档统计
- CSV：全部记录 + 未归档清单

**运行：** `python scripts/task2_commitment.py`

### Task 3: 录入空调安装班组农民工台账信息

空调安装班组16人，含班组长、安装工、维修工、管道工、电工、普工。

- 台账字段：身份证号、性别、工种、进场/退场日期、工资卡号、开户行、联系电话、家庭住址
- 退场人员灰色标记，班组长加粗
- Excel：台账明细（带标题行） + 在岗人员 + 统计信息
- CSV：全部台账 + 在岗人员

**运行：** `python scripts/task3_worker_account.py`

### Task 4: 整理2家设备安装班组考勤表并录入电子版

设备安装一班（13人）和 设备安装二班（13人）2025年6月考勤。

- 横向格式：每人一行，每天一列（✓○△▲×病事—）
- 周末列灰色底色，考勤状态带颜色标记
- Excel：每个班组一个Sheet + 两班组对比汇总
- CSV：每个班组一个文件 + 汇总

**运行：** `python scripts/task4_equipment_attendance.py`

## 一次性运行所有任务

```bash
python scripts/task1_attendance.py
python scripts/task2_commitment.py
python scripts/task3_worker_account.py
python scripts/task4_equipment_attendance.py
```

全部数据生成在 `data/` 目录下，各任务独立文件夹。
