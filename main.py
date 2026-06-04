#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
网络故障日报自动化工具 v1.0
功能：读取麦客CRM导出数据 → 追加到故障报表汇总 → 更新月度统计 → 归档旧报表
适用：广东科技学院松山湖校区网络故障汇总
"""

import os
import re
import sys
import json
import shutil
import logging
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side, numbers
from copy import copy

# 强制 UTF-8 输出（解决 Windows GBK 编码问题）
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# ============================================================
# 默认配置 (可通过 config.json 覆盖)
# ============================================================
DEFAULT_CONFIG = {
    "source_dir": "E:\\",
    "report_dir": "E:\\",
    "archive_dir": "E:\\历史报表\\",
    "source_pattern": "网络故障收集表-*-表单反馈导出_*.xlsx",
    "report_pattern": "故障报表汇总*.xlsx",
    "log_file": "运行日志.txt"
}

# ============================================================
# 列映射：麦客导出列名 → 报表 Sheet1 列号 (1-based)
# ============================================================
COLUMN_MAP = {
    "宿舍号": 3,
    "房间号": 4,
    "姓名": 5,
    "联系电话": 6,
    "微信号（方便联系您）": 7,
    "上网账号": 8,
    "故障类型": 9,
}
# 提交时间 → 拆分为 列1(日期) + 列2(时间)
# 备注 → 列11 (用户反馈)
# 笔记 → 列12 (内部备注)
# 列10, 列13 留空

SOURCE_COL_REMARKS = "备注"      # → 报表列11
SOURCE_COL_NOTES = "笔记"        # → 报表列12
SOURCE_COL_DATETIME = "提交时间" # → 报表列1+2

# ============================================================
# 工具函数
# ============================================================

def load_config():
    """加载配置文件，不存在则创建默认配置"""
    script_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
    config_path = os.path.join(script_dir, "config.json")

    config = DEFAULT_CONFIG.copy()
    if os.path.exists(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                user_config = json.load(f)
                config.update(user_config)
        except Exception as e:
            print(f"[警告] 读取 config.json 失败，使用默认配置: {e}")

    # 确保归档目录存在
    os.makedirs(config["archive_dir"], exist_ok=True)
    return config


def setup_logging(log_file):
    """配置日志：同时输出到文件和控制台"""
    script_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
    log_path = os.path.join(script_dir, log_file)

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8", mode="a"),
            logging.StreamHandler(sys.stdout)
        ]
    )


def find_latest_file(directory, pattern):
    """在目录中查找匹配模式的最新文件（按修改时间）
    返回: (文件完整路径) 或 None
    """
    if not os.path.isdir(directory):
        return None

    # 将 glob 风格模式转为正则
    regex = pattern.replace("\\", "\\\\").replace(".", "\\.").replace("*", ".*").replace("?", ".")
    compiled = re.compile(regex, re.IGNORECASE)

    candidates = []
    try:
        for f in os.listdir(directory):
            full = os.path.join(directory, f)
            if os.path.isfile(full) and compiled.match(f):
                # 排除临时文件（~$开头）
                if not os.path.basename(f).startswith("~$"):
                    candidates.append(full)
    except Exception as e:
        logging.error(f"扫描目录失败 [{directory}]: {e}")
        return None

    if not candidates:
        return None

    # 按修改时间排序，返回最新的
    candidates.sort(key=lambda f: os.path.getmtime(f), reverse=True)
    return candidates[0]


def parse_datetime(dt_str):
    """解析日期时间字符串
    输入: '2026-06-02 18:35:44'
    输出: ('2026/6/2', '18:35:44')
    """
    if not dt_str or not isinstance(dt_str, str):
        return ("", "")

    dt_str = dt_str.strip()
    # 尝试多种格式
    formats = [
        ("%Y-%m-%d %H:%M:%S", "%Y/%-m/%-d", "%H:%M:%S"),   # 2026-06-02 18:35:44
        ("%Y/%m/%d %H:%M:%S", "%Y/%-m/%-d", "%H:%M:%S"),   # 2026/6/2 18:35:44
        ("%Y-%m-%d %H:%M", "%Y/%-m/%-d", "%H:%M"),          # 2026-06-02 18:35
        ("%Y/%m/%d %H:%M", "%Y/%-m/%-d", "%H:%M"),          # 2026/6/2 18:35
    ]

    for fmt, date_fmt, time_fmt in formats:
        try:
            dt = datetime.strptime(dt_str, fmt)
            # Windows 下 %-m 不工作，手动去掉前导零
            date_str = f"{dt.year}/{dt.month}/{dt.day}"
            time_str = dt.strftime(time_fmt)
            return (date_str, time_str)
        except ValueError:
            continue

    # 如果都解析失败，尝试按空格拆分
    logging.warning(f"无法解析日期格式: {dt_str}")
    return (dt_str, "")


def is_footer_row(row_values):
    """判断是否为麦客CRM的页脚行"""
    if not row_values:
        return True
    first = str(row_values[0]).strip() if row_values else ""
    if not first:
        return True
    if "麦客" in first or "mikecrm" in first.lower():
        return True
    if first.startswith("http"):
        return True
    # 检查是否整行都为空
    if all(not str(v).strip() if v is not None else True for v in row_values):
        return True
    return False


def is_title_row(row_values):
    """判断是否为标题行（网络故障收集表-反馈数据）"""
    if not row_values:
        return True
    first = str(row_values[0]).strip() if row_values else ""
    return "网络故障收集表" in first or "反馈数据" in first


def is_header_row(row_values):
    """判断是否为表头行（包含'序号'和'提交时间'）"""
    if not row_values:
        return False
    texts = [str(v).strip() if v else "" for v in row_values]
    joined = " ".join(texts)
    return "序号" in joined and "提交时间" in joined


def normalize_date_for_filename(dt):
    """生成文件名中的中文日期: 2026年6月4日"""
    return f"{dt.year}年{dt.month}月{dt.day}日"


def normalize_date_sheet2(dt):
    """生成Sheet2中的日期: 2026年6月4日"""
    return f"{dt.year}年{dt.month}月{dt.day}日"


# ============================================================
# 核心功能
# ============================================================

def read_source_data(filepath):
    """读取麦客导出的 Excel 文件，提取数据行
    参数: filepath - 源文件路径
    返回: (rows, source_date_str)
          rows 是 list[dict], 每个dict包含映射后的列值
          如果文件无数据，rows 为空列表
    """
    logging.info(f"读取源文件: {filepath}")

    wb = load_workbook(filepath, data_only=True)
    ws = wb.active

    all_rows = []
    for row in ws.iter_rows(min_row=1, values_only=True):
        all_rows.append(row)

    wb.close()

    if len(all_rows) < 3:
        logging.warning("源文件行数不足（少于3行），无有效数据")
        return [], ""

    # 找到表头行
    header_idx = None
    for i, row in enumerate(all_rows):
        if is_header_row(row):
            header_idx = i
            break

    if header_idx is None:
        logging.error("未找到表头行，无法解析数据")
        return [], ""

    # 构建列名 → 列索引映射
    headers = [str(c).strip() if c else "" for c in all_rows[header_idx]]
    col_index = {name: idx for idx, name in enumerate(headers) if name}
    logging.info(f"识别到列名: {list(col_index.keys())}")

    # 检查必要列
    required_cols = [SOURCE_COL_DATETIME]
    missing = [c for c in required_cols if c not in col_index]
    if missing:
        logging.error(f"源文件缺少必要列: {missing}")
        return [], ""

    # 提取数据行（跳过表头，跳过页脚）
    data_rows = []
    first_date = ""
    for i in range(header_idx + 1, len(all_rows)):
        row = all_rows[i]
        if is_footer_row(row):
            continue
        # 确保至少有提交时间
        dt_val = row[col_index.get(SOURCE_COL_DATETIME, 0)] if len(row) > col_index.get(SOURCE_COL_DATETIME, 0) else None
        if not dt_val or not str(dt_val).strip():
            continue

        row_data = {}
        # 解析日期时间
        date_str, time_str = parse_datetime(str(dt_val))
        row_data["日期"] = date_str
        row_data["时间"] = time_str

        if not first_date:
            first_date = date_str

        # 映射其他列
        for src_col, report_col in COLUMN_MAP.items():
            idx = col_index.get(src_col, -1)
            if idx >= 0 and idx < len(row):
                val = row[idx]
                row_data[str(report_col)] = str(val).strip() if val is not None else ""
            else:
                row_data[str(report_col)] = ""

        # 备注 (用户反馈) → 列11
        idx_remarks = col_index.get(SOURCE_COL_REMARKS, -1)
        if idx_remarks >= 0 and idx_remarks < len(row):
            row_data["备注_用户"] = str(row[idx_remarks]).strip() if row[idx_remarks] else ""
        else:
            row_data["备注_用户"] = ""

        # 笔记 (内部备注) → 列12
        idx_notes = col_index.get(SOURCE_COL_NOTES, -1)
        if idx_notes >= 0 and idx_notes < len(row):
            row_data["备注_内部"] = str(row[idx_notes]).strip() if row[idx_notes] else ""
        else:
            row_data["备注_内部"] = ""

        # 保留原始提交时间用于去重
        row_data["_原始提交时间"] = str(dt_val).strip()
        row_data["_姓名"] = row_data.get("5", "")

        data_rows.append(row_data)

    logging.info(f"读取到 {len(data_rows)} 条有效数据")
    return data_rows, first_date


def validate_data(rows):
    """数据校验：检查数值不能为负数
    返回: (valid_rows, warnings)
    """
    valid = []
    warnings = []

    for i, row in enumerate(rows):
        row_valid = True
        # 检查联系电话是否为纯数字且不为负数
        phone = row.get("6", "")
        if phone:
            # 提取纯数字（有些号码可能带特殊字符）
            phone_clean = re.sub(r'[^\d]', '', phone)
            if phone_clean and len(phone_clean) < 7:
                warnings.append(f"第{i+1}条: 联系电话异常短 ({phone})，保留但请核实")

        # 检查上网账号是否异常
        account = row.get("8", "")
        if account and account.startswith("-"):
            warnings.append(f"第{i+1}条: 上网账号为负数 ({account})，已跳过")
            row_valid = False

        if row_valid:
            valid.append(row)
        else:
            logging.warning(f"跳过第{i+1}条异常数据: {row.get('_姓名', '未知')}")

    if warnings:
        for w in warnings:
            logging.warning(w)

    logging.info(f"数据校验完成: {len(valid)} 条有效, {len(rows) - len(valid)} 条异常")
    return valid, warnings


def get_existing_data_keys(ws):
    """获取报表 Sheet1 中已有数据的唯一标识集合
    用 (日期, 时间, 姓名) 作为去重键
    返回: set of tuples
    """
    existing = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[4]:  # 日期 + 姓名
            date_val = str(row[0]).strip() if row[0] else ""
            time_val = str(row[1]).strip() if len(row) > 1 and row[1] else ""
            name_val = str(row[4]).strip() if len(row) > 4 and row[4] else ""
            if date_val and name_val:
                existing.add((date_val, time_val, name_val))
    return existing


def copy_cell_style(source_cell, target_cell):
    """复制单元格样式"""
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy(source_cell.protection)
        target_cell.alignment = copy(source_cell.alignment)


def append_to_sheet1(ws, new_rows, existing_keys):
    """追加新数据行到 Sheet1
    参数:
        ws - Sheet1 工作表对象
        new_rows - 新数据行列表
        existing_keys - 已有数据的去重键集合
    返回: 实际新增的行数
    """
    # 找到最后一个数据行（用于复制格式）
    last_data_row = ws.max_row
    while last_data_row >= 2:
        # 检查这一行是否有数据
        cell_val = ws.cell(row=last_data_row, column=1).value
        if cell_val and str(cell_val).strip():
            break
        last_data_row -= 1

    if last_data_row < 2:
        last_data_row = 2  # 至少从第2行开始（第1行是表头）

    # 获取参考行（最后一行数据，用于格式复制）
    ref_row = last_data_row
    ref_cells = [ws.cell(row=ref_row, column=c) for c in range(1, 16)]

    # 过滤重复数据
    truly_new = []
    skipped = 0
    for row in new_rows:
        key = (row.get("日期", ""), row.get("时间", ""), row.get("5", ""))
        if key in existing_keys:
            skipped += 1
            logging.info(f"跳过重复数据: {key}")
        else:
            truly_new.append(row)

    if skipped > 0:
        logging.info(f"跳过 {skipped} 条重复数据")

    if not truly_new:
        logging.info("所有数据均已存在，无需新增")
        return 0

    # 追加新行
    for i, row_data in enumerate(truly_new):
        new_row = last_data_row + 1 + i

        # 列1: 日期
        ws.cell(row=new_row, column=1, value=row_data.get("日期", ""))
        # 列2: 时间
        ws.cell(row=new_row, column=2, value=row_data.get("时间", ""))
        # 列3: 宿舍号
        ws.cell(row=new_row, column=3, value=row_data.get("3", ""))
        # 列4: 房间号
        ws.cell(row=new_row, column=4, value=row_data.get("4", ""))
        # 列5: 姓名
        ws.cell(row=new_row, column=5, value=row_data.get("5", ""))
        # 列6: 联系电话
        ws.cell(row=new_row, column=6, value=row_data.get("6", ""))
        # 列7: 其他联系方式
        ws.cell(row=new_row, column=7, value=row_data.get("7", ""))
        # 列8: 上网账号
        ws.cell(row=new_row, column=8, value=row_data.get("8", ""))
        # 列9: 故障类型
        ws.cell(row=new_row, column=9, value=row_data.get("9", ""))
        # 列10: 留空
        ws.cell(row=new_row, column=10, value="")
        # 列11: 备注（用户反馈）
        ws.cell(row=new_row, column=11, value=row_data.get("备注_用户", ""))
        # 列12: 备注（内部笔记）
        ws.cell(row=new_row, column=12, value=row_data.get("备注_内部", ""))
        # 列13: 未处理二次跟进（留空）
        ws.cell(row=new_row, column=13, value="")
        # 列14, 15: 留空
        ws.cell(row=new_row, column=14, value="")
        ws.cell(row=new_row, column=15, value="")

        # 复制格式
        for c in range(1, 16):
            if c <= len(ref_cells) and ref_cells[c-1]:
                copy_cell_style(ref_cells[c-1], ws.cell(row=new_row, column=c))

    logging.info(f"Sheet1 新增 {len(truly_new)} 条记录")
    return len(truly_new)


def update_sheet2(ws, new_count, data_date_str):
    """更新 Sheet2（松山湖校区月度汇总）
    在合计行之前插入当日行，更新合计行数值

    参数:
        ws - Sheet2 工作表对象
        new_count - 当日新增故障数量
        data_date_str - 数据日期，如 '2026/6/4'
    """
    if new_count == 0:
        logging.info("Sheet2: 新增数量为0，无需更新")
        return

    # 将日期字符串转为中文日期格式
    date_display = data_date_str.replace("/", "年", 1).replace("/", "月") + "日"
    # 处理可能的格式问题：2026年6月4日
    # 如果已经是中文格式，直接使用
    if "年" not in data_date_str:
        parts = data_date_str.split("/")
        if len(parts) == 3:
            date_display = f"{parts[0]}年{int(parts[1])}月{int(parts[2])}日"

    logging.info(f"Sheet2: 准备添加 {date_display} 的数据，新增 {new_count} 条")

    # 找到合计行（最后一行）
    total_row = None
    for row_idx in range(ws.max_row, 1, -1):
        cell_val = ws.cell(row=row_idx, column=1).value
        if cell_val and "合计" in str(cell_val):
            total_row = row_idx
            break

    if total_row is None:
        logging.error("Sheet2: 未找到合计行")
        return

    # 检查当日是否已有数据行
    existing_row = None
    for row_idx in range(2, total_row):
        cell_val = ws.cell(row=row_idx, column=1).value
        if cell_val and date_display in str(cell_val):
            existing_row = row_idx
            break

    if existing_row:
        # 更新已有行
        logging.info(f"Sheet2: 更新已有行 {existing_row} ({date_display})")
        current_count = ws.cell(row=existing_row, column=2).value or 0
        new_total = int(current_count) + new_count
        ws.cell(row=existing_row, column=2, value=new_total)
        ws.cell(row=existing_row, column=3, value=new_total)  # 已处理 = 故障数量
        ws.cell(row=existing_row, column=4, value=0)
    else:
        # 在合计行之前插入新行
        ws.insert_rows(total_row, 1)
        # 复制上一行的格式
        ref_row = total_row - 1
        ws.cell(row=total_row, column=1, value=date_display)
        ws.cell(row=total_row, column=2, value=new_count)
        ws.cell(row=total_row, column=3, value=new_count)  # 已处理默认等于故障数量
        ws.cell(row=total_row, column=4, value=0)
        ws.cell(row=total_row, column=5, value="无")

        # 复制格式
        for c in range(1, 6):
            ref_cell = ws.cell(row=ref_row, column=c) if ref_row >= 2 else None
            target_cell = ws.cell(row=total_row, column=c)
            if ref_cell:
                copy_cell_style(ref_cell, target_cell)

        # 合计行下移了，更新引用
        total_row += 1

    # 更新合计行
    # 重新计算所有数据行的总和
    total_faults = 0
    for row_idx in range(2, total_row):
        val = ws.cell(row=row_idx, column=2).value
        if val is not None:
            try:
                total_faults += int(val)
            except (ValueError, TypeError):
                pass

    ws.cell(row=total_row, column=2, value=total_faults)
    ws.cell(row=total_row, column=3, value=total_faults)
    ws.cell(row=total_row, column=4, value=0)
    # 合计行的备注保持为空或不变

    logging.info(f"Sheet2: 合计行更新完成，总计 {total_faults} 条")


def save_report(wb, output_path):
    """保存报表到指定路径"""
    wb.save(output_path)
    logging.info(f"报表已保存: {output_path}")


def archive_report(old_report_path, archive_dir):
    """将旧报表复制到归档目录（保留原文件）
    使用复制而非移动，避免文件锁定问题
    """
    if not old_report_path or not os.path.exists(old_report_path):
        return

    filename = os.path.basename(old_report_path)
    archive_path = os.path.join(archive_dir, filename)

    # 如果归档目录已有同名文件，加上时间戳
    if os.path.exists(archive_path):
        name, ext = os.path.splitext(filename)
        timestamp = datetime.now().strftime("%H%M%S")
        archive_path = os.path.join(archive_dir, f"{name}_{timestamp}{ext}")

    try:
        shutil.copy2(old_report_path, archive_path)
        logging.info(f"旧报表已归档: {archive_path}")
    except PermissionError:
        logging.warning(f"归档失败（文件被占用，已跳过）: {old_report_path}")
    except Exception as e:
        logging.error(f"归档失败: {e}")


# ============================================================
# 主流程
# ============================================================

def main():
    """主自动化流程"""
    config = load_config()
    setup_logging(config["log_file"])

    logging.info("=" * 60)
    logging.info("网络故障日报自动化工具 启动")
    logging.info(f"运行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    logging.info("=" * 60)

    # ---- 第1步：查找文件 ----
    print("\n[1/7] 正在查找源文件和报表文件...")

    source_file = find_latest_file(config["source_dir"], config["source_pattern"])
    if not source_file:
        msg = f"错误：在 {config['source_dir']} 未找到麦客导出文件！\n" \
              f"匹配规则：{config['source_pattern']}\n" \
              f"请确认已从麦客后台导出文件并保存到 E:\\"
        logging.error(msg)
        print(f"\n{msg}")
        input("\n按回车键退出...")
        sys.exit(1)
    logging.info(f"找到源文件: {source_file}")

    report_file = find_latest_file(config["report_dir"], config["report_pattern"])
    if not report_file:
        msg = f"错误：在 {config['report_dir']} 未找到报表文件！\n" \
              f"匹配规则：{config['report_pattern']}\n" \
              f"请确认 E:\\ 下存在故障报表汇总文件"
        logging.error(msg)
        print(f"\n{msg}")
        input("\n按回车键退出...")
        sys.exit(1)
    logging.info(f"找到报表文件: {report_file}")

    print(f"  源文件: {os.path.basename(source_file)}")
    print(f"  报表文件: {os.path.basename(report_file)}")

    # ---- 第2步：读取源数据 ----
    print("\n[2/7] 正在读取源数据...")
    data_rows, data_date = read_source_data(source_file)

    if not data_rows:
        msg = "源文件中无有效数据（可能当日无故障提交），无需更新报表"
        logging.info(msg)
        print(f"\n{msg}")
        input("\n按回车键退出...")
        return

    print(f"  读取到 {len(data_rows)} 条数据，日期: {data_date}")

    # ---- 第3步：数据校验 ----
    print("\n[3/7] 正在校验数据...")
    valid_rows, warnings = validate_data(data_rows)

    if warnings:
        print(f"  [警告] ({len(warnings)} 条):")
        for w in warnings:
            print(f"    - {w}")

    if not valid_rows:
        msg = "所有数据校验未通过，无有效数据可添加"
        logging.warning(msg)
        print(f"\n{msg}")
        input("\n按回车键退出...")
        return

    print(f"  校验通过 {len(valid_rows)} 条")

    # ---- 第4步：加载报表 ----
    print("\n[4/7] 正在加载报表...")
    wb = load_workbook(report_file)

    if "Sheet1" not in wb.sheetnames:
        logging.error("报表中未找到 Sheet1")
        print("错误：报表中未找到 Sheet1 工作表")
        input("\n按回车键退出...")
        sys.exit(1)

    ws1 = wb["Sheet1"]

    # ---- 第5步：去重检查并追加数据 ----
    print("\n[5/7] 正在检查重复数据并追加到 Sheet1...")
    existing_keys = get_existing_data_keys(ws1)
    added_count = append_to_sheet1(ws1, valid_rows, existing_keys)

    if added_count == 0:
        msg = "所有数据已存在，无需更新"
        logging.info(msg)
        print(f"\n{msg}")
        wb.close()
        input("\n按回车键退出...")
        return

    print(f"  Sheet1 新增 {added_count} 条记录")

    # ---- 第6步：更新 Sheet2 汇总 ----
    print("\n[6/7] 正在更新 Sheet2 月度汇总...")
    if "Sheet2" in wb.sheetnames:
        update_sheet2(wb["Sheet2"], added_count, data_date)
    else:
        logging.warning("报表中未找到 Sheet2，跳过汇总更新")

    # ---- 第7步：保存并归档 ----
    print("\n[7/7] 正在保存报表并归档...")

    today = datetime.now()
    new_filename = f"故障报表汇总{today.year}年{today.month}月{today.day}日.xlsx"
    output_path = os.path.join(config["report_dir"], new_filename)

    # 如果目标路径已存在（今天已经生成过），添加时间后缀
    if os.path.exists(output_path):
        timestamp = today.strftime("%H%M%S")
        name, ext = os.path.splitext(new_filename)
        new_filename = f"{name}_{timestamp}{ext}"
        output_path = os.path.join(config["report_dir"], new_filename)

    save_report(wb, output_path)
    wb.close()

    # 归档旧报表（只有当新旧文件不同时才归档）
    if os.path.normpath(report_file) != os.path.normpath(output_path):
        archive_report(report_file, config["archive_dir"])

    # ---- 完成 ----
    print("\n" + "=" * 60)
    print("  [成功] 报表生成成功！")
    print(f"  新增记录: {added_count} 条")
    print(f"  数据日期: {data_date}")
    print(f"  保存位置: {output_path}")
    if os.path.normpath(report_file) != os.path.normpath(output_path):
        print(f"  旧报表已归档到: {config['archive_dir']}")
    print("=" * 60)

    logging.info("报表生成任务完成")
    logging.info("=" * 60)

    input("\n按回车键退出...")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n用户中断操作")
        sys.exit(0)
    except Exception as e:
        logging.error(f"程序异常退出: {e}", exc_info=True)
        print(f"\n[错误] 程序异常: {e}")
        print("详细信息请查看 运行日志.txt")
        input("\n按回车键退出...")
        sys.exit(1)
