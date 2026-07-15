import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
import re
from datetime import datetime
import tkinter as tk
from tkinter import filedialog

# ============================================================
# 配置参数（可在此调整阈值）
# ============================================================
PLANNED_DOWNTIME_THRESHOLD = 900  # 15分钟 = 900秒，超过此值的异常周期视为计划性停机
NORMAL_CYCLE_THRESHOLD = 10.0     # 周期CT异常阈值（秒）
SINGLE_CT_THRESHOLD = 2.5         # 单步CT异常阈值（秒）


def format_seconds_to_time(seconds):
    """
    将秒数转换为 时:分:秒.毫秒 格式
    例如: 3661.123 -> "1:01:01.123"
    """
    if seconds is None or seconds == "":
        return ""
    if not isinstance(seconds, (int, float)):
        return ""
    
    hours = int(seconds // 3600)
    minutes = int((seconds % 3600) // 60)
    secs = seconds % 60
    return f"{hours}:{minutes:02d}:{secs:06.3f}"


def split_log_by_module_with_ct(input_file_path, output_file_path=None, 
                                module_keywords=None, sheet_names=None, 
                                headers=None, trigger_keyword="动作名称:放熟料完成",
                                ct_threshold=SINGLE_CT_THRESHOLD, 
                                cycle_threshold=NORMAL_CYCLE_THRESHOLD,
                                planned_threshold=PLANNED_DOWNTIME_THRESHOLD):
    """
    将TXT日志按模块筛选，分Sheet保存，计算CT，统计周期总耗时，标红异常数据，
    并生成Summary汇总页及数据分析（含UPH、EFF、投入总时间、宕机时间、计划性停机）。
    Summary布局：产能分析 → 周期数据分析 → 周期明细（由下至上）
    """
    # 参数校验
    if headers is None:
        headers = ["日期", "时间", "动作时间", "模块名称", "动作名称"]
    if "时间" not in headers or "动作名称" not in headers:
        print("⚠️ 警告：表头中必须包含 '时间' 和 '动作名称' 列，否则CT计算可能出错。")
    
    if output_file_path is None:
        base_name = os.path.splitext(input_file_path)[0]
        output_file_path = f"{base_name}_带CT统计.xlsx"
    
    # 1. 读取日志文件
    try:
        with open(input_file_path, 'r', encoding='utf-8') as file:
            lines = file.readlines()
    except UnicodeDecodeError:
        with open(input_file_path, 'r', encoding='gbk') as file:
            lines = file.readlines()
    
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # ============================================================
    # 提前定义所有填充样式
    # ============================================================
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    light_red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
    green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
    
    # 用于存储每个模块的周期CT数据，供Summary使用
    module_cycles = {}  # {sheet_name: [cycle_ct1, cycle_ct2, ...]}
    
    # ============================================================
    # 主循环：处理每个模块
    # ============================================================
    for keyword, sheet_name in zip(module_keywords, sheet_names):
        matched_lines = []
        for line in lines:
            if keyword in line:
                matched_lines.append(line.strip())
        
        if not matched_lines:
            print(f"⚠️ 未找到包含 '{keyword}' 的行，跳过创建 Sheet '{sheet_name}'")
            module_cycles[sheet_name] = []  # 空列表
            continue
        
        ws = wb.create_sheet(title=sheet_name)
        
        # 构建新表头
        action_col_idx = None
        if "动作名称" in headers:
            action_col_idx = headers.index("动作名称") + 1
        
        new_headers = []
        for i, h in enumerate(headers):
            new_headers.append(h)
            if i == action_col_idx - 1:
                new_headers.append("CT（秒）")
                new_headers.append("CT统计（秒）")
                new_headers.append("周期分类")
        
        for col_num, h in enumerate(new_headers, start=1):
            ws.cell(row=1, column=col_num, value=h)
        
        # 解析数据并写入
        row_num = 2
        time_col_idx = None
        if "时间" in headers:
            time_col_idx = headers.index("时间") + 1
        
        for line in matched_lines:
            parts = re.split(r'[ ;]+', line)
            if len(parts) < len(headers):
                parts.extend([""] * (len(headers) - len(parts)))
            row_data = parts[:len(headers)]
            
            col_idx = 1
            for i, val in enumerate(row_data):
                ws.cell(row=row_num, column=col_idx, value=val)
                col_idx += 1
                if i == action_col_idx - 1:
                    col_idx += 3
            row_num += 1
        
        # 高亮"放熟料完成"
        for row in range(2, row_num):
            action_cell = ws.cell(row=row, column=action_col_idx)
            if action_cell.value and trigger_keyword in str(action_cell.value):
                action_cell.fill = yellow_fill
        
        # 计算CT
        ct_col_idx = action_col_idx + 1
        ct_stats_col_idx = action_col_idx + 2
        cycle_class_col_idx = action_col_idx + 3
        time_col_actual = time_col_idx
        
        start_time = None
        start_row = None
        for row in range(2, row_num):
            action_cell = ws.cell(row=row, column=action_col_idx)
            if action_cell.value and trigger_keyword in str(action_cell.value):
                time_cell = ws.cell(row=row, column=time_col_actual)
                if time_cell.value:
                    try:
                        time_str = str(time_cell.value).strip()
                        if '.' in time_str:
                            start_time = datetime.strptime(time_str, "%H:%M:%S.%f")
                        else:
                            start_time = datetime.strptime(time_str, "%H:%M:%S")
                        start_row = row
                        break
                    except ValueError:
                        continue
        
        if start_time is None:
            print(f"⚠️ Sheet '{sheet_name}' 中未找到有效的起始时间，跳过CT计算")
            module_cycles[sheet_name] = []
            continue
        
        print(f"✅ Sheet '{sheet_name}' 起始时间：{start_time.strftime('%H:%M:%S.%f')[:-3]}")
        
        for row in range(start_row + 1, row_num):
            time_cell = ws.cell(row=row, column=time_col_actual)
            ct_cell = ws.cell(row=row, column=ct_col_idx)
            
            if time_cell.value:
                try:
                    time_str = str(time_cell.value).strip()
                    if '.' in time_str:
                        current_time = datetime.strptime(time_str, "%H:%M:%S.%f")
                    else:
                        current_time = datetime.strptime(time_str, "%H:%M:%S")
                    
                    delta = (current_time - start_time).total_seconds()
                    if delta >= 0:
                        ct_cell.value = round(delta, 3)
                    else:
                        delta = (current_time - start_time).total_seconds() + 86400
                        ct_cell.value = round(delta, 3)
                    
                    start_time = current_time
                except ValueError:
                    pass
        
        # 计算CT统计（周期总耗时）并收集数据
        trigger_rows = []
        for row in range(2, row_num):
            action_cell = ws.cell(row=row, column=action_col_idx)
            if action_cell.value and trigger_keyword in str(action_cell.value):
                trigger_rows.append(row)
        
        cycle_ct_list = []
        if not trigger_rows:
            print(f"⚠️ Sheet '{sheet_name}' 中未找到 '{trigger_keyword}'，跳过CT统计")
        else:
            for idx, trigger_row in enumerate(trigger_rows):
                if idx + 1 < len(trigger_rows):
                    end_row = trigger_rows[idx + 1] - 1
                else:
                    end_row = row_num - 1
                
                cycle_total = 0.0
                for row in range(trigger_row + 1, end_row + 1):
                    ct_cell = ws.cell(row=row, column=ct_col_idx)
                    if ct_cell.value and isinstance(ct_cell.value, (int, float)):
                        cycle_total += ct_cell.value
                
                cycle_total_rounded = round(cycle_total, 3)
                
                if cycle_total_rounded > 0:
                    stats_cell = ws.cell(row=trigger_row, column=ct_stats_col_idx)
                    stats_cell.value = cycle_total_rounded
                    cycle_ct_list.append(cycle_total_rounded)
                    
                    class_cell = ws.cell(row=trigger_row, column=cycle_class_col_idx)
                    if cycle_total_rounded > planned_threshold:
                        class_cell.value = "计划性停机"
                        class_cell.fill = orange_fill
                        print(f"   → 第 {idx+1} 个周期 CT统计: {cycle_total_rounded} 秒（⚠️ 计划性停机 > {planned_threshold}秒）")
                    elif cycle_total_rounded > cycle_threshold:
                        class_cell.value = "异常周期"
                        class_cell.fill = red_fill
                        print(f"   → 第 {idx+1} 个周期 CT统计: {cycle_total_rounded} 秒（异常 > {cycle_threshold}秒）")
                    else:
                        class_cell.value = "正常周期"
                        class_cell.fill = green_fill
                        print(f"   → 第 {idx+1} 个周期 CT统计: {cycle_total_rounded} 秒（正常）")
                else:
                    print(f"   → 第 {idx+1} 个周期 CT统计: {cycle_total_rounded} 秒（CT=0，已剔除）")
        
        module_cycles[sheet_name] = cycle_ct_list
        
        # 单步CT异常标红
        for row in range(2, row_num):
            ct_cell = ws.cell(row=row, column=ct_col_idx)
            if ct_cell.value and isinstance(ct_cell.value, (int, float)):
                if ct_cell.value > ct_threshold:
                    for col in range(1, len(new_headers) + 1):
                        cell = ws.cell(row=row, column=col)
                        cell.fill = light_red_fill
                    print(f"   ⚠️ 第 {row-1} 行 单步CT {ct_cell.value} 秒 > {ct_threshold}秒，已标红")
        
        # 调整列宽
        for col in ws.columns:
            max_length = 0
            column_letter = get_column_letter(col[0].column)
            for cell in col:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        print(f"✅ Sheet '{sheet_name}' 已创建，共 {len(matched_lines)} 行数据")
    
    # ============================================================
    # 创建Summary汇总页（新布局：分析置顶）
    # ============================================================
    summary_ws = wb.create_sheet(title="Summary", index=0)
    
    module_names = list(module_cycles.keys())
    
    # 确定最大周期数
    max_cycles = 0
    for cycles in module_cycles.values():
        if len(cycles) > max_cycles:
            max_cycles = len(cycles)
    
    # ============================================================
    # 定义所有样式
    # ============================================================
    header_font = Font(bold=True)
    center_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )
    red_fill_summary = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    light_red_fill_summary = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    green_fill_summary = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
    blue_fill_summary = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
    orange_fill_summary = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
    
    # ============================================================
    # 【新布局】从第1行开始：先写产能分析
    # ============================================================
    current_row = 1
    
    # 1. 产能分析表头
    summary_ws.cell(row=current_row, column=1, value="产能分析")
    summary_ws.cell(row=current_row, column=1).font = Font(bold=True, size=12)
    summary_ws.cell(row=current_row, column=1).alignment = center_alignment
    
    for col_idx, module_name in enumerate(module_names, start=2):
        cell = summary_ws.cell(row=current_row, column=col_idx)
        cell.value = module_name
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border
    
    current_row += 1
    
    # 2. 产能分析数据行标签
    capacity_labels = [
        "投入总时间（秒）",
        "投入总时间（时:分:秒.毫秒）",
        "计划性停机时间（秒）",
        "计划性停机时间（时:分:秒.毫秒）",
        "宕机时间（秒）",
        "宕机时间（时:分:秒.毫秒）",
        "UPH预估",
        "EFF预估"
    ]
    
    for label in capacity_labels:
        cell = summary_ws.cell(row=current_row, column=1)
        cell.value = label
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border
        current_row += 1
    
    # 3. 填充产能分析数据（使用current_row回溯写入）
    # 先计算所有数据
    capacity_data = {}
    for module_name in module_names:
        cycles = module_cycles.get(module_name, [])
        if not cycles:
            capacity_data[module_name] = {
                "total_seconds": "", "total_formatted": "",
                "planned_seconds": "", "planned_formatted": "",
                "downtime_seconds": "", "downtime_formatted": "",
                "uph": "", "eff": ""
            }
            continue
        
        normal_list = []
        abnormal_list = []
        planned_list = []
        for val in cycles:
            if val > planned_threshold:
                planned_list.append(val)
            elif val > cycle_threshold:
                abnormal_list.append(val)
            else:
                normal_list.append(val)
        
        total_seconds = sum(cycles)
        total_formatted = format_seconds_to_time(total_seconds)
        
        planned_seconds = sum(planned_list) if planned_list else 0
        planned_seconds = round(planned_seconds, 3)
        planned_formatted = format_seconds_to_time(planned_seconds)
        
        if normal_list and abnormal_list:
            normal_avg = sum(normal_list) / len(normal_list)
            downtime_seconds = 0.0
            for abnormal_val in abnormal_list:
                downtime_seconds += (abnormal_val - normal_avg)
            downtime_seconds = max(downtime_seconds, 0)
            downtime_seconds = round(downtime_seconds, 3)
            downtime_formatted = format_seconds_to_time(downtime_seconds)
        else:
            downtime_seconds = 0
            downtime_formatted = format_seconds_to_time(0)
        
        if normal_list:
            normal_avg = sum(normal_list) / len(normal_list)
            uph = round((3600 / (normal_avg / 4)) / 2, 2)
        else:
            uph = ""
        
        effective_total = total_seconds - planned_seconds
        if effective_total > 0:
            eff_value = (effective_total - downtime_seconds) / effective_total
            eff_percent = round(eff_value * 100, 2)
        else:
            eff_percent = ""
        
        capacity_data[module_name] = {
            "total_seconds": total_seconds,
            "total_formatted": total_formatted,
            "planned_seconds": planned_seconds,
            "planned_formatted": planned_formatted,
            "downtime_seconds": downtime_seconds,
            "downtime_formatted": downtime_formatted,
            "uph": uph,
            "eff": f"{eff_percent}%" if eff_percent != "" else ""
        }
    
    # 回写产能数据（从产能分析表头下一行开始）
    data_start_row_for_capacity = 2  # 表头在第1行
    for row_offset, key in enumerate(["total_seconds", "total_formatted", "planned_seconds", 
                                       "planned_formatted", "downtime_seconds", "downtime_formatted", 
                                       "uph", "eff"], start=0):
        row = data_start_row_for_capacity + row_offset
        for col_offset, module_name in enumerate(module_names, start=2):
            val = capacity_data[module_name].get(key, "")
            cell = summary_ws.cell(row=row, column=col_offset)
            cell.value = val
            cell.alignment = center_alignment
            cell.border = thin_border
            if val != "":
                cell.fill = blue_fill_summary
    
    # 更新current_row到产能分析结束位置
    current_row = data_start_row_for_capacity + len(capacity_labels)
    
    # ============================================================
    # 空一行，然后写周期数据分析
    # ============================================================
    current_row += 1  # 空行
    
    # 为每个模块统计三类周期
    stats_data = {}
    for module_name in module_names:
        cycles = module_cycles.get(module_name, [])
        normal_list = []
        abnormal_list = []
        planned_list = []
        for val in cycles:
            if val > planned_threshold:
                planned_list.append(val)
            elif val > cycle_threshold:
                abnormal_list.append(val)
            else:
                normal_list.append(val)
        stats_data[module_name] = {
            "normal": normal_list,
            "abnormal": abnormal_list,
            "planned": planned_list
        }
    
    # 周期数据分析表头
    summary_ws.cell(row=current_row, column=1, value="周期数据分析")
    summary_ws.cell(row=current_row, column=1).font = Font(bold=True, size=12)
    summary_ws.cell(row=current_row, column=1).alignment = center_alignment
    
    for col_idx, module_name in enumerate(module_names, start=2):
        cell = summary_ws.cell(row=current_row, column=col_idx)
        cell.value = module_name
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border
    
    current_row += 1
    
    # 统计行标签
    stat_labels = [
        "正常周期数",
        "正常周期最大CT值",
        "正常周期最小CT值",
        "正常周期平均CT值",
        "异常周期数",
        "异常周期最大CT值",
        "异常周期最小CT值",
        "异常周期平均CT值",
        "计划性停机数",
        "计划性停机最大CT值",
        "计划性停机最小CT值",
        "计划性停机平均CT值"
    ]
    
    # 写入统计行标签
    stat_start_row = current_row
    for row_offset, label in enumerate(stat_labels, start=0):
        row = stat_start_row + row_offset
        cell = summary_ws.cell(row=row, column=1)
        cell.value = label
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border
    
    # 填充统计数据
    for col_offset, module_name in enumerate(module_names, start=2):
        stats = stats_data.get(module_name, {"normal": [], "abnormal": [], "planned": []})
        normal = stats["normal"]
        abnormal = stats["abnormal"]
        planned = stats["planned"]
        
        normal_count = len(normal)
        normal_max = max(normal) if normal else ""
        normal_min = min(normal) if normal else ""
        normal_avg = round(sum(normal) / len(normal), 3) if normal else ""
        
        abnormal_count = len(abnormal)
        abnormal_max = max(abnormal) if abnormal else ""
        abnormal_min = min(abnormal) if abnormal else ""
        abnormal_avg = round(sum(abnormal) / len(abnormal), 3) if abnormal else ""
        
        planned_count = len(planned)
        planned_max = max(planned) if planned else ""
        planned_min = min(planned) if planned else ""
        planned_avg = round(sum(planned) / len(planned), 3) if planned else ""
        
        values = [
            normal_count, normal_max, normal_min, normal_avg,
            abnormal_count, abnormal_max, abnormal_min, abnormal_avg,
            planned_count, planned_max, planned_min, planned_avg
        ]
        
        color_map = {
            0: green_fill_summary, 1: green_fill_summary, 2: green_fill_summary, 3: green_fill_summary,
            4: light_red_fill_summary, 5: light_red_fill_summary, 6: light_red_fill_summary, 7: light_red_fill_summary,
            8: orange_fill_summary, 9: orange_fill_summary, 10: orange_fill_summary, 11: orange_fill_summary
        }
        
        for row_offset, val in enumerate(values):
            row = stat_start_row + row_offset
            cell = summary_ws.cell(row=row, column=col_offset)
            cell.value = val
            cell.alignment = center_alignment
            cell.border = thin_border
            if isinstance(val, (int, float)) and val != "":
                cell.fill = color_map.get(row_offset)
    
    # 更新current_row到周期数据分析结束
    current_row = stat_start_row + len(stat_labels)
    
    # ============================================================
    # 空一行，然后写周期明细（原来的周期列表）
    # ============================================================
    current_row += 1  # 空行
    
    # 周期明细表头
    summary_ws.cell(row=current_row, column=1, value="周期明细")
    summary_ws.cell(row=current_row, column=1).font = Font(bold=True, size=12)
    summary_ws.cell(row=current_row, column=1).alignment = center_alignment
    
    for col_idx, module_name in enumerate(module_names, start=2):
        cell = summary_ws.cell(row=current_row, column=col_idx)
        cell.value = module_name
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border
    
    current_row += 1
    
    # 写入周期数据
    for cycle_idx in range(1, max_cycles + 1):
        row = current_row + cycle_idx - 1
        summary_ws.cell(row=row, column=1, value=f"第{cycle_idx}周期")
        summary_ws.cell(row=row, column=1).alignment = center_alignment
        summary_ws.cell(row=row, column=1).border = thin_border
        
        for col_idx, module_name in enumerate(module_names, start=2):
            cycles = module_cycles.get(module_name, [])
            if cycle_idx - 1 < len(cycles):
                val = cycles[cycle_idx - 1]
                cell = summary_ws.cell(row=row, column=col_idx, value=val)
                cell.alignment = center_alignment
                cell.border = thin_border
                if val > planned_threshold:
                    cell.fill = orange_fill_summary
                elif val > cycle_threshold:
                    cell.fill = red_fill_summary
            else:
                cell = summary_ws.cell(row=row, column=col_idx, value="")
                cell.alignment = center_alignment
                cell.border = thin_border
    
    # 调整Summary列宽
    summary_ws.column_dimensions['A'].width = 26
    for col_idx in range(2, len(module_names) + 2):
        summary_ws.column_dimensions[get_column_letter(col_idx)].width = 22
    
    print(f"✅ Summary汇总页已创建（分析置顶），共 {max_cycles} 个有效周期，{len(module_names)} 个模块")
    print(f"   📌 布局顺序：产能分析 → 周期数据分析 → 周期明细")
    print(f"   📌 计划性停机阈值: {planned_threshold}秒（{planned_threshold/60:.0f}分钟）")
    print(f"   📌 EFF = (生产总时间 - 计划性停机 - 宕机时间) / (生产总时间 - 计划性停机)")
    
    # 保存文件
    if len(wb.sheetnames) > 0:
        wb.save(output_file_path)
        print(f"✅ 转换完成！Excel文件已保存为：{output_file_path}")
    else:
        print("❌ 未匹配到任何数据，未生成文件。")
    
    return output_file_path


# ============================================================
# GUI文件选择函数
# ============================================================

def select_file():
    """弹窗选择TXT日志文件"""
    root = tk.Tk()
    root.withdraw()  # 隐藏主窗口
    root.attributes('-topmost', True)  # 窗口置顶，防止被遮挡
    file_path = filedialog.askopenfilename(
        title="请选择机台日志文件（.log 或 .txt）",
        filetypes=[
            ("日志文件", "*.log"),
            ("文本文件", "*.txt"),
            ("所有文件", "*.*")
        ]
    )
    root.destroy()  # 释放资源
    return file_path


# ============================================================
# 程序入口（弹窗选择文件）
# ============================================================
if __name__ == "__main__":
    # 弹窗选择文件
    txt文件路径 = select_file()
    
    if txt文件路径:
        # 配置：要筛选的关键词 和 对应的Sheet名称
        筛选配置 = {
            "模块名称:取料1": "取料1",
            "模块名称:取料2": "取料2",
        }
        表头 = ["日期", "时间", "动作时间", "模块名称", "动作名称"]
        
        print(f"📂 正在处理文件：{txt文件路径}")
        print("=" * 60)
        
        split_log_by_module_with_ct(
            input_file_path=txt文件路径,
            module_keywords=list(筛选配置.keys()),
            sheet_names=list(筛选配置.values()),
            headers=表头,
            trigger_keyword="动作名称:放熟料完成",
            ct_threshold=2.5,
            cycle_threshold=10.0,
            planned_threshold=900
        )
        
        print("\n✅ 处理完成！")
        input("按Enter键退出...")
    else:
        print("未选择文件，程序退出")
        input("按Enter键退出...")