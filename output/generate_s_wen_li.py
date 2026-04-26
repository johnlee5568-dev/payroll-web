#!/usr/bin/env python3
"""生成S温李丽打卡记录的Excel"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime, time

HOURLY_RATE = 1225

def setup_sheet(ws, name):
    """设置Sheet格式"""
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    
    headers = ["日期", "上班1", "下班1", "上班2", "下班2", "休息时间(小时)", "当日实际工时", "当日工资"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border
    
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 10
    ws.column_dimensions['E'].width = 10
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 12

def time_str_to_time(s):
    if not s:
        return None
    parts = s.split(':')
    return time(int(parts[0]), int(parts[1]))

def calc_hours(in1, out1, in2, out2, rest):
    h = 0
    if in1 and out1:
        t1 = datetime.combine(datetime.today(), out1) - datetime.combine(datetime.today(), in1)
        h += t1.total_seconds() / 3600
    if in2 and out2:
        t2 = datetime.combine(datetime.today(), out2) - datetime.combine(datetime.today(), in2)
        h += t2.total_seconds() / 3600
    return max(0, h - (rest or 0))

# Satoho的数据
satoho_data = [
    ("2/25", "10:00", "22:20", "", "", 1),
    ("2/26", "10:00", "23:20", "", "", 0.5),
    ("2/27", "10:20", "23:20", "", "", 0),
    ("2/28", "10:00", "23:00", "", "", 1.5),
    ("3/1", "10:00", "22:40", "", "", 1),
    ("3/3", "10:00", "17:10", "", "", 0),
    ("3/5", "10:00", "17:50", "", "", 0),
    ("3/18", "10:00", "14:30", "15:40", "20:00", 0),
    ("3/19", "14:30", "22:00", "", "", 0),
    ("3/20", "10:00", "17:00", "", "", 0.5),
    ("3/21", "10:00", "17:00", "", "", 0.5),
    ("3/22", "10:00", "22:30", "", "", 1),
    ("3/26", "10:00", "17:00", "", "", 1),
    ("3/27", "10:00", "22:40", "", "", 1),
    ("3/28", "10:00", "17:00", "", "", 1),
    ("3/29", "10:00", "22:20", "", "", 1),
    ("4/1", "10:00", "23:00", "", "", 1),
    ("4/2", "10:00", "17:00", "", "", 0.67),
    ("4/3", "17:00", "22:30", "", "", 0),
    ("4/4", "10:00", "22:40", "", "", 2),
    ("4/5", "10:00", "23:00", "", "", 0.67),
    ("4/7", "10:00", "16:00", "", "", 0),
    ("4/8", "10:00", "23:00", "", "", 0),
    ("4/10", "10:00", "23:00", "", "", 2.5),
    ("4/12", "19:00", "22:20", "", "", 0),
]

# 温家纪的数据
wenjiaji_data = [
    ("2/24", "10:00", "15:00", "15:30", "20:00", 0),
    ("3/1", "10:00", "15:30", "16:30", "20:40", 0),
    ("3/4", "10:00", "14:50", "15:50", "20:00", 0),
    ("3/5", "10:00", "15:00", "", "", 0),
    ("3/6", "10:00", "15:00", "16:00", "22:00", 0),
    ("3/8", "09:40", "14:00", "15:00", "20:00", 0),
    ("3/9", "10:00", "14:30", "15:30", "19:00", 0),
    ("3/10", "12:00", "13:10", "14:00", "20:00", 0),
    ("3/12", "10:00", "17:00", "", "", 0),
    ("3/15", "10:00", "15:20", "15:50", "20:00", 0),
    ("3/18", "10:00", "17:00", "18:00", "20:00", 0),
    ("3/19", "10:20", "14:00", "15:00", "20:00", 0),
    ("3/20", "10:00", "15:30", "", "", 0),
    ("3/22", "10:00", "14:15", "15:15", "20:00", 0),
    ("3/25", "10:00", "15:10", "15:40", "20:00", 0),
    ("3/27", "10:00", "14:15", "15:15", "20:00", 0),
    ("3/29", "10:00", "16:00", "17:00", "20:00", 0),
    ("3/30", "10:00", "15:50", "16:10", "17:00", 0),
    ("4/1", "10:00", "16:10", "17:00", "20:00", 0),
    ("4/2", "10:00", "14:00", "14:50", "20:00", 0),
    ("4/5", "12:00", "17:30", "18:00", "20:40", 0),
    ("4/8", "10:00", "14:20", "15:20", "20:00", 0),
    ("4/9", "10:00", "13:40", "14:40", "17:00", 0),
    ("4/10", "09:30", "14:00", "", "", 0),
    ("4/12", "10:00", "15:25", "15:45", "20:00", 0),
    ("4/13", "10:00", "14:00", "", "", 0),
    ("4/14", "10:00", "14:25", "15:00", "20:20", 0),
    ("4/15", "10:00", "13:20", "14:20", "17:00", 0),
]

# 李丽的数据
lili_data = [
    ("2/26", "10:00", "14:30", "", "", 0),
    ("2/27", "10:00", "14:30", "", "", 0),
    ("2/28", "10:00", "15:00", "", "", 0),
    ("3/1", "13:00", "22:20", "", "", 0),
    ("3/5", "10:00", "15:00", "", "", 0),
    ("3/8", "10:00", "14:00", "15:00", "21:20", 0),
    ("3/10", "10:00", "15:00", "", "", 0),
    ("3/13", "10:00", "15:50", "", "", 0),
    ("3/15", "10:00", "16:00", "", "", 0),
    ("3/16", "10:00", "17:00", "", "", 0.75),
    ("3/17", "10:00", "17:00", "", "", 0.75),
    ("3/19", "10:00", "15:00", "", "", 0),
    ("3/23", "10:00", "17:00", "", "", 0.5),
    ("3/24", "10:00", "17:00", "", "", 0.5),
    ("3/25", "10:00", "15:30", "", "", 0),
    ("3/29", "10:00", "22:00", "", "", 0.67),
    ("3/30", "10:00", "17:00", "", "", 0.33),
    ("3/31", "10:00", "17:00", "", "", 0.75),
    ("4/3", "12:00", "17:00", "", "", 0),
    ("4/4", "15:00", "22:40", "", "", 1),
    ("4/6", "10:00", "15:00", "", "", 0),
    ("4/7", "10:00", "17:00", "", "", 0.75),
    ("4/9", "10:00", "16:30", "", "", 0.5),
    ("4/11", "14:30", "21:30", "", "", 0.5),
    ("4/13", "10:00", "17:00", "", "", 0.75),
    ("4/14", "10:00", "13:00", "", "", 0),
    ("4/15", "10:00", "21:00", "", "", 1),
]

def create_employee_sheet(wb, name, data):
    ws = wb.create_sheet(title=name)
    setup_sheet(ws, name)
    
    total_hours = 0
    total_wage = 0
    
    for row_idx, entry in enumerate(data, start=2):
        date, in1, out1, in2, out2, rest = entry
        
        ws.cell(row=row_idx, column=1, value=date)
        
        if in1:
            t = time_str_to_time(in1)
            ws.cell(row=row_idx, column=2, value=t).number_format = 'HH:MM'
        if out1:
            t = time_str_to_time(out1)
            ws.cell(row=row_idx, column=3, value=t).number_format = 'HH:MM'
        if in2:
            t = time_str_to_time(in2)
            ws.cell(row=row_idx, column=4, value=t).number_format = 'HH:MM'
        if out2:
            t = time_str_to_time(out2)
            ws.cell(row=row_idx, column=5, value=t).number_format = 'HH:MM'
        
        ws.cell(row=row_idx, column=6, value=rest)
        
        # 计算工时
        t_in1 = time_str_to_time(in1) if in1 else None
        t_out1 = time_str_to_time(out1) if out1 else None
        t_in2 = time_str_to_time(in2) if in2 else None
        t_out2 = time_str_to_time(out2) if out2 else None
        
        hours = calc_hours(t_in1, t_out1, t_in2, t_out2, rest)
        wage = hours * HOURLY_RATE
        
        ws.cell(row=row_idx, column=7, value=round(hours, 2))
        ws.cell(row=row_idx, column=8, value=int(wage))
        
        total_hours += hours
        total_wage += wage
    
    # 合计行
    ws.cell(row=len(data)+2, column=6, value="合计:")
    ws.cell(row=len(data)+2, column=7, value=round(total_hours, 2))
    ws.cell(row=len(data)+2, column=8, value=int(total_wage))

# 创建Excel
wb = openpyxl.Workbook()
wb.remove(wb.active)

create_employee_sheet(wb, "佐藤", satoho_data)
create_employee_sheet(wb, "温家红", wenjiaji_data)
create_employee_sheet(wb, "李丽", lili_data)

# 保存
output_path = "/root/.openclaw/workspace/payroll-web/output/S温李丽_工资结算.xlsx"
wb.save(output_path)
print(f"已生成: {output_path}")

# 计算总工资
print(f"\n=== 汇总 ===")
print(f"Satoho: {sum(calc_hours(time_str_to_time(r[1]) if r[1] else None, time_str_to_time(r[2]) if r[2] else None, time_str_to_time(r[3]) if r[3] else None, time_str_to_time(r[4]) if r[4] else None, r[5]) for r in satoho_data):.1f}小时")
print(f"温家纪: {sum(calc_hours(time_str_to_time(r[1]) if r[1] else None, time_str_to_time(r[2]) if r[2] else None, time_str_to_time(r[3]) if r[3] else None, time_str_to_time(r[4]) if r[4] else None, r[5]) for r in wenjiaji_data):.1f}小时")
print(f"李丽: {sum(calc_hours(time_str_to_time(r[1]) if r[1] else None, time_str_to_time(r[2]) if r[2] else None, time_str_to_time(r[3]) if r[3] else None, time_str_to_time(r[4]) if r[4] else None, r[5]) for r in lili_data):.1f}小时")
