#!/usr/bin/env python3
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from datetime import datetime

def parse_time(t):
    """Parse time string to hours as float"""
    if not t or t == '-' or t == '无记录':
        return 0
    t = str(t).strip()
    if '/' in t:
        parts = t.split('/')
        first = parse_time(parts[0])
        if len(parts) > 1:
            return parse_time(parts[1])
        return first
    t = t.replace('h', ':').replace('min', '').replace(' ', '')
    formats = ['%H:%M', '%H:%M:%S', '%H', '%I:%M']
    for fmt in formats:
        try:
            dt = datetime.strptime(t, fmt)
            return dt.hour + dt.minute/60
        except:
            pass
    return 0

def parse_rest(t):
    """Parse rest time to hours as float"""
    if not t or t == '-' or t == '无记录' or t == '不休':
        return 0
    t = str(t).strip()
    if '不分' in t or '不分段' in t:
        return 0
    h = 0
    if 'h' in t or '小时' in t or 'H' in t:
        try:
            num = ''.join(c for c in t if c in '0123456789.')
            h = float(num) if num else 0
        except:
            h = 0
    elif 'min' in t or '分钟' in t or 'min' in t.lower():
        try:
            num = ''.join(c for c in t if c in '0123456789.')
            h = float(num)/60
        except:
            h = 0
    return h

def calc_hours(start, end, rest):
    """Calculate net work hours"""
    if start == 0 or end == 0:
        return 0
    total = end - start
    if total < 0:
        total += 24
    r = parse_rest(rest)
    return max(0, total - r)

def to_excel(data, output_path, hourly_rate=1225):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "工资计算"
    
    # Styles
    header_font = Font(bold=True, size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font_white = Font(bold=True, size=11, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    money_fmt = '#,##0'
    
    # Headers
    headers = ['员工', '日期', '上班', '下班', '休息', '工时', '工资']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
    
    row = 2
    for emp_name, records in data.items():
        for rec in records:
            date, start, end, rest = rec['date'], rec['start'], rec['end'], rec['rest']
            hours = calc_hours(start, end, rest)
            wage = round(hours * hourly_rate)
            
            ws.cell(row=row, column=1, value=emp_name).border = thin_border
            ws.cell(row=row, column=2, value=date).border = thin_border
            ws.cell(row=row, column=3, value=f"{int(start)}:{int((start%1)*60):02d}" if start else '-').border = thin_border
            ws.cell(row=row, column=4, value=f"{int(end)}:{int((end%1)*60):02d}" if end else '-').border = thin_border
            ws.cell(row=row, column=5, value=str(rest) if rest else '-').border = thin_border
            ws.cell(row=row, column=6, value=hours).border = thin_border
            ws.cell(row=row, column=6).number_format = '0.00'
            ws.cell(row=row, column=7, value=wage).border = thin_border
            ws.cell(row=row, column=7).number_format = money_fmt
            row += 1
    
    # Summary section
    row += 1
    ws.cell(row=row, column=1, value="合计").font = Font(bold=True)
    ws.cell(row=row, column=6, value=f"=SUM(F2:F{row-1})").font = Font(bold=True)
    ws.cell(row=row, column=7, value=f"=SUM(G2:G{row-1})").font = Font(bold=True)
    ws.cell(row=row, column=7).number_format = money_fmt
    
    for col in range(1, 8):
        ws.column_dimensions[chr(64+col)].width = 14
    ws.column_dimensions['A'].width = 12
    
    wb.save(output_path)

# === 449a3f92: 佐藤、温家红、李丽 ===
data_449a3f92 = {
    "佐藤": [
        {"date":"2/24","start":10,"end":22.33,"rest":"1h"},
        {"date":"2/26","start":10.17,"end":23.5,"rest":"0.5h"},
        {"date":"2/27","start":10.33,"end":23.33,"rest":"-"},
        {"date":"2/28","start":10,"end":23,"rest":"1.5h"},
        {"date":"3/1","start":10,"end":22.67,"rest":"1h"},
        {"date":"3/3","start":10,"end":17.17,"rest":"-"},
        {"date":"3/5","start":10,"end":17.83,"rest":"-"},
        {"date":"3/18","start":10,"end":20,"rest":"1h10m"},
        {"date":"3/19","start":14.5,"end":22,"rest":"-"},
        {"date":"3/20","start":10,"end":17,"rest":"0.5h"},
        {"date":"3/21","start":10,"end":17,"rest":"0.5h"},
        {"date":"3/22","start":10,"end":22.5,"rest":"1h"},
        {"date":"3/26","start":10,"end":17,"rest":"1h"},
        {"date":"3/27","start":10,"end":22,"rest":"1h"},
        {"date":"3/28","start":10,"end":17,"rest":"-"},
        {"date":"3/29","start":10,"end":22.33,"rest":"1h"},
        {"date":"4/1","start":10,"end":23,"rest":"1h"},
        {"date":"4/2","start":10,"end":17,"rest":"40min"},
        {"date":"4/3","start":17,"end":22.5,"rest":"-"},
        {"date":"4/4","start":10,"end":22.67,"rest":"2h"},
        {"date":"4/5","start":10,"end":23,"rest":"40min"},
        {"date":"4/7","start":10,"end":14,"rest":"-"},
        {"date":"4/8","start":10,"end":23,"rest":"-"},
        {"date":"4/10","start":10,"end":23,"rest":"2h30min"},
        {"date":"4/12","start":19,"end":22.33,"rest":"-"},
    ],
    "温家红": [
        {"date":"2/24","start":10,"end":20,"rest":"30min"},
        {"date":"3/1","start":10,"end":20.67,"rest":"1h"},
        {"date":"3/4","start":10,"end":20,"rest":"1h"},
        {"date":"3/5","start":10,"end":15,"rest":"-"},
        {"date":"3/6","start":10,"end":22,"rest":"1h"},
        {"date":"3/8","start":9.67,"end":20,"rest":"1h"},
        {"date":"3/9","start":10,"end":19,"rest":"1h"},
        {"date":"3/10","start":10,"end":20,"rest":"50min"},
        {"date":"3/12","start":10,"end":17,"rest":"-"},
        {"date":"3/15","start":10,"end":20,"rest":"30min"},
        {"date":"3/18","start":10,"end":20,"rest":"1h"},
        {"date":"3/19","start":10,"end":20,"rest":"1h"},
        {"date":"3/20","start":10,"end":15.5,"rest":"-"},
        {"date":"3/22","start":10,"end":20,"rest":"1h"},
        {"date":"3/25","start":10,"end":20,"rest":"30min"},
        {"date":"3/27","start":10,"end":20,"rest":"1h"},
        {"date":"3/29","start":10,"end":20,"rest":"1h"},
        {"date":"3/30","start":10,"end":17,"rest":"20min"},
        {"date":"4/1","start":10,"end":20,"rest":"50min"},
        {"date":"4/2","start":10,"end":20,"rest":"50min"},
        {"date":"4/5","start":12,"end":20.17,"rest":"30min"},
        {"date":"4/8","start":10,"end":20,"rest":"1h"},
        {"date":"4/9","start":10,"end":17,"rest":"1h"},
        {"date":"4/10","start":9.5,"end":14,"rest":"-"},
        {"date":"4/12","start":10,"end":20,"rest":"20min"},
        {"date":"4/13","start":10,"end":14,"rest":"-"},
        {"date":"4/14","start":10,"end":20.33,"rest":"35min"},
        {"date":"4/15","start":10,"end":17,"rest":"1h"},
    ],
    "李丽": [
        {"date":"2/26","start":10,"end":14.5,"rest":"-"},
        {"date":"2/27","start":10,"end":14.5,"rest":"-"},
        {"date":"2/28","start":10,"end":15,"rest":"-"},
        {"date":"3/1","start":13,"end":22.33,"rest":"-"},
        {"date":"3/5","start":10,"end":15,"rest":"-"},
        {"date":"3/8","start":10,"end":21.33,"rest":"1h"},
        {"date":"3/10","start":10,"end":15,"rest":"-"},
        {"date":"3/13","start":10,"end":15.83,"rest":"-"},
        {"date":"3/15","start":10,"end":16,"rest":"-"},
        {"date":"3/16","start":10,"end":17,"rest":"45min"},
        {"date":"3/17","start":10,"end":17,"rest":"45min"},
        {"date":"3/19","start":10,"end":15,"rest":"-"},
        {"date":"3/23","start":10,"end":17,"rest":"30min"},
        {"date":"3/24","start":10,"end":17,"rest":"30min"},
        {"date":"3/25","start":10,"end":15.5,"rest":"-"},
        {"date":"3/29","start":10,"end":22,"rest":"40min"},
        {"date":"3/30","start":10,"end":17,"rest":"20min"},
        {"date":"3/31","start":10,"end":17,"rest":"45min"},
        {"date":"4/3","start":12,"end":17,"rest":"-"},
        {"date":"4/4","start":15,"end":22.67,"rest":"1h"},
        {"date":"4/6","start":10,"end":15,"rest":"-"},
        {"date":"4/7","start":10,"end":17,"rest":"45min"},
        {"date":"4/9","start":10,"end":16.5,"rest":"30min"},
        {"date":"4/11","start":14.5,"end":21.5,"rest":"30min"},
        {"date":"4/13","start":10,"end":17,"rest":"45min"},
        {"date":"4/14","start":10,"end":13,"rest":"-"},
        {"date":"4/15","start":10,"end":21,"rest":"1h"},
    ]
}

# === 4b70a5ca & 6c62a0cf: 体心佳 same photo ===
data_4b70a5ca = {
    "陆体龙": [
        {"date":"3/22","start":10,"end":21.5,"rest":"1h"},
        {"date":"3/26","start":10,"end":21.5,"rest":"1h"},
        {"date":"4/3","start":10,"end":21.5,"rest":"1h"},
        {"date":"4/6","start":10,"end":21,"rest":"1h"},
        {"date":"4/9","start":10,"end":22,"rest":"1h"},
    ],
    "心语": [
        {"date":"3/20","start":15,"end":22.92,"rest":"1h"},
        {"date":"3/21","start":10,"end":21.5,"rest":"1h"},
        {"date":"3/28","start":10,"end":21.5,"rest":"1h"},
        {"date":"3/30","start":10,"end":22,"rest":"1h"},
        {"date":"3/31","start":10,"end":21,"rest":"1h"},
        {"date":"4/4","start":10,"end":20.5,"rest":"2h"},
        {"date":"4/11","start":10,"end":22,"rest":"1h"},
    ],
    "历佳轩": [
        {"date":"3/24","start":16,"end":22.5,"rest":"-"},
        {"date":"3/25","start":16,"end":22.5,"rest":"-"},
        {"date":"3/26","start":10,"end":22.25,"rest":"1.5h"},
        {"date":"3/27","start":10,"end":15,"rest":"-"},
    ]
}

import os
os.makedirs("/root/.openclaw/workspace/payroll-web/output", exist_ok=True)

to_excel(data_449a3f92, "/root/.openclaw/workspace/payroll-web/output/工资结算_佐藤_温家红_李丽_0418_449a3f92.xlsx")
to_excel(data_4b70a5ca, "/root/.openclaw/workspace/payroll-web/output/工资结算_陆体龙_心语_历佳轩_0418_4b70a5ca.xlsx")

print("Excel files created successfully!")
