#!/usr/bin/env python3
"""重新处理98699499的照片"""
import os
import sys
import json
import base64
import urllib.request
import re
from datetime import datetime
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

HOURLY_RATE = 1225
UPLOADS_DIR = '/root/.openclaw/workspace/payroll-web/uploads'
OUTPUT_DIR = '/root/.openclaw/workspace/payroll-web/output'
API_KEY = 'AIzaSyBMD59h1-UbsEKUhNgOaRQqXBar6MwEb-M'
MODEL = 'gemini-2.5-flash'

def setup_sheet(ws):
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    
    headers = ["日期", "上班1", "下班1", "上班2", "下班2", "休息时间(小时)", "当日实际工时", "当日工资"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border
    
    for row in range(2, 26):
        for col in range(1, 9):
            ws.cell(row=row, column=col).alignment = center
            ws.cell(row=row, column=col).border = thin_border
        ws.cell(row=row, column=6, value=0)
        ws.cell(row=row, column=7, value=f'=(IF(ISBLANK(C{row}),0,MOD(C{row}-B{row},1)) + IF(ISBLANK(E{row}),0,MOD(E{row}-D{row},1)))*24 - F{row}')
        ws.cell(row=row, column=8, value=f'=G{row}*{HOURLY_RATE}')
    
    ws.cell(row=26, column=6, value="合计:")
    ws.cell(row=26, column=7, value='=SUM(G2:G25)')
    ws.cell(row=26, column=8, value='=SUM(H2:H25)')
    
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 10
    ws.column_dimensions['E'].width = 10
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 12

def call_gemini(photo_path):
    with open(photo_path, 'rb') as f:
        image_b64 = base64.b64encode(f.read()).decode('utf-8')
    
    prompt = """请仔细识别这张员工打卡记录照片，提取所有考勤数据。
严格按照以下JSON数组格式返回（只返回JSON，不要有其他文字）：
[
  {"employee": "员工姓名", "date": "日期如3月18日", "in1": "上班时间如10:00", "out1": "下班时间如17:00", "in2": "第二段上班时间", "out2": "第二段下班时间", "rest": 休息小时数},
  ...
]
注意：员工姓名必须是佐藤、李军、温家红、李丽、陆体龙、田中美绪、松坂纱知、古岛瑞己、木村绯里、心语、历佳轩、葛中的一"""

    url = f'https://generativelanguage.googleapis.com/v1beta/models/{MODEL}:generateContent?key={API_KEY}'
    payload = {
        'contents': [{'parts': [
            {'inlineData': {'mimeType': 'image/jpeg', 'data': image_b64[:500000]}},
            {'text': prompt}
        ]}],
        'generationConfig': {'maxOutputTokens': 4096}
    }
    
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(url, data=data, headers={'Content-Type': 'application/json'}, method='POST')
    
    with urllib.request.urlopen(req, timeout=120) as resp:
        result = json.loads(resp.read().decode())
        return result['candidates'][0]['content']['parts'][0]['text']

def parse_data(text):
    employees_data = {}
    
    # Extract JSON from ```json ... ```
    json_match = re.search(r'```json\s*(\[.*?\])\s*```', text, re.DOTALL)
    if json_match:
        try:
            items = json.loads(json_match.group(1))
            for item in items:
                emp = item.get('employee', '')
                if emp not in employees_data:
                    employees_data[emp] = []
                employees_data[emp].append((
                    item.get('date', ''),
                    item.get('in1', ''),
                    item.get('out1', ''),
                    item.get('in2', ''),
                    item.get('out2', ''),
                    float(item.get('rest', 0))
                ))
            print(f"JSON解析成功: {len(employees_data)}个员工")
            return employees_data
        except Exception as e:
            print(f"JSON解析失败: {e}")
    
    print("无法解析JSON")
    return {}

def time_str(s):
    if not s: return None
    h, m = map(int, s.split(':'))
    return openpyxl.cell.time(h, m)

def create_excel(employees_data, output_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    for name in ["佐藤", "李军", "温家红", "李丽", "陆体龙", "田中美绪", "松坂纱知", "古岛瑞己", "木村绯里", "心语", "历佳轩", "葛"]:
        ws = wb.create_sheet(title=name)
        setup_sheet(ws)
    
    for emp, entries in employees_data.items():
        if emp in wb.sheetnames:
            ws = wb[emp]
            for row_idx, entry in enumerate(entries[:24], start=2):
                date, in1, out1, in2, out2, rest = entry
                ws.cell(row=row_idx, column=1, value=date)
                if in1:
                    try:
                        ws.cell(row=row_idx, column=2, value=time_str(in1)).number_format = 'HH:MM'
                    except: pass
                if out1:
                    try:
                        ws.cell(row=row_idx, column=3, value=time_str(out1)).number_format = 'HH:MM'
                    except: pass
                if in2:
                    try:
                        ws.cell(row=row_idx, column=4, value=time_str(in2)).number_format = 'HH:MM'
                    except: pass
                if out2:
                    try:
                        ws.cell(row=row_idx, column=5, value=time_str(out2)).number_format = 'HH:MM'
                    except: pass
                if rest:
                    ws.cell(row=row_idx, column=6, value=rest)
    
    wb.save(output_path)
    print(f"Excel已保存: {output_path}")

def main():
    session_id = '98699499'
    session_folder = os.path.join(UPLOADS_DIR, session_id)
    photo_path = os.path.join(session_folder, '体心佳.jpg')
    
    print(f"处理照片: {photo_path}")
    
    # 调用Gemini
    text = call_gemini(photo_path)
    print(f"AI回复: {text[:500]}...")
    
    # 解析数据
    employees_data = parse_data(text)
    
    # 生成Excel
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    output_path = os.path.join(OUTPUT_DIR, f'工资结算_{session_id}.xlsx')
    create_excel(employees_data, output_path)
    
    # 更新任务状态
    task_file = os.path.join(session_folder, 'ai_task.json')
    with open(task_file, 'r') as f:
        task = json.load(f)
    task['status'] = 'done'
    task['ai_processed'] = True
    task['excel_path'] = output_path
    task['excel_name'] = f'工资结算_{session_id}.xlsx'
    task['completed_at'] = datetime.now().isoformat()
    with open(task_file, 'w') as f:
        json.dump(task, f, ensure_ascii=False)
    
    print("完成!")

if __name__ == '__main__':
    main()
