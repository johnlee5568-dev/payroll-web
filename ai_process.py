#!/usr/bin/env python3
"""
AI照片识别处理器
直接调用AI视觉API识别打卡记录，填充到Excel
"""
import os
import sys
import json
import base64
import openpyxl
from datetime import datetime
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

HOURLY_RATE = 1225

def load_config():
    """加载配置"""
    config_path = os.path.join(os.path.dirname(__file__), 'config.json')
    if os.path.exists(config_path):
        with open(config_path, 'r') as f:
            return json.load(f)
    return {}

def setup_sheet(ws):
    """设置Sheet格式"""
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    
    headers = ["日期", "上班1", "下班1", "上班2", "下班2", "休息时间(小时)", "当日实际工时(公式)", "当日工资(1225/h)"]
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
    ws.column_dimensions['G'].width = 22
    ws.column_dimensions['H'].width = 20

def create_excel_template():
    """创建空白Excel模板"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    employees = [
        "佐藤", "李军", "温家红", "李丽", "陆体龙",
        "田中美绪", "松坂纱知", "古岛瑞己", "木村绯里",
        "心语", "历佳轩", "葛"
    ]
    
    for name in employees:
        ws = wb.create_sheet(title=name)
        setup_sheet(ws)
    
    return wb

def encode_image(image_path):
    """将图片转为base64"""
    with open(image_path, 'rb') as f:
        return base64.b64encode(f.read()).decode('utf-8')

def call_minimax_vision(api_key, model, image_base64, prompt):
    """调用MiniMax视觉API"""
    import urllib.request
    
    url = "https://api.minimaxi.com/v1/v1/vision"
    
    payload = {
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_base64}"}},
                    {"type": "text", "text": prompt}
                ]
            }
        ]
    }
    
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        url,
        data=data,
        headers={
            'Content-Type': 'application/json',
            'Authorization': f'Bearer {api_key}'
        },
        method='POST'
    )
    
    with urllib.request.urlopen(req, timeout=60) as response:
        result = json.loads(response.read().decode('utf-8'))
        return result['choices'][0]['message']['content']

def call_openai_vision(api_key, model, image_base64, prompt):
    """调用OpenAI视觉API"""
    import urllib.request
    
    url = "https://api.openai.com/v1/chat/completions"
    
    payload = {
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_base64}"}},
                    {"type": "text", "text": prompt}
                ]
            }
        ],
        "max_tokens": 4000
    }
    
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        url,
        data=data,
        headers={
            'Content-Type': 'application/json',
            'Authorization': f'Bearer {api_key}'
        },
        method='POST'
    )
    
    with urllib.request.urlopen(req, timeout=60) as response:
        result = json.loads(response.read().decode('utf-8'))
        return result['choices'][0]['message']['content']

def parse_attendance_data(ai_response):
    """解析AI返回的考勤数据"""
    import re
    
    # 尝试从AI回复中提取结构化数据
    # 期望格式：员工名: 日期,上班1,下班1,上班2,下班2,休息
    employees_data = {}
    
    lines = ai_response.strip().split('\n')
    current_employee = None
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
        
        # 匹配员工名行
        for emp in ["佐藤", "李军", "温家红", "李丽", "陆体龙", "田中美绪", "松坂纱知", "古岛瑞己", "木村绯里", "心语", "历佳轩", "葛"]:
            if emp in line and ('月' in line or '日' in line):
                current_employee = emp
                break
            elif emp in line and ':' in line:
                current_employee = emp
                break
        
        if not current_employee:
            continue
        
        # 解析日期和时间
        # 格式如: 3月18日, 10:00, 14:30, 15:40, 20:00, 0
        match = re.search(r'(\d{1,2})月(\d{1,2})日.*?(\d{1,2}:\d{2}).*?(\d{1,2}:\d{2})', line)
        if match:
            month, day, in1, out1 = match.groups()
            date = f"{month}月{day}日"
            
            # 尝试提取第二段
            match2 = re.search(r'(\d{1,2}:\d{2}).*?(\d{1,2}:\d{2})', line[line.find(out1)+len(out1):])
            in2, out2 = match2.groups() if match2 else (None, None)
            
            # 尝试提取休息时间
            rest_match = re.search(r'休息[：:]?\s*(\d+\.?\d*)', line)
            rest = float(rest_match.group(1)) if rest_match else 0
            
            if current_employee not in employees_data:
                employees_data[current_employee] = []
            employees_data[current_employee].append((date, in1, out1, in2, out2, rest))
    
    return employees_data

def process_photos(session_id, photo_paths):
    """处理照片并生成Excel"""
    config = load_config()
    provider = config.get('ai_provider', 'openai')
    
    prompt = """请仔细识别这张员工打卡记录照片，提取所有考勤数据。

返回格式要求：
- 员工姓名
- 日期（格式：3月18日）
- 上班时间1（格式：HH:MM）
- 下班时间1（格式：HH:MM）
- 如果有第二段上班：上班时间2、下班时间2
- 休息时间（小时数）

请尽量完整提取所有能看清的记录。"""

    all_data = {}
    
    for i, photo_path in enumerate(photo_paths):
        print(f"正在识别第 {i+1}/{len(photo_paths)} 张照片...")
        
        image_b64 = encode_image(photo_path)
        
        try:
            if provider == 'minimax':
                api_key = config.get('minimax', {}).get('api_key', '')
                model = config.get('minimax', {}).get('model', 'minimax/MiniMax-V2-Turbo')
                response = call_minimax_vision(api_key, model, image_b64, prompt)
            else:
                api_key = config.get('openai', {}).get('api_key', '')
                model = config.get('openai', {}).get('model', 'gpt-4o')
                response = call_openai_vision(api_key, model, image_b64, prompt)
            
            print(f"AI回复: {response[:200]}...")
            
            # 解析数据
            employees_data = parse_attendance_data(response)
            
            for emp, entries in employees_data.items():
                if emp not in all_data:
                    all_data[emp] = []
                all_data[emp].extend(entries)
                
        except Exception as e:
            print(f"处理第 {i+1} 张照片出错: {e}")
            continue
    
    # 生成Excel
    wb = create_excel_template()
    
    for emp_name, entries in all_data.items():
        if emp_name in wb.sheetnames:
            ws = wb[emp_name]
            for row_idx, entry in enumerate(entries[:24], start=2):  # 最多24行
                date, in1, out1, in2, out2, rest = entry
                ws.cell(row=row_idx, column=1, value=date)
                
                if in1:
                    t1 = datetime.strptime(in1, "%H:%M").time()
                    ws.cell(row=row_idx, column=2, value=t1).number_format = 'HH:MM'
                if out1:
                    t2 = datetime.strptime(out1, "%H:%M").time()
                    ws.cell(row=row_idx, column=3, value=t2).number_format = 'HH:MM'
                if in2:
                    t3 = datetime.strptime(in2, "%H:%M").time()
                    ws.cell(row=row_idx, column=4, value=t3).number_format = 'HH:MM'
                if out2:
                    t4 = datetime.strptime(out2, "%H:%M").time()
                    ws.cell(row=row_idx, column=5, value=t4).number_format = 'HH:MM'
                if rest:
                    ws.cell(row=row_idx, column=6, value=rest)
    
    # 保存
    output_dir = os.path.join(os.path.dirname(__file__), 'output')
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, f'工资结算_{session_id}.xlsx')
    wb.save(output_path)
    
    return output_path

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("用法: python3 ai_process.py <session_id>")
        sys.exit(1)
    
    session_id = sys.argv[1]
    uploads_dir = os.path.join(os.path.dirname(__file__), 'uploads', session_id)
    
    if not os.path.exists(uploads_dir):
        print(f"错误: 找不到session {session_id}")
        sys.exit(1)
    
    # 获取所有照片
    photos = []
    for f in os.listdir(uploads_dir):
        if f.endswith(('.jpg', '.jpeg', '.png', '.bmp')):
            photos.append(os.path.join(uploads_dir, f))
    
    if not photos:
        print(f"错误: 没有找到照片")
        sys.exit(1)
    
    print(f"开始处理 {len(photos)} 张照片...")
    result_path = process_photos(session_id, photos)
    print(f"完成: {result_path}")
