#!/usr/bin/env python3
"""
AI处理器 - 使用Google Gemini Vision识别打卡照片
"""
import os
import sys
import json
import base64
import urllib.request
import urllib.error
import re
from datetime import datetime
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

HOURLY_RATE = 1225

# 员工姓名繁简映射 - 包含所有可能的变体
NAME_MAP = {
    # 陆体龙
    '陸体龍': '陆体龙', '陆体龙': '陆体龙', '陆体龍': '陆体龙', '陸体龙': '陆体龙',
    # 心语
    '心語': '心语', '心语': '心语',
    # 历佳轩
    '歷佳軒': '历佳轩', '历佳轩': '历佳轩', '历佳軒': '历佳轩', '歷佳轩': '历佳轩',
    # 其他员工
    '佐藤': '佐藤', '李军': '李军', '温家红': '温家红', '温家紀': '温家红', '温家纪': '温家红',
    '李丽': '李丽', '李麗': '李丽',
    '田中美绪': '田中美绪', '田中美緒': '田中美绪',
    '松坂紗知': '松坂纱知', '松坂纱知': '松坂纱知', '松坂沙知': '松坂纱知',
    '古島瑞己': '古岛瑞己', '古岛瑞己': '古岛瑞己',
    '木村緋里': '木村绯里', '木村绯里': '木村绯里', '木村斐里': '木村绯里',
    '葛': '葛', '葛': '葛'
}

# 简化的关键匹配（用于模糊匹配）
SIMPLIFIED_KEYS = {
    '陆体龙': ['陆体龙', '陆体龍', '陸体龙', '陸体龍'],
    '心语': ['心语', '心語'],
    '历佳轩': ['历佳轩', '历佳軒', '歷佳轩', '歷佳軒'],
    '温家红': ['温家红', '温家紀', '温家纪'],
    '李丽': ['李丽', '李麗'],
    '田中美绪': ['田中美绪', '田中美緒'],
    '松坂纱知': ['松坂纱知', '松坂紗知', '松坂沙知'],
    '古岛瑞己': ['古岛瑞己', '古島瑞己'],
    '木村绯里': ['木村绯里', '木村緋里', '木村斐里'],
}

def normalize_name(name):
    """规范化员工姓名"""
    # 直接匹配
    if name in NAME_MAP:
        return NAME_MAP[name]
    
    # 模糊匹配 - 检查是否是某个标准名的变体
    for std_name, variants in SIMPLIFIED_KEYS.items():
        if name in variants:
            return std_name
    
    # 尝试移除常见后缀
    for std_name in SIMPLIFIED_KEYS.keys():
        if std_name in name or name in std_name:
            return std_name
    
    return name  # 无法匹配时返回原名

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

def time_str_to_time(s):
    if not s or s == '':
        return None
    parts = s.split(':')
    return openpyxl.cell.time(int(parts[0]), int(parts[1]))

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

def call_gemini_vision(api_key, model, image_b64, prompt):
    """调用Gemini Vision API"""
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    
    payload = {
        "contents": [{
            "parts": [
                {"inlineData": {"mimeType": "image/jpeg", "data": image_b64}},
                {"text": prompt}
            ]
        }],
        "generationConfig": {
            "maxOutputTokens": 8192,
            "temperature": 0.1
        }
    }
    
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        url, data=data,
        headers={'Content-Type': 'application/json'},
        method='POST'
    )
    
    with urllib.request.urlopen(req, timeout=120) as response:
        result = json.loads(response.read().decode('utf-8'))
        return result['candidates'][0]['content']['parts'][0]['text']

def call_minimax_vision(api_key, model, image_b64, prompt):
    """调用MiniMax Vision API"""
    url = f"https://api.minimaxi.com/v1/chat/completions"
    
    payload = {
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_b64}"}},
                    {"type": "text", "text": prompt}
                ]
            }
        ],
        "max_tokens": 4000
    }
    
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        url, data=data,
        headers={
            'Content-Type': 'application/json',
            'Authorization': f'Bearer {api_key}'
        },
        method='POST'
    )
    
    with urllib.request.urlopen(req, timeout=120) as response:
        result = json.loads(response.read().decode('utf-8'))
        return result['choices'][0]['message']['content']

def parse_attendance_data(ai_response):
    """解析AI返回的考勤数据"""
    employees_data = {}
    
    # 尝试提取JSON数组 - 找第一个'['到最后匹配']'
    json_str = None
    
    # 方法1: 在 ```json ... ``` 中查找
    json_match = re.search(r'```json\s*(\[[\s\S]*\])\s*```', ai_response)
    if json_match:
        json_str = json_match.group(1)
    else:
        # 方法2: 找第一个'['到最后一个']'
        start = ai_response.find('[')
        end = ai_response.rfind(']')
        if start != -1 and end != -1 and end > start:
            json_str = ai_response[start:end+1]
    
    if json_str:
        try:
            items = json.loads(json_str)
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
    
    # 文本解析
    print("尝试文本解析...")
    lines = ai_response.strip().split('\n')
    current_employee = None
    
    employee_names = ["佐藤", "李军", "温家红", "李丽", "陆体龙", "田中美绪", "松坂纱知", "古岛瑞己", "木村绯里", "心语", "历佳轩", "葛"]
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
        
        for emp in employee_names:
            if emp in line:
                current_employee = emp
                break
        
        if not current_employee:
            continue
        
        time_pattern = r'(\d{1,2}):(\d{2})'
        times = re.findall(time_pattern, line)
        
        if len(times) >= 2:
            date_match = re.search(r'(\d{1,2})/(\d{1,2})', line)
            if date_match:
                date = f"{date_match.group(1)}/{date_match.group(2)}"
                in1 = f"{times[0][0]}:{times[0][1]}"
                out1 = f"{times[1][0]}:{times[1][1]}"
                in2 = out2 = ''
                
                if len(times) >= 4:
                    in2 = f"{times[2][0]}:{times[2][1]}"
                    out2 = f"{times[3][0]}:{times[3][1]}"
                
                rest_match = re.search(r'休息.*?(\d+\.?\d*)', line)
                rest = float(rest_match.group(1)) if rest_match else 0
                
                if current_employee not in employees_data:
                    employees_data[current_employee] = []
                employees_data[current_employee].append((date, in1, out1, in2, out2, rest))
    
    return employees_data

def process_photos(session_id, photo_paths, api_key, model, provider='minimax'):
    """处理照片并生成Excel"""
    prompt = """请仔细识别这张员工打卡记录照片，提取所有考勤数据。

严格按照以下JSON数组格式返回（只返回JSON，不要有其他文字）：
[
  {"employee": "员工姓名", "date": "日期如3月18日", "in1": "上班时间如10:00", "out1": "下班时间如17:00", "in2": "第二段上班时间或空", "out2": "第二段下班时间或空", "rest": 休息小时数},
  ...
]

注意：
- 日期格式：如3月18日
- 时间格式：HH:MM，如10:00
- 员工姓名必须是中文：佐藤、李军、温家红、李丽、陆体龙、田中美绪、松坂纱知、古岛瑞己、木村绯里、心语、历佳轩、葛 中之一
- 如果没有第二段工作时间，in2和out2留空字符串""
- 休息时间填数字，如0.5或1
- 照片中红色字体表示修改后的正确值
- 只返回JSON数组，不要有其他文字"""
    
    all_results = {}
    failed_count = 0
    
    for i, photo_path in enumerate(photo_paths):
        print(f"正在识别第 {i+1}/{len(photo_paths)} 张照片: {os.path.basename(photo_path)}")
        
        with open(photo_path, 'rb') as f:
            image_b64 = base64.b64encode(f.read()).decode('utf-8')
        
        try:
            if provider == 'gemini':
                response = call_gemini_vision(api_key, model, image_b64, prompt)
            else:
                response = call_minimax_vision(api_key, model, image_b64, prompt)
            print(f"AI回复: {response[:200]}...")
            
            parsed = parse_attendance_data(response)
            if not parsed:
                print(f"警告: 第{i+1}张照片未能解析出数据")
                failed_count += 1
                continue
                
            for emp, entries in parsed.items():
                # 规范化员工姓名（繁体->简体）
                emp_norm = normalize_name(emp)
                if emp_norm not in all_results:
                    all_results[emp_norm] = []
                all_results[emp_norm].extend(entries)
                
        except Exception as e:
            print(f"处理出错: {e}")
            failed_count += 1
            continue
    
    # 如果所有照片都处理失败，抛出异常
    if not all_results:
        raise Exception(f"处理失败: 所有{len(photo_paths)}张照片都未能成功识别")
    
    # 生成Excel
    wb = create_excel_template()
    
    for emp_name, entries in all_results.items():
        if emp_name in wb.sheetnames:
            ws = wb[emp_name]
            for row_idx, entry in enumerate(entries[:24], start=2):
                date, in1, out1, in2, out2, rest = entry
                ws.cell(row=row_idx, column=1, value=date)
                
                if in1:
                    try:
                        h, m = map(int, in1.split(':'))
                        from datetime import time as t
                        ws.cell(row=row_idx, column=2, value=t(h, m)).number_format = 'HH:MM'
                    except: pass
                if out1:
                    try:
                        h, m = map(int, out1.split(':'))
                        from datetime import time as t
                        ws.cell(row=row_idx, column=3, value=t(h, m)).number_format = 'HH:MM'
                    except: pass
                if in2:
                    try:
                        h, m = map(int, in2.split(':'))
                        from datetime import time as t
                        ws.cell(row=row_idx, column=4, value=t(h, m)).number_format = 'HH:MM'
                    except: pass
                if out2:
                    try:
                        h, m = map(int, out2.split(':'))
                        from datetime import time as t
                        ws.cell(row=row_idx, column=5, value=t(h, m)).number_format = 'HH:MM'
                    except: pass
                if rest:
                    ws.cell(row=row_idx, column=6, value=rest)
    
    # 保存
    script_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = os.path.join(script_dir, 'output')
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, f'工资结算_{session_id}.xlsx')
    wb.save(output_path)
    
    return output_path

def update_task_status(session_id, status, progress='', excel_path=None, error=None):
    """更新任务状态"""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    uploads_dir = os.path.join(script_dir, 'uploads')
    session_folder = os.path.join(uploads_dir, session_id)
    task_file = os.path.join(session_folder, 'ai_task.json')
    
    if not os.path.exists(task_file):
        return
    
    with open(task_file, 'r') as f:
        task = json.load(f)
    
    task['status'] = status
    if progress:
        task['progress'] = progress
    if excel_path:
        task['excel_path'] = excel_path
        task['excel_name'] = os.path.basename(excel_path)
    if error:
        task['error'] = error
    if status == 'done':
        task['ai_processed'] = True
        task['completed_at'] = datetime.now().isoformat()
    
    with open(task_file, 'w') as f:
        json.dump(task, f, ensure_ascii=False)

def main():
    if len(sys.argv) < 2:
        print("用法: python3 ai_processor.py <session_id>")
        sys.exit(1)
    
    session_id = sys.argv[1]
    script_dir = os.path.dirname(os.path.abspath(__file__))
    uploads_dir = os.path.join(script_dir, 'uploads')
    session_folder = os.path.join(uploads_dir, session_id)
    
    if not os.path.exists(session_folder):
        print(f"错误: 找不到session {session_id}")
        sys.exit(1)
    
    # 获取所有照片
    photos = []
    for f in os.listdir(session_folder):
        if f.endswith(('.jpg', '.jpeg', '.png', '.bmp')) and not f.startswith('ai_'):
            photos.append(os.path.join(session_folder, f))
    
    if not photos:
        print(f"错误: 没有找到照片")
        sys.exit(1)
    
    # 加载配置
    config = load_config()
    provider = config.get('ai_provider', 'gemini')
    
    if provider == 'gemini':
        api_key = config.get('gemini', {}).get('api_key')
        model = config.get('gemini', {}).get('model', 'gemini-2.5-flash')
    elif provider == 'openai':
        api_key = config.get('openai', {}).get('api_key')
        model = config.get('openai', {}).get('model', 'gpt-4o')
    else:
        api_key = config.get('minimax', {}).get('api_key')
        model = config.get('minimax', {}).get('model', 'MiniMax-VL-01')
    
    if not api_key:
        print("错误: 未配置API Key")
        sys.exit(1)
    
    # 更新状态
    update_task_status(session_id, 'processing', f'正在识别{len(photos)}张照片...')
    
    print(f"开始处理 {len(photos)} 张照片 (provider={provider}, model={model})...")
    
    try:
        result_path = process_photos(session_id, photos, api_key, model, provider)
        update_task_status(session_id, 'done', '处理完成!', result_path)
        print(f"完成: {result_path}")
        print(result_path)  # 输出路径供父进程捕获
    except Exception as e:
        print(f"处理失败: {e}")
        update_task_status(session_id, 'error', error=str(e))
        sys.exit(1)

if __name__ == '__main__':
    main()
