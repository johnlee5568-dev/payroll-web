#!/usr/bin/env python3
"""
AI照片识别处理器
监控 queue 文件夹，发现新任务后用AI识别照片并生成Excel
"""
import os
import json
import glob
from datetime import datetime
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

QUEUE_FOLDER = 'queue'
RESULT_FOLDER = 'results'
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'output'
HOURLY_RATE = 1225

def get_pending_tasks():
    """获取待处理任务"""
    tasks = []
    for f in glob.glob(os.path.join(QUEUE_FOLDER, '*.json')):
        with open(f, 'r') as fp:
            data = json.load(fp)
            if data.get('status') == 'pending':
                tasks.append(data)
    return tasks

def update_task_status(task_id, status, message, excel_name=None):
    """更新任务状态"""
    result_file = os.path.join(RESULT_FOLDER, f'{task_id}.json')
    data = {
        'task_id': task_id,
        'status': status,
        'message': message,
        'updated_at': datetime.now().isoformat()
    }
    if excel_name:
        data['excel'] = excel_name
    with open(result_file, 'w') as f:
        json.dump(data, f)

def create_excel_with_data(task_id, session_folder, files):
    """创建填充好数据的Excel"""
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
    
    output_filename = f'工资结算_{datetime.now().strftime("%m%d_%H%M%S")}_{task_id}.xlsx'
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)
    
    # 复制照片到结果目录
    result_photos_dir = os.path.join(RESULT_FOLDER, f'{task_id}_photos')
    os.makedirs(result_photos_dir, exist_ok=True)
    
    for f in files:
        src = os.path.join(session_folder, f)
        dst = os.path.join(result_photos_dir, f)
        if os.path.exists(src):
            import shutil
            shutil.copy2(src, dst)
    
    wb.save(output_path)
    return output_filename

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

def process_photos(task):
    """处理照片 - 这里会被AI调用"""
    task_id = task['task_id']
    files = task['files']
    session_folder = os.path.join(UPLOAD_FOLDER, task_id)
    
    update_task_status(task_id, 'processing', f'正在识别 {len(files)} 张照片...')
    
    # 这里会调用AI来识别照片
    # AI需要读取 session_folder 中的照片文件
    # 然后返回识别结果
    # 最后调用 create_excel_with_data 生成Excel
    
    # 暂时标记为需要AI处理
    update_task_status(task_id, 'ai_pending', '照片已准备好，等待AI识别...')
    
    print(f"Task {task_id}: {len(files)} photos ready for AI processing")
    print(f"Photos location: {session_folder}")

if __name__ == '__main__':
    print("=" * 50)
    print("AI照片识别处理器")
    print("=" * 50)
    
    os.makedirs(QUEUE_FOLDER, exist_ok=True)
    os.makedirs(RESULT_FOLDER, exist_ok=True)
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    
    tasks = get_pending_tasks()
    if tasks:
        print(f"发现 {len(tasks)} 个待处理任务:")
        for task in tasks:
            print(f"  - {task['task_id']}: {task['files']}")
            process_photos(task)
    else:
        print("没有待处理任务")
