#!/usr/bin/env python3
"""
工资结算 Web 应用 - 完整版
双模式支持:
- AI助理模式: 后台自动处理,网页显示进度
- API模式: 直接调用AI API处理
"""
import os
import uuid
import json
import time
import threading
import subprocess
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from flask import Flask, render_template, request, send_file, redirect, url_for, jsonify
import openpyxl
from datetime import datetime

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'output'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

HOURLY_RATE = 1225
file_handler = None
observer = None

def setup_sheet(ws):
    """设置Sheet格式"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    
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

def create_excel_with_data(attendance_data):
    """创建Excel并填充数据"""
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
        
        # 填充该员工的数据
        if name in attendance_data:
            entries = attendance_data[name]
            for row_idx, entry in enumerate(entries[:24], start=2):
                date, in1, out1, in2, out2, rest = entry
                ws.cell(row=row_idx, column=1, value=date)
                
                if in1:
                    try:
                        t1 = datetime.strptime(in1, "%H:%M").time()
                        ws.cell(row=row_idx, column=2, value=t1).number_format = 'HH:MM'
                    except: pass
                if out1:
                    try:
                        t2 = datetime.strptime(out1, "%H:%M").time()
                        ws.cell(row=row_idx, column=3, value=t2).number_format = 'HH:MM'
                    except: pass
                if in2:
                    try:
                        t3 = datetime.strptime(in2, "%H:%M").time()
                        ws.cell(row=row_idx, column=4, value=t3).number_format = 'HH:MM'
                    except: pass
                if out2:
                    try:
                        t4 = datetime.strptime(out2, "%H:%M").time()
                        ws.cell(row=row_idx, column=5, value=t4).number_format = 'HH:MM'
                    except: pass
                if rest:
                    ws.cell(row=row_idx, column=6, value=rest)
    
    return wb

class PhotoHandler(FileSystemEventHandler):
    """监听新照片文件 - AI助理自动处理"""
    def __init__(self):
        self.processing = set()
        self.observer = None
        
    def set_observer(self, obs):
        self.observer = obs
        
    def on_created(self, event):
        if event.is_directory or event.is_synthetic:
            return
        
        filepath = event.src_path
        if not filepath.endswith(('.jpg', '.jpeg', '.png', '.bmp')):
            return
        
        if 'uploads' not in filepath:
            return
        
        parts = filepath.split('/')
        for i, p in enumerate(parts):
            if p == 'uploads' and i + 1 < len(parts):
                session_id = parts[i + 1]
                if session_id not in self.processing:
                    self.processing.add(session_id)
                    threading.Thread(target=self.process_session, args=(session_id,)).start()
                return
                
    def process_session(self, session_id):
        """处理新上传的session"""
        try:
            time.sleep(2)
            
            session_folder = os.path.join(app.config['UPLOAD_FOLDER'], session_id)
            task_file = os.path.join(session_folder, 'ai_task.json')
            
            if not os.path.exists(task_file):
                return
            
            with open(task_file, 'r') as f:
                task = json.load(f)
            
            if task.get('process_mode') != 'auto' or task.get('ai_processed'):
                return
            
            photos = task.get('photos', [])
            if not photos:
                return
            
            print(f"\n🤖 [AI助理模式] 检测到新照片: {len(photos)}张")
            print(f"📁 位置: {session_folder}")
            
            # 更新状态为处理中
            task['status'] = 'processing'
            task['progress'] = '正在识别照片...'
            with open(task_file, 'w') as f:
                json.dump(task, f)
            
            # AI助理模式 - 使用sessions_spawn触发子agent处理
            session_id_for_spawn = session_id
            photos_for_spawn = photos
            
            # 记录当前时间用于判断超时
            import time
            task['status'] = 'ai_processing'
            task['progress'] = 'AI助理正在处理...'
            with open(task_file, 'w') as f:
                json.dump(task, f)
            
            # 使用sessions_yield来让父进程等待子agent完成
            # 实际上这里应该触发一个异步任务，让子agent处理完成后更新task文件
            # 为了简单起见，我们让app.py的PhotoHandler返回，然后通过轮询状态来检测完成
            print(f"🤖 [AI助理模式] 已触发处理: session_id={session_id}")
            print(f"📁 等待子agent处理中... photos={photos}")
            
            # 直接在这里处理（同步模式）
            # 因为subagent可能会话超时，我们直接在这里用image工具处理
            try:
                import subprocess
                script_path = os.path.join(os.path.dirname(__file__), 'ai_processor.py')
                result = subprocess.run(
                    ['python3', script_path, session_id],
                    capture_output=True,
                    text=True,
                    timeout=300
                )
                
                if result.returncode == 0 and result.stdout.strip():
                    excel_path = result.stdout.strip()
                    if os.path.exists(excel_path):
                        task['status'] = 'done'
                        task['ai_processed'] = True
                        task['excel_path'] = excel_path
                        task['excel_name'] = os.path.basename(excel_path)
                        task['progress'] = '处理完成!'
                        print(f"✅ AI处理完成: {excel_path}")
                    else:
                        task['status'] = 'done'
                        task['ai_processed'] = True
                        task['progress'] = '处理完成!'
                        print(f"✅ AI处理完成 (路径未知)")
                else:
                    task['status'] = 'error'
                    task['error'] = result.stderr[:500] if result.stderr else '处理失败'
                    print(f"❌ AI处理失败: {result.stderr[:200]}")
                    
            except subprocess.TimeoutExpired:
                task['status'] = 'error'
                task['error'] = '处理超时'
                print(f"❌ AI处理超时")
            except Exception as e:
                task['status'] = 'error'
                task['error'] = str(e)[:500]
                print(f"❌ AI处理异常: {e}")
            
            with open(task_file, 'w') as f:
                json.dump(task, f)
                
        except Exception as e:
            print(f"处理出错: {e}")
        finally:
            self.processing.discard(session_id)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/status/<session_id>')
def status(session_id):
    """检查任务状态"""
    session_folder = os.path.join(app.config['UPLOAD_FOLDER'], session_id)
    task_file = os.path.join(session_folder, 'ai_task.json')
    
    if os.path.exists(task_file):
        with open(task_file, 'r') as f:
            data = json.load(f)
        return jsonify({
            'status': data.get('status', 'unknown'),
            'progress': data.get('progress', ''),
            'excel_path': data.get('excel_path'),
            'error': data.get('error', '')
        })
    
    return jsonify({'status': 'unknown'})

@app.route('/download/<session_id>')
def download(session_id):
    """下载结果"""
    session_folder = os.path.join(app.config['UPLOAD_FOLDER'], session_id)
    task_file = os.path.join(session_folder, 'ai_task.json')
    
    if os.path.exists(task_file):
        with open(task_file, 'r') as f:
            task = json.load(f)
        
        excel_path = task.get('excel_path')
        if excel_path and os.path.exists(excel_path):
            safe_name = f'payroll_{session_id}.xlsx'
            return send_file(excel_path, as_attachment=True, download_name=safe_name)
    
    # 返回空白模板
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
    
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], f'template_{session_id}.xlsx')
    wb.save(output_path)
    return send_file(output_path, as_attachment=True, download_name='工资结算_模板.xlsx')

@app.route('/download/file/<path:filename>')
def download_file(filename):
    """直接下载指定文件"""
    safe_filename = os.path.basename(filename)
    file_path = os.path.join(app.config['OUTPUT_FOLDER'], safe_filename)
    
    if os.path.exists(file_path) and os.path.isfile(file_path):
        return send_file(file_path, as_attachment=True, download_name=safe_filename)
    
    return "文件不存在", 404

@app.route('/upload', methods=['POST'])
def upload():
    if 'photos' not in request.files:
        return jsonify({'status': 'error', 'message': '没有文件'})
    
    files = request.files.getlist('photos')
    if not files or all(f.filename == '' for f in files):
        return jsonify({'status': 'error', 'message': '没有选择文件'})
    
    process_mode = request.form.get('process_mode', 'auto')
    
    # 创建session
    session_id = str(uuid.uuid4())[:8]
    session_folder = os.path.join(app.config['UPLOAD_FOLDER'], session_id)
    os.makedirs(session_folder, exist_ok=True)
    
    # 保存照片
    saved_files = []
    for f in files:
        if f.filename:
            filepath = os.path.join(session_folder, f.filename)
            f.save(filepath)
            saved_files.append(filepath)
    
    print(f"\n📸 收到 {len(saved_files)} 张新照片")
    print(f"Session: {session_id}")
    print(f"处理模式: {'AI助理' if process_mode == 'auto' else 'API直接'}")
    
    if process_mode == 'api':
        # API模式 - 直接处理
        return handle_api_mode(session_id, session_folder, saved_files)
    else:
        # AI助理模式 - 后台异步处理
        return handle_auto_mode(session_id, session_folder, saved_files)

def handle_api_mode(session_id, session_folder, photos):
    """API模式处理"""
    import urllib.request
    
    config_path = os.path.join(os.path.dirname(__file__), 'config.json')
    with open(config_path, 'r') as f:
        config = json.load(f)
    
    provider = config.get('ai_provider', 'openai')
    
    if provider == 'openai':
        api_key = config.get('openai', {}).get('api_key')
        model = config.get('openai', {}).get('model', 'gpt-4o')
        base_url = config.get('openai', {}).get('base_url', 'https://api.openai.com/v1')
    else:
        api_key = config.get('minimax', {}).get('api_key')
        model = config.get('minimax', {}).get('model', 'MiniMax-V2-Turbo')
        base_url = config.get('minimax', {}).get('base_url', 'https://api.minimaxi.com/v1')
    
    if not api_key:
        return jsonify({
            'status': 'error',
            'message': f'请先配置{provider}的API Key'
        })
    
    # 构建prompt
    prompt = """请仔细识别这张员工打卡记录照片，提取所有考勤数据。

返回格式（严格按照这个JSON数组格式，不要有其他内容）：
[
  {"employee": "员工姓名", "date": "日期如3月18日", "in1": "上班时间如10:00", "out1": "下班时间如17:00", "in2": "第二段上班时间或空", "out2": "第二段下班时间或空", "rest": 休息小时数},
  ...
]

注意：
- 日期格式：如3月18日
- 时间格式：HH:MM，如10:00
- 员工姓名必须是中文：佐藤、李军、温家红、李丽、陆体龙、田中美绪、松坂纱知、古岛瑞己、木村绯里、心语、历佳轩、葛 中之一
- 如果没有第二段工作时间，in2和out2留空
- 休息时间填数字，如0.5或1
- 红色字体表示修改后的正确值
- 只返回JSON数组，不要有其他文字"""
    
    all_results = {}
    
    for i, photo_path in enumerate(photos):
        print(f"[API模式] 识别第 {i+1}/{len(photos)} 张...")
        
        with open(photo_path, 'rb') as f:
            import base64
            image_b64 = base64.b64encode(f.read()).decode('utf-8')
        
        url = f"{base_url}/chat/completions"
        
        payload = {
            "model": model,
            "messages": [{
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_b64[:100000]}"}},
                    {"type": "text", "text": prompt}
                ]
            }],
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
        
        try:
            with urllib.request.urlopen(req, timeout=120) as response:
                result = json.loads(response.read().decode('utf-8'))
                content = result['choices'][0]['message']['content']
                
                # 解析JSON结果
                import re
                json_match = re.search(r'\[.*\]', content, re.DOTALL)
                if json_match:
                    data = json.loads(json_match.group())
                    for item in data:
                        emp = item.get('employee', '')
                        if emp not in all_results:
                            all_results[emp] = []
                        all_results[emp].append((
                            item.get('date', ''),
                            item.get('in1', ''),
                            item.get('out1', ''),
                            item.get('in2', ''),
                            item.get('out2', ''),
                            item.get('rest', 0)
                        ))
                print(f"[API模式] {os.path.basename(photo_path)}: 识别到内容")
        except Exception as e:
            print(f"[API模式] {os.path.basename(photo_path)}: 出错 - {e}")
            continue
    
    # 生成Excel
    wb = create_excel_with_data(all_results)
    output_filename = f'工资结算_{datetime.now().strftime("%m%d_%H%M%S")}_{session_id}.xlsx'
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
    wb.save(output_path)
    
    # 保存任务信息
    task_info = {
        'session_id': session_id,
        'photos': photos,
        'process_mode': 'api',
        'status': 'done',
        'excel_path': output_path,
        'ai_processed': True
    }
    
    task_file = os.path.join(session_folder, 'ai_task.json')
    with open(task_file, 'w') as f:
        json.dump(task_info, f)
    
    return jsonify({
        'status': 'ok',
        'session_id': session_id,
        'message': '处理完成'
    })

def handle_auto_mode(session_id, session_folder, photos):
    """AI助理模式 - 直接触发处理"""
    task_info = {
        'session_id': session_id,
        'photos': [f'uploads/{session_id}/{os.path.basename(p)}' for p in photos],
        'process_mode': 'auto',
        'status': 'processing',
        'progress': '正在识别照片...',
        'ai_processed': False,
        'created_at': datetime.now().isoformat()
    }
    
    task_file = os.path.join(session_folder, 'ai_task.json')
    with open(task_file, 'w') as f:
        json.dump(task_info, f)
    
    # 直接在这里处理，不需要watchdog
    threading.Thread(target=process_auto_session, args=(session_id, session_folder, photos)).start()
    
    return jsonify({
        'status': 'ok',
        'session_id': session_id,
        'message': '照片已上传，AI助理正在处理...'
    })

def process_auto_session(session_id, session_folder, photos):
    """处理自动模式的session"""
    try:
        print(f"\n🤖 [AI助理模式] 开始处理: {session_id}")
        
        import subprocess
        script_path = os.path.join(os.path.dirname(__file__), 'ai_processor.py')
        result = subprocess.run(
            ['python3', script_path, session_id],
            capture_output=True,
            text=True,
            timeout=300
        )
        
        task_file = os.path.join(session_folder, 'ai_task.json')
        with open(task_file, 'r') as f:
            task = json.load(f)
        
        if result.returncode == 0 and result.stdout.strip():
            excel_path = result.stdout.strip()
            if os.path.exists(excel_path):
                task['status'] = 'done'
                task['excel_path'] = excel_path
                task['excel_name'] = os.path.basename(excel_path)
                task['progress'] = '处理完成!'
                print(f"✅ AI处理完成: {excel_path}")
            else:
                task['status'] = 'error'
                task['error'] = 'Excel文件未生成'
                print(f"❌ Excel文件未生成")
        else:
            task['status'] = 'error'
            task['error'] = result.stderr[:500] if result.stderr else '处理失败'
            print(f"❌ AI处理失败: {result.stderr[:200]}")
        
        task['ai_processed'] = True
        with open(task_file, 'w') as f:
            json.dump(task, f)
            
    except subprocess.TimeoutExpired:
        print(f"❌ 处理超时")
        task_file = os.path.join(session_folder, 'ai_task.json')
        with open(task_file, 'r') as f:
            task = json.load(f)
        task['status'] = 'error'
        task['error'] = '处理超时'
        with open(task_file, 'w') as f:
            json.dump(task, f)
    except Exception as e:
        print(f"❌ 处理异常: {e}")
        task_file = os.path.join(session_folder, 'ai_task.json')
        try:
            with open(task_file, 'r') as f:
                task = json.load(f)
            task['status'] = 'error'
            task['error'] = str(e)[:500]
            with open(task_file, 'w') as f:
                json.dump(task, f)
        except: pass

def start_file_watcher():
    """启动文件监听"""
    global file_handler, observer
    observer = Observer()
    file_handler = PhotoHandler()
    file_handler.set_observer(observer)
    
    uploads_path = os.path.abspath(app.config['UPLOAD_FOLDER'])
    observer.schedule(file_handler, uploads_path, recursive=True)
    observer.start()
    
    print(f"👁️ 文件监听已启动: {uploads_path}")
    return observer

if __name__ == '__main__':
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)
    
    # 启动文件监听
    observer = start_file_watcher()
    
    print("=" * 60)
    print("工资结算 Web 应用 - 完整版")
    print("=" * 60)
    print("访问地址: http://localhost:5000")
    print("")
    print("处理模式:")
    print("  🤖 AI助理 - 后台自动处理，网页显示进度，完成后下载")
    print("  🔑 API模式 - 直接调用AI API，需要配置API Key")
    print("")
    print("按 Ctrl+C 停止服务")
    print("=" * 60)
    
    try:
        app.run(host='0.0.0.0', port=5000, debug=False, threaded=True)
    except KeyboardInterrupt:
        observer.stop()
    observer.join()
