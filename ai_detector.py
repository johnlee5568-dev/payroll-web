#!/usr/bin/env python3
"""
AI任务检测器 - 检查待处理任务并触发AI处理
由cron定期调用或持续运行
"""
import os
import sys
import json
import glob
import time
from datetime import datetime

QUEUE_DIR = '/root/.openclaw/workspace/payroll-web/uploads'
RESULT_DIR = '/root/.openclaw/workspace/payroll-web/output'

def check_pending_tasks():
    """检查所有待处理的AI助理任务"""
    pending = []
    
    for session_folder in glob.glob(os.path.join(QUEUE_DIR, '*')):
        if not os.path.isdir(session_folder):
            continue
        
        session_id = os.path.basename(session_folder)
        task_file = os.path.join(session_folder, 'ai_task.json')
        
        if not os.path.exists(task_file):
            continue
        
        with open(task_file, 'r') as f:
            task = json.load(f)
        
        # 只处理AI助理模式且未完成的任务
        if task.get('process_mode') == 'auto' and not task.get('ai_processed'):
            if task.get('status') in ['pending', 'processing']:
                pending.append({
                    'session_id': session_id,
                    'session_folder': session_folder,
                    'task': task
                })
    
    return pending

def update_task_status(session_id, session_folder, status, progress='', excel_path=None, error=None):
    """更新任务状态"""
    task_file = os.path.join(session_folder, 'ai_task.json')
    
    with open(task_file, 'r') as f:
        task = json.load(f)
    
    task['status'] = status
    if progress:
        task['progress'] = progress
    if excel_path:
        task['excel_path'] = excel_path
    if error:
        task['error'] = error
    
    with open(task_file, 'w') as f:
        json.dump(task, f, ensure_ascii=False)

def get_photos(session_folder):
    """获取该session的所有照片"""
    photos = []
    for f in os.listdir(session_folder):
        if f.endswith(('.jpg', '.jpeg', '.png', '.bmp')) and not f.startswith('ai_'):
            photos.append(os.path.join(session_folder, f))
    return photos

def main():
    print(f"[{datetime.now().strftime('%H:%M:%S')}] 检查待处理任务...")
    
    pending = check_pending_tasks()
    
    if not pending:
        print("没有待处理的任务")
        return
    
    print(f"发现 {len(pending)} 个待处理任务:")
    for p in pending:
        photos = get_photos(p['session_folder'])
        print(f"  - {p['session_id']}: {len(photos)}张照片")
        
        # 更新状态为processing
        update_task_status(p['session_id'], p['session_folder'], 'processing', '正在识别照片...')
        
        # 输出任务信息供父进程捕获
        # 格式: SESSION:session_id:photo1,photo2,...
        photos_str = ','.join(photos)
        print(f"READY:{p['session_id']}:{photos_str}")

if __name__ == '__main__':
    main()
