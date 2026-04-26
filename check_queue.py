#!/usr/bin/env python3
"""
检查待处理的打卡照片任务
"""
import os
import sys
import json
import glob
from datetime import datetime

UPLOADS_DIR = '/root/.openclaw/workspace/payroll-web/uploads'
OUTPUT_DIR = '/root/.openclaw/workspace/payroll-web/output'
QUEUE_FILE = '/root/.openclaw/workspace/payroll-web/pending_tasks.txt'

def get_pending_tasks():
    """获取所有待处理的AI助理任务"""
    pending = []
    
    for session_folder in glob.glob(os.path.join(UPLOADS_DIR, '*')):
        if not os.path.isdir(session_folder):
            continue
        
        session_id = os.path.basename(session_folder)
        task_file = os.path.join(session_folder, 'ai_task.json')
        
        if not os.path.exists(task_file):
            continue
        
        try:
            with open(task_file, 'r') as f:
                task = json.load(f)
            
            if task.get('process_mode') == 'auto' and not task.get('ai_processed'):
                if task.get('status') in ['pending', 'processing']:
                    photos = []
                    for f in os.listdir(session_folder):
                        if f.endswith(('.jpg', '.jpeg', '.png', '.bmp')) and not f.startswith('ai_'):
                            photos.append(os.path.join(session_folder, f))
                    
                    pending.append({
                        'session_id': session_id,
                        'session_folder': session_folder,
                        'photos': photos,
                        'task': task
                    })
        except:
            continue
    
    return pending

def main():
    print(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] 检查待处理任务...")
    
    pending = get_pending_tasks()
    
    if not pending:
        print("没有待处理的任务")
        return
    
    print(f"发现 {len(pending)} 个待处理任务")
    
    # 保存到队列文件
    with open(QUEUE_FILE, 'w') as f:
        for p in pending:
            photos = p['photos']
            photo_str = ','.join(photos)
            f.write(f"{p['session_id']}|{photo_str}\n")
    
    print(f"任务已添加到队列: {QUEUE_FILE}")

if __name__ == '__main__':
    main()
