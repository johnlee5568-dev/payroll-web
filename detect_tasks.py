#!/usr/bin/env python3
"""
OpenClaw AI处理脚本
检测待处理的打卡照片，用OpenClaw内置工具识别，生成Excel
"""
import os
import sys
import json
import glob
import subprocess
from datetime import datetime

UPLOADS_DIR = '/root/.openclaw/workspace/payroll-web/uploads'
OUTPUT_DIR = '/root/.openclaw/workspace/payroll-web/output'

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

def get_photos(session_folder):
    """获取该session的所有照片"""
    photos = []
    for f in os.listdir(session_folder):
        if f.endswith(('.jpg', '.jpeg', '.png', '.bmp')) and not f.startswith('ai_'):
            photos.append(os.path.join(session_folder, f))
    return photos

def update_task(session_id, session_folder, status, progress='', excel_path=None, error=None):
    """更新任务状态"""
    task_file = os.path.join(session_folder, 'ai_task.json')
    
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
    print(f"[{datetime.now().strftime('%H:%M:%S')}] 检查待处理任务...")
    
    pending = get_pending_tasks()
    
    if not pending:
        print("没有待处理的任务")
        return
    
    print(f"发现 {len(pending)} 个待处理任务")
    
    for p in pending:
        session_id = p['session_id']
        session_folder = p['session_folder']
        photos = get_photos(session_folder)
        
        print(f"\n处理任务: {session_id}")
        print(f"照片数: {len(photos)}")
        
        # 更新状态
        update_task(session_id, session_folder, 'processing', '正在识别照片...')
        
        # 准备照片路径信息
        photo_list = '\n'.join([f'  {i+1}. {os.path.basename(f)}' for i, f in enumerate(photos)])
        
        # 输出任务信息供处理
        print(f"照片列表:\n{photo_list}")
        print(f"\n请用OpenClaw内置的image工具识别这些照片并生成Excel")
        print(f"生成的Excel保存到: {OUTPUT_DIR}/")
        print(f"然后更新任务状态...")
        
        # 更新状态为等待AI处理
        update_task(session_id, session_folder, 'ai_processing', 'AI正在识别照片，请稍候...')
        
        print(f"READY:{session_id}:{','.join(photos)}")

if __name__ == '__main__':
    main()
