#!/usr/bin/env python3
"""
更新任务状态
"""
import os
import sys
import json
from datetime import datetime

UPLOADS_DIR = '/root/.openclaw/workspace/payroll-web/uploads'

def update_task(session_id, status, progress='', excel_path=None, error=None):
    """更新任务状态"""
    session_folder = os.path.join(UPLOADS_DIR, session_id)
    task_file = os.path.join(session_folder, 'ai_task.json')
    
    if not os.path.exists(task_file):
        print(f"错误: 找不到任务文件 {task_file}")
        return False
    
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
    
    print(f"已更新任务 {session_id}: status={status}, progress={progress}")
    return True

def main():
    if len(sys.argv) < 3:
        print("用法: python3 update_status.py <session_id> <status> [progress] [excel_path]")
        sys.exit(1)
    
    session_id = sys.argv[1]
    status = sys.argv[2]
    progress = sys.argv[3] if len(sys.argv) > 3 else ''
    excel_path = sys.argv[4] if len(sys.argv) > 4 else None
    
    update_task(session_id, status, progress, excel_path)

if __name__ == '__main__':
    main()
