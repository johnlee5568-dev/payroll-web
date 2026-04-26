#!/usr/bin/env python3
"""
AI识别调度器 - 由cron调用
检查待处理任务，触发AI处理
"""
import os
import json
import sys

QUEUE_FOLDER = '/root/.openclaw/workspace/payroll-web/queue'
RESULT_FOLDER = '/root/.openclaw/workspace/payroll-web/results'
UPLOAD_FOLDER = '/root/.openclaw/workspace/payroll-web/uploads'

def check_and_process():
    """检查并处理新任务"""
    if not os.path.exists(QUEUE_FOLDER):
        return
    
    import glob
    tasks = []
    for f in glob.glob(os.path.join(QUEUE_FOLDER, '*.json')):
        with open(f, 'r') as fp:
            data = json.load(fp)
            if data.get('status') == 'pending':
                tasks.append(data)
    
    if not tasks:
        return
    
    for task in tasks:
        task_id = task['task_id']
        session_folder = os.path.join(UPLOAD_FOLDER, task_id)
        result_file = os.path.join(RESULT_FOLDER, f'{task_id}.json')
        
        # 更新状态为ai_processing
        with open(result_file, 'w') as f:
            json.dump({
                'task_id': task_id,
                'status': 'ai_processing',
                'message': 'AI正在识别照片...',
                'files': task.get('files', [])
            }, f)
        
        print(f"AI_TASK:{task_id}:{session_folder}")
    
    if tasks:
        print(f"FOUND:{len(tasks)} tasks")

if __name__ == '__main__':
    check_and_process()
