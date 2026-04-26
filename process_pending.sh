#!/bin/bash
# 检测并处理待处理的照片任务

cd /root/.openclaw/workspace/payroll-web

# 检查是否有待处理任务
python3 check_queue.py

# 如果有任务需要处理，通过subagent处理
if [ -f pending_tasks.txt ]; then
    while IFS='|' read -r session_id photos; do
        echo "[$(date)] 处理任务: $session_id"
        
        # 更新状态为ai_processing
        python3 update_status.py "$session_id" "ai_processing" "AI正在处理..."
        
        # 触发subagent处理
        /root/.openclaw/openclaw tasks spawn --name "payroll-$session_id" << TASK
请处理工资结算任务。

任务ID: $session_id
照片: $photos

处理步骤：
1. 使用image工具识别每张照片中的打卡记录
2. 提取员工姓名、日期、上下班时间、休息时间
3. 生成Excel文件，格式：
   - 每个员工一个Sheet
   - 列：日期、上班1、下班1、上班2、下班2、休息时间(小时)、当日实际工时、当日工资
   - 时薪：1225日元
   - 工时公式：=(IF(ISBLANK(C2),0,MOD(C2-B2,1)) + IF(ISBLANK(E2),0,MOD(E2-D2,1)))*24 - F2
   - 工资公式：=G2*1225

4. 保存Excel到: /root/.openclaw/workspace/payroll-web/output/工资结算_\${session_id}.xlsx

5. 更新任务状态:
   - 编辑 /root/.openclaw/workspace/payroll-web/uploads/\${session_id}/ai_task.json
   - 设置 status="done", ai_processed=true, excel_path 为Excel完整路径
   - 设置 completed_at 为当前时间

完成后输出"任务完成: Excel路径"
TASK
        echo "[$(date)] $session_id 处理完成"
    done < pending_tasks.txt
    
    # 清空队列
    rm pending_tasks.txt
fi
