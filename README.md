# 工资计算系统 (Payroll Web)

基于AI的考勤打卡照片识别与工资计算系统。

## 功能特性

- 📸 **照片上传** - 网页上传打卡照片
- 🤖 **AI识别** - 自动识别员工打卡记录（支持MiniMax/Gemini Vision API）
- 📊 **工资计算** - 生成Excel工资表（每员工一个Sheet）
- ⏰ **自动处理** - Cron定时检查并处理待办任务
- 🔄 **失败重试** - 支持重新处理失败的任务

## 系统架构

```
┌─────────────┐    ┌─────────────┐    ┌─────────────┐
│   用户上传   │ -> │  Flask Web  │ -> │ AI处理器   │
│   照片文件   │    │   app.py    │    │ ai_processor│
└─────────────┘    └─────────────┘    └─────────────┘
                        │                    │
                        v                    v
                  ┌─────────────┐    ┌─────────────┐
                  │   状态文件   │    │   Excel    │
                  │ ai_task.json│    │   输出     │
                  └─────────────┘    └─────────────┘
```

## 文件说明

| 文件 | 功能 |
|------|------|
| `app.py` | Flask Web应用主程序 |
| `ai_processor.py` | AI图像识别与Excel生成核心 |
| `check_queue.py` | Cron调度的队列检查脚本 |
| `detect_tasks.py` | 任务检测模块 |
| `update_status.py` | 任务状态更新 |
| `reprocess.py` | 重新处理失败任务 |
| `process_pending.sh` | 批处理Shell脚本 |
| `templates/` | 网页模板 |

## 安装部署

### 1. 环境要求

- Python 3.8+
- Flask
- openpyxl
- watchdog
- requests

### 2. 安装依赖

```bash
pip install flask openpyxl watchdog requests
```

### 3. 配置

编辑 `config.json`:

```json
{
    "ai_provider": "minimax",
    "gemini": {
        "api_key": "YOUR_GEMINI_API_KEY",
        "model": "gemini-2.5-flash"
    },
    "minimax": {
        "api_key": "YOUR_MINIMAX_API_KEY",
        "model": "MiniMax-VL-01"
    }
}
```

### 4. 启动

```bash
cd /root/.openclaw/workspace/payroll-web
python3 app.py
```

访问 `http://localhost:5000`

### 5. Cron配置（可选）

```bash
* * * * * cd /root/.openclaw/workspace/payroll-web && python3 check_queue.py >> /tmp/payroll_cron.log 2>&1
```

## 使用流程

1. 打开网页选择「AI助理模式」
2. 上传打卡照片（支持多张）
3. 等待AI处理（页面自动刷新状态）
4. 处理完成后点击下载按钮

## 员工列表

系统支持以下员工：

佐藤、李军、温家红、李丽、陆体龙、田中美绪、松坂纱知、古岛瑞己、木村绯里、心语、历佳轩、葛

## 时薪设置

默认时薪：**1225 日元**

## 注意事项

- 照片中的姓名识别可能存在繁简体差异，系统会自动转换
- API调用可能失败，建议配置重试机制
- 定期清理 `uploads/` 和 `output/` 目录