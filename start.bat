@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo [1/3] 检查并安装依赖 (flask, openpyxl, pypdf, rapidocr_onnxruntime)...
python -c "import flask, openpyxl, pypdf, rapidocr_onnxruntime" 2>nul
if %errorlevel% neq 0 (
    pip install flask openpyxl pypdf rapidocr_onnxruntime
    if %errorlevel% neq 0 (
        echo 依赖安装失败，请检查 Python 和 pip 环境。
        pause
        exit /b 1
    )
)

echo [2/3] 正在打开浏览器 http://127.0.0.1:5000 ...
start "" http://127.0.0.1:5000

echo [3/3] 启动本地发票识别与组合匹配服务...
python app.py
pause
