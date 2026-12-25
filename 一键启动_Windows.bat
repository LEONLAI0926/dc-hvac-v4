@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo ========================================================================
echo   数据中心暖通负荷与六大冷源 8760h 全耦合计算平台 (V4 开源版)
echo   免配置一键启动脚本（首次运行自动安装依赖，约 10~30 秒）
echo ========================================================================
echo.

where python >nul 2>nul
if errorlevel 1 (
  echo [提示] 未检测到 Python 3，请先前往官网安装 Python 3.10+（安装时勾选 Add Python to PATH）：
  echo        https://www.python.org/downloads/
  pause
  exit /b 1
)

echo [1/2] 正在检查并安装运行依赖（FastAPI / Uvicorn / OpenPyXL）...
python -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --quiet
if errorlevel 1 (
  python -m pip install -r requirements.txt --quiet
)

echo [2/2] 正在启动本地计算引擎并自动打开浏览器 (http://127.0.0.1:8760)...
echo       使用期间请勿关闭本黑色窗口；如需停止，直接关闭本窗口即可。
echo.

start "" cmd /c "timeout /t 2 /nobreak >nul && start http://127.0.0.1:8760"
set "HOST=127.0.0.1"
set "PORT=8760"
python backend\app.py

pause
