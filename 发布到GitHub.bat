@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo [1/3] 从 template.xlsx 重新生成看板（含 docs/index.html 手机版）...
where python >nul 2>&1
if errorlevel 1 (
  echo [X] 没有检测到 Python，无法生成手机版页面。
  echo     请安装 Python 并勾选 Add Python to PATH 后重试。
  pause
  exit /b 1
)
python dashboard.py
if errorlevel 1 (
  echo [X] 看板生成失败，请先运行「更新数据看板.bat」并查看报错。
  pause
  exit /b 1
)

echo.
echo [2/3] 提交改动...
git add -A
git diff --cached --quiet
if errorlevel 1 (
  git commit -m "更新两融看板数据 %date% %time%"
) else (
  echo 没有新的改动需要提交。
)

echo.
echo [3/3] 推送到 GitHub...
git push
if errorlevel 1 (
  echo.
  echo [X] 推送失败：请检查网络或 GitHub 登录状态（可先执行 git pull 再重试）。
  pause
  exit /b 1
)

echo.
echo 完成。GitHub Pages 有约 1~2 分钟 CDN 缓存，
echo 手机端稍等后下拉刷新；若仍是旧数据，请彻底关闭页面再重新打开。
pause
