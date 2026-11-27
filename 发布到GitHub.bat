@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 正在提交并推送到 GitHub...
git add -A
git diff --cached --quiet
if errorlevel 1 (
  git commit -m "更新两融看板数据 %date% %time%"
) else (
  echo 没有新的改动需要提交。
)
git push
echo.
echo 完成。稍等片刻后刷新手机上的看板即可。
pause
