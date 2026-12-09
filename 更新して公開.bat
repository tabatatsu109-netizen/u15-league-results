@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo データフォルダの運営書類からページを作り直して公開します...
python build.py || goto err
git add docs/index.html
git commit -m "結果を更新" >nul 2>&1
git push || goto err
echo.
echo 公開しました（1～2分で反映）: https://tabatatsu109-netizen.github.io/u15-league-results/
pause
exit /b
:err
echo うまくいきませんでした。画面のメッセージを確認してください。
pause
