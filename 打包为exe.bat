@echo off
chcp 65001 >nul
echo ================================
echo 打包阿里月度报告邮件自动化同步
echo ================================
echo.

cd /d "%~dp0"

pyinstaller --onefile ^
    --name "阿里月度报告邮件自动化同步_Web版" ^
    --add-data "templates;templates" ^
    --add-data "static;static" ^
    --hidden-import "pandas" ^
    --hidden-import "openpyxl" ^
    --hidden-import "PIL" ^
    --hidden-import "matplotlib" ^
    --hidden-import "flask" ^
    --hidden-import "requests" ^
    --hidden-import "yaml" ^
    --hidden-import "lark_oapi" ^
    --hidden-import "lark_oapi.ws.client" ^
    --hidden-import "lark_oapi.api.im.v1.model.p2_im_message_receive_v1" ^
    launcher.py

echo.
echo ================================
echo 打包完成！
echo 文件位置: dist\阿里月度报告邮件自动化同步_Web版.exe
echo ================================
pause
