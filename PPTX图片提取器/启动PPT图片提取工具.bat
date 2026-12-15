@echo off
rem 切换到本 bat 所在目录，保证能找到同目录下的工具脚本
cd /d "%~dp0"

rem 用 pythonw 无窗口方式启动，不额外弹出黑色命令行窗口
start "" pythonw "ppt_image_extractor.py"
