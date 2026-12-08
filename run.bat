@echo off
rem 启动程序（固定文件 erp对应表.xlsx、对应表.xlsx、业种卖区基础数据表.xlsx 需与 erptj26.exe 在同一目录）
cd /d "%~dp0bin\Release"
start "" erptj26.exe
