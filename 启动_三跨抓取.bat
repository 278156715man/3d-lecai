@echo off
chcp 936 >nul
title 乐彩3D 金银铜三跨 抓取·评分·积分榜
cd /d "E:\WPS云盘保存\3D三\乐彩抓取数据"
if exist "C:\Program Files\Python38\python.exe" (
  "C:\Program Files\Python38\python.exe" "乐彩3D三跨积分榜.py"
) else (
  python "乐彩3D三跨积分榜.py"
)
if errorlevel 1 pause
