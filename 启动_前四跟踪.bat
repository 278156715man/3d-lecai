@echo off
chcp 936 >nul
cd /d "E:\WPS云盘保存\3D三\乐彩抓取数据"
echo ================ %date% %time% ================ >> "前四跟踪_日志.txt"
"C:\Program Files\Python38\python.exe" "乐彩3D三跨积分榜.py" --cli --track --fetch >> "前四跟踪_日志.txt" 2>&1