@echo off
chcp 936 >nul
cd /d "E:\WPS云盘保存\3D三\乐彩抓取数据\胆码3+1排名抓取"
"C:\Program Files\Python38\python.exe" 乐彩3D胆码3+1积分榜.py --cli --track --fetch >> 运行日志.txt 2>&1
"C:\Program Files\Python38\python.exe" 乐彩3D胆码3+1积分榜.py --cli --board >> 运行日志.txt 2>&1
