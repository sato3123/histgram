"""HistogramTool.exe (名前を変えた署名済み pythonw.exe) で起動されたときにアプリを開く"""
import os
import sys

if os.path.basename(sys.executable).lower() == "histogramtool.exe":
    try:
        import histogram_app
        histogram_app.main()
    finally:
        os._exit(0)
