import os
import subprocess
import time

report_path = r"C:\Users\Danial\Hurst Metallurgical Laboratory\Hurst Metallurgical Team - Reports\A_TEST_DIRECTORY\2026\CN#######\CN#######.docx"

# 1. Force close Word (ignores errors if Word isn't open)
subprocess.run(
    ["taskkill", "/F", "/IM", "WINWORD.EXE"], capture_output=True
)
time.sleep(1)

# 2. PUT YOUR CSV-TO-WORD CODE HERE

# 3. Reopen the report
os.startfile(report_path)
