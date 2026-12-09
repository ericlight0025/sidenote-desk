"""印出要貼進 Notepad++「執行」對話框的命令。用法：python npp_command.py

不會修改 Notepad++ 的任何設定檔，只是把這台電腦上的正確路徑組好給你複製。
"""
import os
import sys


def build_command(python_exe: str, run_py: str) -> str:
    folder = os.path.dirname(python_exe)
    pythonw = os.path.join(folder, "pythonw.exe")
    exe = pythonw if os.path.exists(pythonw) else python_exe  # pythonw 不會多跳一個黑色主控台視窗
    return (f'"{exe}" "{run_py}" --line $(CURRENT_LINE) '
            f'"--select=$(CURRENT_WORD)" "$(FULL_CURRENT_PATH)"')


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    cmd = build_command(sys.executable, os.path.join(here, "run.py"))
    print("請把下面這一整行貼到 Notepad++ 的「執行 → 執行...」（F5）對話框：\n")
    print(cmd)
    print("\n然後按「儲存...」，名稱填「本機文件旁註：新增註解」，快捷鍵選 Ctrl+Alt+M（若衝突可改用其他組合）。")
