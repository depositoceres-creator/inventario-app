import os
import sys
import subprocess

def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

if __name__ == "__main__":
    app_path = os.path.join(base_dir(), "streamlit_app.py")
    subprocess.call(["streamlit", "run", app_path])