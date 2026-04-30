import subprocess
import sys
import os

os.chdir(os.path.dirname(os.path.abspath(__file__)))

subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller", "-q"])

script = os.path.join(os.getcwd(), "open_client_folder.py")
name = "路径查看器"

subprocess.check_call([
    sys.executable, "-m", "PyInstaller",
    "--onefile", "--windowed",
    "--name", name,
    script,
])

dist_dir = os.path.join(os.getcwd(), "dist", name + ".exe")
print(f"\n打包完成！exe位于: {dist_dir}")
try:
    input("按回车退出...")
except EOFError:
    pass
