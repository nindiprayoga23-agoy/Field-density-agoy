"""
Build Script — Field Density Test Application
Builds a standalone .exe using PyInstaller.
Run: python build.py
"""

import subprocess
import sys
import os
import shutil

APP_NAME = "Field Density Test"
MAIN_SCRIPT = "main.py"
ICON = "icon.ico"

MODULES = [
    "gui.py",
    "calculator.py",
    "chart_generator.py",
    "excel_handler.py",
    "pdf_report.py",
    "icon.ico",
]

HIDDEN_IMPORTS = [
    "openpyxl",
    "matplotlib",
    "matplotlib.backends.backend_agg",
    "reportlab",
    "reportlab.lib",
    "reportlab.platypus",
    "PIL",
    "PIL.Image",
    "PIL.ImageTk",
    "customtkinter",
]


def main():
    print("=" * 60)
    print(f"  BUILD: {APP_NAME}")
    print("=" * 60)

    # 1. Install PyInstaller if not available
    print("\n[1/4] Checking PyInstaller...")
    try:
        import PyInstaller
        print(f"  [+] PyInstaller {PyInstaller.__version__} found")
    except ImportError:
        print("  -> Installing PyInstaller...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
        print("  [+] PyInstaller installed")

    # 2. Install dependencies
    print("\n[2/4] Checking dependencies...")
    req_file = os.path.join(os.path.dirname(__file__), "requirements.txt")
    if os.path.exists(req_file):
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", req_file])
    subprocess.check_call([sys.executable, "-m", "pip", "install", "Pillow"])
    print("  [+] Dependencies ready")

    # 3. Find customtkinter path
    print("\n[3/5] Locating customtkinter...")
    try:
        import customtkinter
        ctk_path = os.path.dirname(customtkinter.__file__)
        print(f"  [+] found at: {ctk_path}")
    except ImportError:
        print("  -> Installing customtkinter...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "customtkinter"])
        import customtkinter
        ctk_path = os.path.dirname(customtkinter.__file__)
        print(f"  [+] customtkinter installed at: {ctk_path}")

    # 4. Build command
    print("\n[4/5] Building executable...")

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--onefile",
        "--windowed",
        f"--name={APP_NAME}",
    ]

    # Add hidden imports
    for hi in HIDDEN_IMPORTS:
        cmd.extend(["--hidden-import", hi])

    # Add data files (modules)
    for mod in MODULES:
        if os.path.exists(mod):
            cmd.extend(["--add-data", f"{mod};."])

    # Add customtkinter data
    cmd.extend(["--add-data", f"{ctk_path};customtkinter"])

    # Icon (for .exe file icon)
    icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ICON)
    if os.path.exists(icon_path):
        cmd.extend(["--icon", icon_path])
        print(f"  [+] Icon: {icon_path}")
    else:
        print(f"  [!] Icon not found: {icon_path}")

    # Main script
    cmd.append(MAIN_SCRIPT)

    print(f"  Command: {' '.join(cmd)}\n")
    subprocess.check_call(cmd)

    # 5. Done
    print("\n[5/5] Finalizing...")
    dist_path = os.path.join("dist", f"{APP_NAME}.exe")
    if os.path.exists(dist_path):
        size_mb = os.path.getsize(dist_path) / (1024 * 1024)
        print("\n" + "=" * 60)
        print(f"  [+] BUILD SUCCESSFUL!")
        print(f"  Output: {os.path.abspath(dist_path)}")
        print(f"  Size:   {size_mb:.1f} MB")
        print("=" * 60)
    else:
        print("\n" + "!" * 60)
        print("  [-] BUILD FAILED: Executable not found in dist/")
        print("!" * 60)

    # Cleanup
    for cleanup in ["build", f"{APP_NAME}.spec"]:
        if os.path.isdir(cleanup):
            shutil.rmtree(cleanup, ignore_errors=True)
        elif os.path.isfile(cleanup):
            os.remove(cleanup)
    print("  Cleaned up build artifacts.")


if __name__ == "__main__":
    main()
