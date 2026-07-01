"""
Field Density Test - Sand Cone Method (SNI 2828:2011)
Desktop application for field density testing on embankment work.

Entry point - Run this file to start the application.
"""

import tkinter as tk
import customtkinter as ctk
import sys
import os

# Add current directory to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gui import FieldDensityApp


def resource_path(relative_path):
    """Get absolute path — works for dev and PyInstaller bundle."""
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


def main():
    ctk.set_appearance_mode("dark")  
    ctk.set_default_color_theme("blue")  
    
    root = ctk.CTk()
    root.title("Field Density Test")

    # Set app icon
    icon_path = resource_path("icon.ico")
    try:
        if os.path.exists(icon_path):
            root.iconbitmap(icon_path)
    except Exception:
        pass

    # Center window on screen
    root.update_idletasks()
    screen_w = root.winfo_screenwidth()
    screen_h = root.winfo_screenheight()
    win_w = 1150
    win_h = 780
    x = (screen_w - win_w) // 2
    y = max(20, (screen_h - win_h) // 2 - 20)
    root.geometry(f"{win_w}x{win_h}+{x}+{y}")
    root.minsize(1000, 680)

    # App instance
    app = FieldDensityApp(root)

    root.mainloop()


if __name__ == "__main__":
    main()

