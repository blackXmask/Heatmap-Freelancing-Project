#!/usr/bin/env python3
"""
Build script for Lottery Heat Map Application.
Creates a standalone executable using PyInstaller.
FIXED: Excludes PyQt5 to prevent Qt bindings conflict.
"""

import os
import sys
import subprocess

def main():
    print("=" * 60)
    print("Lottery Heat Map - Build Script (FIXED)")
    print("=" * 60)
    
    # Check if PyInstaller is installed
    try:
        import PyInstaller
    except ImportError:
        print("Installing PyInstaller...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
    
    # Build command with PyQt5 excluded to prevent conflicts
    cmd = [
        "pyinstaller",
        "--name", "LotteryHeatMap",
        "--onefile",
        "--windowed",
        "--clean",
        "--noconfirm",
        # CRITICAL: Exclude PyQt5 to prevent Qt bindings conflict
        "--exclude-module", "PyQt5",
        "--exclude-module", "PySide2",
        "--exclude-module", "PySide6",
        # Hidden imports for PyQt6
        "--hidden-import", "PyQt6.QtWebEngineWidgets",
        "--hidden-import", "PyQt6.QtWebEngineCore",
        "--hidden-import", "PyQt6.sip",
        # Data processing libraries
        "--hidden-import", "pandas",
        "--hidden-import", "numpy",
        "--hidden-import", "folium",
        "--hidden-import", "openpyxl",
        "--hidden-import", "xlrd",
        "--hidden-import", "branca",
        # Add data folder
        "--add-data", f"data{os.pathsep}data",
        # Source file
        "src/main.py"
    ]
    
    print("Building executable...")
    print("Command:", " ".join(cmd))
    print()
    
    try:
        subprocess.check_call(cmd)
        print("\n" + "=" * 60)
        print("✓ Build completed successfully!")
        exe_name = "LotteryHeatMap.exe" if sys.platform == "win32" else "LotteryHeatMap"
        print(f"✓ Executable location: dist/{exe_name}")
        print("=" * 60)
    except subprocess.CalledProcessError as e:
        print(f"\n✗ Build failed with error code: {e.returncode}")
        sys.exit(1)

if __name__ == "__main__":
    main()