import sys
try:
    import PyInstaller
    print(f"PyInstaller {PyInstaller.__version__}")
except ImportError:
    print("PyInstaller NOT installed")
