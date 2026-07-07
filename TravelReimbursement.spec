# -*- mode: python ; coding: utf-8 -*-
# v2.0 强制OCR版：保留numpy（OCR预处理需要），排除ML大库减小体积
# UPX压缩：确保upx.exe在PATH中，或通过--upx-dir指定

a = Analysis(
    ['TravelReimbursement.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[
        'PIL._tkinter_finder',      # Pillow ImageTk 打包依赖
        'numpy',                    # OCR 预处理（对比度/锐化/二值化）必需
        'openpyxl',                 # Excel报表生成
        'fitz',                     # PyMuPDF PDF处理
        'requests',                 # 百度OCR HTTP调用
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # 强制OCR版本：保留numpy，排除纯ML大库大幅减小体积
    excludes=[
        'torch', 'torchvision', 'torchaudio',
        'tensorflow', 'keras',
        'scipy', 'sklearn', 'scikit-learn',
        'matplotlib', 'seaborn', 'plotly', 'bokeh',
        'pandas', 'dask',
        'sympy',
        'paddleocr', 'paddlepaddle', 'easyocr',
        'cv2', 'opencv-python', 'opencv-contrib-python',
    ],
    noarchive=False,
    optimize=2,          # 字节码优化级别 0/1/2（2最激进，体积最小）
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='差旅报销助手_v2.0_强制OCR版',
    debug=False,
    bootloader_ignore_signals=False,
    strip=True,                 # 去除二进制调试符号（减小体积）
    upx=True,                   # 启用UPX压缩（减小体积约30-50%）
    upx_exclude=[               # 这些DLL压缩后容易崩溃，排除
        'VCRUNTIME140.dll',
        'MSVCP140.dll',
        'api-ms-win-crt-runtime-l1-1-0.dll',
        'python3*.dll',
    ],
    runtime_tmpdir=None,
    console=False,              # 纯GUI，不弹黑框
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # 图标：留空使用系统默认图标（避免硬编码本机路径）
    # 如需自定义图标，可在本机放置icon.ico并改为：icon=['icon.ico']
)
