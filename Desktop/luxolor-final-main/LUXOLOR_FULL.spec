# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = [('web', 'web')]
binaries = []
hiddenimports = [
    'numpy.core._multiarray_umath',
    'numpy.core.multiarray',
    'pandas._libs.tslibs.base',
    'pandas._libs.tslibs.nattype',
    'pandas._libs.tslibs.np_datetime',
    'pandas._libs.tslibs.offsets',
    'pandas._libs.tslibs.timedeltas',
    'pandas._libs.tslibs.timestamps',
    'openpyxl.styles.stylesheet',
    'pydrive2.auth',
    'pydrive2.drive',
    'pydrive2.files',
    'oauth2client.client',
    'oauth2client.file',
    'oauth2client.tools',
    'selenium.webdriver.chrome.service',
    'selenium.webdriver.chrome.webdriver',
    'selenium.webdriver.remote.webdriver',
    'selenium.webdriver.remote.remote_connection',
    'gevent_websocket.handler',
    'gevent_websocket.websocket',
]

# Collecter tous les modules pour chaque package critique
for pkg in ['eel', 'bottle', 'gevent', 'gevent_websocket', 'pydrive2', 'oauth2client', 
            'httplib2', 'googleapiclient', 'google', 'pandas', 'numpy', 'openpyxl', 
            'selenium', 'tkinter', 'pkg_resources', 'psutil', 'win32api', 'win32con']:
    try:
        tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all(pkg)
        datas += tmp_datas
        binaries += tmp_binaries
        hiddenimports += tmp_hiddenimports
    except:
        pass

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'IPython', 'jupyter', 'scipy', 'PIL', 'cv2'],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='LUXOLOR_FULL',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)
