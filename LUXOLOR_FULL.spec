# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all, collect_submodules

block_cipher = None
datas_, binaries_, hidden_ = [], [], []

for pkg in [
    'eel', 'bottle', 'gevent', 'gevent_websocket',
    'psutil',
    'pydrive2', 'oauth2client', 'httplib2',
    'googleapiclient', 'google',
    'pandas', 'numpy', 'openpyxl',
    'selenium', 'tkinter', 'pkg_resources',
    'win32api', 'win32con',
]:
    try:
        d, b, h = collect_all(pkg)
        datas_ += d; binaries_ += b; hidden_ += h
    except Exception:
        pass

hidden_ += [
    'winreg', 'tkinter', 'tkinter.filedialog',
    'urllib.request', 'zipfile', 'shutil', 'hashlib',
    'subprocess', 'socket', 'json', 'time', 'os', 'sys',
    'whichcraft', 'pkg_resources.py2_compat',
    'numpy.core._multiarray_umath',
    'numpy.core.multiarray',
    'pandas._libs.tslibs.base',
    'pandas._libs.tslibs.np_datetime',
    'pandas._libs.tslibs.nattype',
    'pandas._libs.tslibs.timestamps',
    'openpyxl.styles.stylesheet',
    'pydrive2.auth', 'pydrive2.drive', 'pydrive2.files',
    'oauth2client.client', 'oauth2client.file', 'oauth2client.tools',
    'googleapiclient.discovery', 'googleapiclient.http',
    'google.auth.transport.requests', 'google.oauth2.credentials',
    'selenium.webdriver.chrome.service',
    'selenium.webdriver.chrome.options',
    'selenium.webdriver.chrome.webdriver',
    'selenium.webdriver.remote.webdriver',
    'selenium.webdriver.remote.remote_connection',
    'selenium.webdriver.common.by',
    'selenium.webdriver.common.keys',
    'selenium.webdriver.support.ui',
    'selenium.webdriver.support.expected_conditions',
    'gevent.socket', 'gevent.ssl', 'gevent.monkey',
    'gevent_websocket.handler', 'gevent_websocket.websocket',
]

datas_ += [('web', 'web')]

a = Analysis(
    ['main.py'],
    pathex=['.'],
    binaries=binaries_,
    datas=datas_,
    hiddenimports=list(set(hidden_)),
    hookspath=[],
    runtime_hooks=[],
    excludes=['matplotlib', 'IPython', 'jupyter', 'scipy', 'PIL', 'cv2'],
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz, a.scripts, a.binaries, a.zipfiles, a.datas, [],
    name='LUXOLOR_FULL',
    debug=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
)
