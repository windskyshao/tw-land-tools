# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

# 🔥 datas 中的檔案會被打包到 _internal 目錄
# 注意：原本還包含 ('通訊錄.xlsx', '.') 與 ('chromedriver.exe', '.')，
# 公開版本已移除（前者為使用者個人聯絡人，後者需自行下載對應 Chrome 版本）
datas = [('base_dir_helper.py', '.'), ('zone_table.py', '.'), ('marketing_deck_factory.py', '.'), ('case_flow.py', '.'), ('credential_helper.py', '.'), ('config_manager.py', '.'), ('data_editor.py', '.'), ('rent_report.py', '.'), ('perf_report.py', '.'), ('marketing_deck.py', '.'), ('marketing_deck_ui.py', '.'), ('marketing_deck_street.py', '.'), ('marketing_deck_land.py', '.'), ('marketing_deck_portrait.py', '.'), ('marketing_deck_cover.py', '.'), ('case_export.py', '.'), ('fzt_frame.png', '.'), ('fzt_cover_overlay.png', '.'), ('fzt_logo.png', '.'), ('fzt_logo_hd.png', '.'), ('fzt_logo_vertical.png', '.'), ('fzt_fulllife_blue.png', '.'), ('deal_ui.py', '.'), ('landmap_cat.png', '.'), ('tw_roads.json.gz', '.'), ('landmap_api.py', '.'), ('實價登錄申報書_租_範本.pdf', '.'), ('業績分配表_範本.pdf', '.'), ('export_archive_new.py', '.'), ('webdriver_helper.py', '.'), ('easyocr_helper.py', '.'), ('rapidocr_helper.py', '.'), ('land.py', '.'), ('land_auto.py', '.'), ('case_attach.py', '.'), ('case_merge.py', '.'), ('case_import.py', '.'), ('zone_cert.py', '.'), ('post591.py', '.'), ('fb_post.py', '.'), ('deck_share.py', '.'), ('my_card.py', '.'), ('data_stamp.py', '.'), ('photo_captions.py', '.'), ('tk_textmenu.py', '.'), ('dnd_helper.py', '.'), ('case_nlma.py', '.'), ('case_tcdmap.py', '.'), ('parking_info.py', '.'), ('luz.py', '.'), ('nlma.py', '.'), ('nlma_nbupic.py', '.'), ('tainan_permit.py', '.'), ('gbmap.py', '.'), ('fulllife_facility.py', '.'), ('nearby_facts.py', '.'), ('deck_refresh.py', '.'), ('step_log.py', '.'), ('V523.py', '.'), ('nlscmaps.py', '.'), ('urbangis.py', '.'), ('tcdmap.py', '.'), ('geologycloud.py', '.'), ('interior_price.py', '.'), ('price104.py', '.'), ('hinet.py', '.'), ('qpt_hinet.py', '.'), ('GUI_transcript_pdf 1141021-01.py', '.'), ('finance_tax.py', '.'), ('kaohsiung_tax.py', '.'), ('captcha_utils.py', '.'), ('build_school_district_data.py', '.'), ('build_tainan_school_district_data.py', '.'), ('build_pingtung_school_district_data.py', '.'), ('school_district_query.py', '.'), ('school_district_lookup.py', '.'), ('ris_query_selenium.py', '.'), ('ris_query_wrapper.py', '.'), ('高雄市_國中學區資料.json', '.'), ('高雄市_國小學區資料.json', '.'), ('屏東縣國中學區資料.json', '.'), ('屏東縣國小學區資料.json', '.'), ('台南市國中學區資料.json', '.'), ('台南市國小學區資料.json', '.'), ('settings.json', '.'), ('google_popup_coords.json', '.')]
# 🔥 系統使用說明文檔.html 移到 COLLECT 階段，放在與 exe 同層目錄
binaries = []
# 🔥 只保留主程式需要的套件（GUI相關）
# 子程式的套件（selenium, torch, easyocr等）由 python_embedded 提供
# 🔥 添加 pandas 和 Excel 相關套件（通訊錄載入功能需要）
hiddenimports = ['tkintermapview', 'geocoder', 'customtkinter', 'timeit', 'importlib', 'importlib.util', 'pandas', 'openpyxl', 'xlrd']
# 檔案拖曳(tkinterdnd2＋tkdnd 元件)、輸入框右鍵選單
hiddenimports += ['tk_textmenu', 'dnd_helper', 'tkinterdnd2', 'tkinterdnd2.TkinterDnD']
_dnd = collect_all('tkinterdnd2')
datas += _dnd[0]; binaries += _dnd[1]; hiddenimports += _dnd[2]


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # 🔥 排除子程式專用的大型套件（由 python_embedded 提供）
    # 注意：psutil 和 docx 主程式需要，不能排除！
    # 🔥 pandas 和 openpyxl 主程式需要（通訊錄載入功能），不能排除！
    excludes=[
        'torch', 'torchvision', 'torchaudio', 'torch.utils',
        'selenium', 'webdriver_manager',
        'easyocr', 'cv2', 'opencv',
        'scipy', 'scipy.stats', 'scipy.special',
        'sklearn', 'scikit-image', 'skimage',
        # 'PIL', 'Pillow',  # 🔥 不排除 Pillow，因為 tkintermapview 需要
        # 'numpy', 'numpy.core', 'numpy.lib',  # 🔥 不排除 numpy，因為 pandas 需要
        'fitz', 'PyMuPDF', 'pikepdf',
        'fpdf', 'fpdf2',
        'keyboard', 'pyautogui', 'pyscreeze',
        # 'openpyxl',  # 🔥 不排除 openpyxl，通訊錄載入需要
        'matplotlib',  # 🔥 matplotlib 可以排除
        # 'pandas',  # 🔥 不排除 pandas，通訊錄載入需要
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='地籍資料查詢系統',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    # 🔥 將系統使用說明文檔.html 放在與 exe 同層目錄（不是 _internal 目錄）
    [('系統使用說明文檔.html', '系統使用說明文檔.html', 'DATA')],
    strip=False,
    upx=True,
    upx_exclude=[],
    name='地籍資料查詢系統',
)
