#!/usr/bin/env python3
"""
照片黏貼表自動填入工具 v5
By Kiki
"""

import os, sys, shutil, zipfile, copy, re, threading, tempfile, json, queue, time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from lxml import etree
from PIL import Image, ImageTk, ImageDraw, ImageOps
import tkinter as tk
from tkinter import filedialog, messagebox

# ─────────────────────────────────────────────────────────────────────
import platform
IS_MAC = platform.system() == 'Darwin'

VERSION = "3.1"
GITHUB_REPO = "kikiwang351/photo-paste"

# ── 背景執行緒 → 主執行緒的畫面更新佇列 ──
# Tk 不是執行緒安全：背景執行緒不直接碰視窗元件，而是把要做的事丟進佇列，
# 由主執行緒（App._pump_ui）定時取出執行，避免偶發當掉或關程式時報錯。
_ui_queue = queue.Queue()

def ui_call(fn):
    """把一個『要動到畫面』的函式排給主執行緒執行（任何執行緒都可呼叫）"""
    _ui_queue.put(fn)

# ── 本次執行專用的暫存資料夾 ──
# 旋轉、裁切、自動轉正產生的照片暫存都放這裡，關閉程式時整個刪掉，
# 不會在電腦裡留下卷宗照片。
_SESSION_PREFIX = "photo_paste_session_"
_session_tmp = None

def session_tmp_dir():
    global _session_tmp
    if _session_tmp is None or not os.path.isdir(_session_tmp):
        _session_tmp = tempfile.mkdtemp(prefix=_SESSION_PREFIX)
    return _session_tmp

def new_tmp_path(suffix=".jpg"):
    """在本次暫存資料夾裡建一個不會重名的暫存檔路徑"""
    fd, p = tempfile.mkstemp(suffix=suffix, dir=session_tmp_dir())
    os.close(fd)
    return p

def cleanup_session_tmp():
    """關閉程式時刪除本次暫存資料夾"""
    if _session_tmp:
        shutil.rmtree(_session_tmp, ignore_errors=True)

def cleanup_stale_session_tmps(max_age_days=3):
    """清掉以前沒正常關閉（當機、強制結束）而殘留的暫存資料夾。
    只刪超過 max_age_days 天沒動過的，避免誤刪另一個正在開的視窗的暫存。"""
    try:
        cutoff = time.time() - max_age_days * 86400
        for d in Path(tempfile.gettempdir()).glob(_SESSION_PREFIX + "*"):
            try:
                if d.is_dir() and d.stat().st_mtime < cutoff:
                    shutil.rmtree(d, ignore_errors=True)
            except Exception:
                pass
    except Exception:
        pass

def natural_key(s):
    """自然排序：IMG_2 排在 IMG_10 前面（和檔案總管的排序一致）"""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(s))]

_XML_BAD_CHARS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")

def xml_safe(s):
    """去掉 Word（XML）不允許的控制字元。從 Word／網頁複製貼上的文字常夾帶
    \\x0b（Word 的換行）等字元，不處理的話產生 Word 會整個失敗。"""
    if not s:
        return ""
    s = str(s).replace("\x0b", " ").replace("\x0c", " ")
    return _XML_BAD_CHARS.sub("", s)

def _version_gt(a, b):
    """a 是否比 b 新：用數字式比較，避免字串比較的 '3.10' < '3.9' 陷阱"""
    def parse(v):
        out = []
        for x in str(v).split("."):
            try: out.append(int(x))
            except ValueError: out.append(0)
        return out
    return parse(a) > parse(b)

def check_for_update(root, on_found=None, on_status=None):
    """背景檢查是否有新版本。
    on_found(latest, exe_url, notes): 發現新版時呼叫（預設直接跳提示）；notes 為該版
                               在 GitHub Release 的更新說明（新增功能），可能為空字串。
    on_status(kind, detail):   回報檢查結果，kind 為 'newer'/'latest'/'error'，
                               detail 為說明字串。供 DEBUG／手動檢查顯示結果用；
                               自動檢查可不傳（保持安靜，不打擾使用者）。
    """
    import urllib.request, json

    def _report(kind, detail):
        if on_status:
            ui_call(lambda: on_status(kind, detail))

    def _check():
        try:
            url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
            req = urllib.request.Request(url, headers={"User-Agent": "photo-paste-updater"})
            with urllib.request.urlopen(req, timeout=8) as r:
                data = json.loads(r.read())
            latest = data.get("tag_name", "").lstrip("v")
            if not latest:
                _report("error", "GitHub 回應沒有版本號（tag_name 為空）")
                return
            if not _version_gt(latest, VERSION):
                _report("latest", f"目前 v{VERSION} 已是最新版（線上最新 v{latest}）。")
                return
            exe_url = next((a["browser_download_url"] for a in data.get("assets", [])
                            if a["name"].endswith(".exe")), None)
            if not exe_url:
                _report("error", f"找到新版 v{latest}，但該 release 沒有 .exe 可下載。")
                return
            notes = (data.get("body") or "").strip()   # Release 更新說明（新增功能）
            cb = on_found or _prompt_update
            ui_call(lambda: cb(latest, exe_url, notes))
            _report("newer", f"發現新版 v{latest}（目前 v{VERSION}）。")
        except Exception as e:
            # 自動檢查時靜默跳過（on_status=None）；手動檢查時把原因顯示出來方便 DEBUG
            _report("error", f"檢查更新失敗：{type(e).__name__}: {e}\n"
                             f"（可能是公司網路／防火牆擋了 api.github.com）")

    threading.Thread(target=_check, daemon=True).start()

def _prompt_update(latest, exe_url, notes=""):
    import webbrowser
    msg = f"目前版本：v{VERSION}\n最新版本：v{latest}\n"
    if notes:
        # 過濾掉 commit 的附註行（Co-Authored-By 等），只顯示前幾行，避免視窗過長
        skip = ("co-authored-by:", "🤖", "generated with")
        lines = [ln for ln in notes.splitlines()
                 if ln.strip() and not ln.strip().lower().startswith(skip)][:8]
        if lines:
            msg += "\n【這次更新】\n" + "\n".join(lines) + "\n"
    msg += "\n點「是」開啟下載頁面，下載後覆蓋舊檔案即可完成更新。"
    ans = messagebox.askyesno("🌿 發現新版本！", msg)
    if ans:
        webbrowser.open(f"https://github.com/{GITHUB_REPO}/releases/latest")

# ── 全域 MIME 對應表（統一一份，不重複定義）──
MIME_TYPES = {
    "jpg":  "image/jpeg", "jpeg": "image/jpeg",
    "png":  "image/png",  "bmp":  "image/bmp",
    "gif":  "image/gif",  "tiff": "image/tiff",
    "tif":  "image/tiff", "jfif": "image/jpeg",
    "webp": "image/webp",
}

# 匯入時接受的副檔名（資料夾匯入與檔案選擇共用）
IMPORT_EXTS = {".jpg", ".jpeg", ".jfif", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
IMPORT_FILETYPES = [("圖片", "*.jpg *.jpeg *.jfif *.png *.bmp *.gif *.tif *.tiff *.webp"),
                    ("所有", "*.*")]

# Word 能直接顯示的格式 → 放進 docx 時用的副檔名（依檔案實際內容判斷，不看副檔名）
DOCX_IMG_EXT = {"JPEG": "jpg", "MPO": "jpg", "PNG": "png", "BMP": "bmp",
                "GIF": "gif", "TIFF": "tiff"}

# ── 設定檔（記住地點、上次使用的模板）──
CONFIG_PATH = Path.home() / ".photo_paste_config.json"

def load_config():
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def save_config(data):
    try:
        existing = load_config()
        existing.update(data)
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ── 內建模板路徑 ──
BUNDLED_TEMPLATES = ["照片黏貼A4大圖範本.docx", "照片黏貼一頁雙圖範本.docx"]

def get_bundled_templates():
    """取得內建模板清單（PyInstaller bundle 或開發環境皆可用）"""
    if getattr(sys, "frozen", False):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).parent
    return [(n, base / n) for n in BUNDLED_TEMPLATES if (base / n).exists()]

DEFAULT_LOCATION = "地點：臺中市西屯區文心路二段588號(偵查第八隊辦公室)"
# 內建模板的預設頁首整行文字（臺中市刑事警察大隊偵辦000等人毒品案照片黏貼表）
DEFAULT_HEADER   = "臺中市刑事警察大隊偵辦000等人毒品案照片黏貼表"

# ── 說明/地點/編號 的字型與縮字設定（集中於此方便調整）──
FORM_FONT         = "標楷體"   # 統一字型；空格子新建文字也一律用它，避免字體跑掉
FORM_BASE_SZ      = 28        # 內文基準字級（half-point）= 14pt，標題/前綴永遠用這個
FORM_KEEP_14_UPTO = 40        # 內容字數 ≤ 此值維持 14pt，超過才開始縮
FORM_MIN_SZ       = 16        # 縮字安全下限（half-point）= 8pt，避免縮到看不見
COLS = 3  # 每排3欄，一次看更多

def fix_ime_entry(entry):
    """修正中文輸入法無法輸入標點符號的問題
    根據測試：中文輸入法送來的符號 keysym 是亂碼，但 char 是正確字元
    策略：char 有值但 keysym 對不上時，直接插入 char
    """
    # 正常英數鍵的 keysym 對照（這些不需要特殊處理）
    NORMAL_KEYSYMS = {
        'period','comma','slash','semicolon','colon','apostrophe','quotedbl',
        'exclam','question','parenleft','parenright','bracketleft','bracketright',
        'braceleft','braceright','at','numbersign','dollar','percent','asciicircum',
        'ampersand','asterisk','minus','plus','equal','less','greater','asciitilde',
        'grave','backslash','bar','space','underscore',
    }
    def on_key(e):
        ch = e.char
        # 沒有字元，或是正常可見 ASCII，或 keysym 是正常鍵，都不處理
        if not ch: return
        # 長度 > 1 的 char 是組合字（如中文字），tkinter 會正常處理
        if len(ch) > 1: return
        # 如果 keysym 是正常英數鍵名，不處理
        if e.keysym in NORMAL_KEYSYMS: return
        # 可列印字元且 keysym 不對應（輸入法送來的符號）
        if ch.isprintable() and e.keysym not in (ch, f'U{ord(ch):04X}'):
            try:
                try:
                    sel_start = entry.index(tk.SEL_FIRST)
                    sel_end   = entry.index(tk.SEL_LAST)
                    entry.delete(sel_start, sel_end)
                    idx = sel_start
                except tk.TclError:
                    idx = entry.index(tk.INSERT)
                entry.insert(idx, ch)
                entry.icursor(idx + 1)
            except Exception:
                pass
            return "break"
    entry.bind("<KeyPress>", on_key, add=True)
    return entry


# 縮圖快取（記憶體）：key=路徑+mtime+尺寸, value=PIL Image bytes
_thumb_cache = {}
_thumb_lock  = threading.Lock()
_load_pool   = ThreadPoolExecutor(max_workers=4)

def get_thumb(path, max_w, max_h):
    """快取縮圖：相同檔案+尺寸只處理一次"""
    try:
        st  = os.stat(path)
        key = f"{path}|{st.st_size}|{st.st_mtime}|{max_w}|{max_h}"
        with _thumb_lock:
            if key in _thumb_cache:
                return _thumb_cache[key].copy()
        with Image.open(path) as im:
            # JPEG 直接用縮小解碼（只影響畫面上的縮圖，不影響輸出 Word 的畫質），大照片載入快很多
            try: im.draft("RGB", (max_w, max_h))
            except Exception: pass
            img = im.convert("RGB")
        img.thumbnail((max_w, max_h), Image.LANCZOS)
        with _thumb_lock:
            if len(_thumb_cache) > 300:
                # 清掉最舊的 100 筆
                keys = list(_thumb_cache.keys())[:100]
                for k in keys: del _thumb_cache[k]
            _thumb_cache[key] = img.copy()
        return img
    except Exception:
        return Image.new("RGB", (min(max_w,4), min(max_h,3)), (220,225,210))


def normalize_orientation(path):
    """若照片含 EXIF 方向資訊（手機/相機拍的橫拍、倒拍），回傳『轉正後另存』的暫存檔路徑；
    已是正向或無方向資訊則原樣回傳、不動檔案（不重存、不掉畫質）。"""
    try:
        img = Image.open(path)
        orient = img.getexif().get(0x0112, 1)   # 0x0112 = EXIF Orientation
        if orient in (0, 1):
            return path
        fixed = ImageOps.exif_transpose(img).convert("RGB")
        tmp = new_tmp_path(".jpg")
        fixed.save(tmp, "JPEG", quality=95)
        return tmp
    except Exception:
        return path


def prepare_image_for_docx(path, tmp_list):
    """產生 Word 前逐張檢查照片，回傳 (要放進 Word 的檔案路徑, 副檔名)；讀不到回傳 None。
    - 還帶 EXIF 方向的照片（手機直拍、還沒轉正就被合併）先轉正，避免在 Word 裡躺著
    - WebP 等舊版 Word 看不到的格式，轉成無損 PNG
    其餘照片原檔直接放入，不重新壓縮、不縮小，畫質不變。
    新產生的暫存檔會加進 tmp_list，由呼叫端事後刪除。"""
    try:
        with Image.open(path) as im:
            fmt = (im.format or "").upper()
            orient = im.getexif().get(0x0112, 1)
    except Exception:
        return None
    if orient not in (0, 1, None):
        fixed = normalize_orientation(path)
        if fixed != path:
            tmp_list.append(fixed)
            return fixed, "jpg"
    ext = DOCX_IMG_EXT.get(fmt)
    if ext:
        return path, ext
    try:
        with Image.open(path) as im:
            if im.mode == "CMYK":
                im = im.convert("RGB")
            out = new_tmp_path(".png")
            im.save(out, "PNG")      # PNG 無損，不降畫質
        tmp_list.append(out)
        return out, "png"
    except Exception:
        return None


# Notion 現代風配色
C = {
    "bg":         "#f7f7f5",   # 主背景（Notion 米白）
    "bg2":        "#efefed",   # 縮圖畫布背景
    "bg3":        "#f0f0ee",   # 右側面板
    "topbar":     "#191919",   # 頂列深黑（Notion 風）
    "topbar2":    "#2f2f2f",
    "btnbar":     "#f0f0ee",   # 工具列背景
    "editbar":    "#e8e8e6",   # 圖片編輯列（略深）
    "btn_green":  "#2383e2",   # 主要動作 — 藍
    "btn_brown":  "#cb912f",   # 儲存 — 琥珀
    "btn_blue":   "#0f7b6c",   # 匯入 — 青綠
    "btn_purple": "#9065b0",   # 合併 — 紫
    "btn_red":    "#e03e3e",   # 移除 — 紅
    "btn_gray":   "#9b9a97",   # 灰色輔助
    "btn_dark":   "#37352f",   # 深色按鈕
    "text":       "#37352f",   # 主文字（Notion 深棕黑）
    "text2":      "#6b6b68",
    "subtext":    "#9b9a97",   # 輔助說明文字
    "card":       "#ffffff",   # 卡片白
    "card_sel":   "#dbeafe",   # 選取卡片（藍底）
    "card_border":"#e3e3e1",   # 卡片邊框
    "log_bg":     "#191919",   # 記錄區黑底
    "log_fg":     "#2383e2",   # 記錄文字藍
    "entry_bg":   "#ffffff",
    "entry_bd":   "#e3e3e1",
    "right_bg":   "#f7f7f5",
    "sep":        "#e3e3e1",   # 分隔線
    # 向下相容舊引用
    "purple":     "#9065b0",
    "green":      "#2383e2",
    "red":        "#e03e3e",
}

W   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP  = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A   = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
PKG_REL   = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PER_DXA = 635


# ─────────────────────────────────────────────────────────────────────
# 圖片工具
# ─────────────────────────────────────────────────────────────────────

LABEL_CHARS = "abcdefghijklmnopqrstuvwxyz"

# ── 字型快取：避免每次 stamp_label 都重新搜尋字型檔 ──
_font_cache: dict = {}

def _get_label_font(fsize):
    """快取字型物件，相同 size 只載入一次"""
    from PIL import ImageFont
    if fsize in _font_cache:
        return _font_cache[fsize]
    font = None
    for fname in ["arialbd.ttf", "Arial Bold.ttf", "Arial.ttf",
                  "DejaVuSans-Bold.ttf", "DejaVuSans.ttf"]:
        try:
            font = ImageFont.truetype(fname, fsize)
            break
        except Exception:
            pass
    if font is None:
        font = ImageFont.load_default()
    _font_cache[fsize] = font
    return font

def stamp_label(src_path, label):
    """在圖片左上角加上 a/b/c 標示，回傳暫存 jpg 路徑"""
    img = Image.open(src_path).convert("RGB")
    w, h = img.size

    # 字體大小：短邊的 4%，最小 14px（小但清晰）
    fsize = max(14, min(w, h) // 25)
    font = _get_label_font(fsize)

    # 量文字的精確邊界框（bb = left, top, right, bottom）
    tmp_draw = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    try:
        bb = tmp_draw.textbbox((0, 0), label, font=font)
    except Exception:
        bb = (0, 0, fsize, fsize)

    pad = max(4, fsize // 6)
    margin = pad

    # 矩形用 bb 的完整範圍（避免 descent 被截掉）
    rect_x2 = margin + (bb[2] - bb[0]) + pad * 2
    rect_y2 = margin + bb[3] + pad          # bb[3] 是從 origin 到最低點的距離

    # 半透明底色
    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    od = ImageDraw.Draw(overlay)
    od.rectangle([margin, margin, rect_x2, rect_y2], fill=(20, 20, 20, 200))
    img_rgba = Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")

    # 文字：位置補上 bb 的 top offset，避免字浮在框內
    draw = ImageDraw.Draw(img_rgba)
    tx = margin + pad - bb[0]
    ty = margin + pad - bb[1]
    draw.text((tx, ty), label, fill=(255, 255, 255), font=font)

    out = new_tmp_path(".jpg")
    img_rgba.save(out, "JPEG", quality=95)
    return out


def make_grid_subtable(rIds, img_paths, pic_counter_start, cols, rows,
                       cell_w_dxa=9074, cell_h_dxa=11330):
    """建立 cols x rows 子表格，每格獨立放一張圖，可在 Word 單獨調整大小"""
    CW = cell_w_dxa // cols
    CH = cell_h_dxa // rows

    # 計算統一顯示尺寸：每張各自縮放後，取最小的寬度作為統一寬度
    img_sizes = []
    for p in img_paths[:len(rIds)]:
        try:
            with Image.open(p) as im: img_sizes.append(im.size)
        except: img_sizes.append((3, 4))

    # 保留 2% 邊距，避免捨入溢出格線
    avail_w = int(CW * EMU_PER_DXA * 0.98)
    avail_h = int(CH * EMU_PER_DXA * 0.98)

    # 每張圖各自算出最大可放尺寸（各自填滿自己的格子，不統一縮小）
    each_sizes = []
    for iw, ih in img_sizes:
        ratio = min(avail_w / iw, avail_h / ih)
        each_sizes.append((int(iw * ratio), int(ih * ratio)))

    tbl = etree.Element(f"{{{W}}}tbl")
    tblPr = etree.SubElement(tbl, f"{{{W}}}tblPr")
    tblW_el = etree.SubElement(tblPr, f"{{{W}}}tblW")
    tblW_el.set(f"{{{W}}}w", str(cell_w_dxa)); tblW_el.set(f"{{{W}}}type", "dxa")
    etree.SubElement(tblPr, f"{{{W}}}tblLayout").set(f"{{{W}}}type", "fixed")
    tblCellMar = etree.SubElement(tblPr, f"{{{W}}}tblCellMar")
    for side in ("top","bottom","left","right"):
        m = etree.SubElement(tblCellMar, f"{{{W}}}{side}")
        m.set(f"{{{W}}}w", "0"); m.set(f"{{{W}}}type", "dxa")
    tblBorders = etree.SubElement(tblPr, f"{{{W}}}tblBorders")
    for side in ("top","bottom","left","right","insideH","insideV"):
        etree.SubElement(tblBorders, f"{{{W}}}{side}").set(f"{{{W}}}val", "none")
    tblGrid = etree.SubElement(tbl, f"{{{W}}}tblGrid")
    for _ in range(cols):
        etree.SubElement(tblGrid, f"{{{W}}}gridCol").set(f"{{{W}}}w", str(CW))

    pic_counter = pic_counter_start
    for row_idx in range(rows):
        tr = etree.SubElement(tbl, f"{{{W}}}tr")
        trPr = etree.SubElement(tr, f"{{{W}}}trPr")
        trH = etree.SubElement(trPr, f"{{{W}}}trHeight")
        trH.set(f"{{{W}}}val", str(CH)); trH.set(f"{{{W}}}hRule", "exact")
        for col_idx in range(cols):
            idx = row_idx * cols + col_idx
            tc = etree.SubElement(tr, f"{{{W}}}tc")
            tcPr = etree.SubElement(tc, f"{{{W}}}tcPr")
            tcW_el = etree.SubElement(tcPr, f"{{{W}}}tcW")
            tcW_el.set(f"{{{W}}}w", str(CW)); tcW_el.set(f"{{{W}}}type", "dxa")
            tcBorders = etree.SubElement(tcPr, f"{{{W}}}tcBorders")
            for side in ("top","bottom","left","right"):
                etree.SubElement(tcBorders, f"{{{W}}}{side}").set(f"{{{W}}}val", "none")
            etree.SubElement(tcPr, f"{{{W}}}vAlign").set(f"{{{W}}}val", "center")
            p = etree.SubElement(tc, f"{{{W}}}p")
            pPr = etree.SubElement(p, f"{{{W}}}pPr")
            etree.SubElement(pPr, f"{{{W}}}jc").set(f"{{{W}}}val", "center")
            sp = etree.SubElement(pPr, f"{{{W}}}spacing")
            sp.set(f"{{{W}}}before", "0"); sp.set(f"{{{W}}}after", "0")
            if idx < len(rIds) and rIds[idx]:   # rId 為 None = 這張讀不到，格子留白
                emu_w, emu_h = each_sizes[idx] if idx < len(each_sizes) else (int(avail_w), int(avail_h))
                r_elem = etree.SubElement(p, f"{{{W}}}r")
                r_elem.append(make_inline_image_xml(rIds[idx], emu_w, emu_h, pic_counter))
                pic_counter += 1
    return tbl, pic_counter


# ─────────────────────────────────────────────────────────────────────
# 核心 DOCX 處理
# ─────────────────────────────────────────────────────────────────────

def calc_image_emu(img_path, cell_w_dxa, cell_h_dxa):
    try:
        with Image.open(img_path) as img:
            img_w, img_h = img.size
    except Exception:
        img_w, img_h = 800, 600  # 圖片損壞時用預設比例
    # 保留 2% 邊距，避免圖片剛好貼邊時因捨入溢出框線
    avail_w = int(cell_w_dxa * EMU_PER_DXA * 0.98)
    avail_h = int(cell_h_dxa * EMU_PER_DXA * 0.98)
    ratio = min(avail_w / max(img_w, 1), avail_h / max(img_h, 1))
    return int(img_w * ratio), int(img_h * ratio)


def clear_cell_content(cell):
    """清除格子內所有段落與子表格（避免重複程式碼）"""
    for el in list(cell):
        tn = el.tag.split("}")[1] if "}" in el.tag else el.tag
        if tn in ("p", "tbl"):
            cell.remove(el)


def make_inline_image_xml(rId, emu_cx, emu_cy, pic_id):
    xml_str = f'''<w:drawing xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}" xmlns:r="{R}">
  <wp:inline distT="0" distB="0" distL="0" distR="0">
    <wp:extent cx="{emu_cx}" cy="{emu_cy}"/>
    <wp:effectExtent l="0" t="0" r="0" b="0"/>
    <wp:docPr id="{pic_id}" name="Photo{pic_id}"/>
    <wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="{A}" noChangeAspect="1"/></wp:cNvGraphicFramePr>
    <a:graphic xmlns:a="{A}">
      <a:graphicData uri="{PIC}">
        <pic:pic xmlns:pic="{PIC}">
          <pic:nvPicPr>
            <pic:cNvPr id="{pic_id}" name="Photo{pic_id}"/>
            <pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr>
          </pic:nvPicPr>
          <pic:blipFill>
            <a:blip r:embed="{rId}"/>
            <a:stretch><a:fillRect/></a:stretch>
          </pic:blipFill>
          <pic:spPr bwMode="auto">
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu_cx}" cy="{emu_cy}"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </pic:spPr>
        </pic:pic>
      </a:graphicData>
    </a:graphic>
  </wp:inline>
</w:drawing>'''
    return etree.fromstring(xml_str)


def apply_custom_header(work_dir, header_text, log_cb):
    """把內建模板頁首的標題段落整行換成使用者輸入的文字。

    作法：掃描 word/header*.xml，找出含「照片黏貼表」的標題段落，
    保留該段第一個 run 的格式（標楷體／字級／粗體），把整段 run 併成
    一個新 run 放入 header_text。找不到標題段落就略過該檔（不報錯），
    這是給「自訂模板沒有相同結構」時的安全網——但 UI 已限制只有內建
    模板才會傳入 header_text。
    """
    XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
    header_files = sorted((work_dir / "word").glob("header*.xml"))
    replaced = False
    for hf in header_files:
        try:
            tree = etree.parse(str(hf))
            root = tree.getroot()
        except Exception:
            continue
        changed = False
        for p in root.iter(f"{{{W}}}p"):
            texts  = p.findall(f".//{{{W}}}t")
            joined = "".join(t.text or "" for t in texts)
            if "照片黏貼表" not in joined:
                continue
            runs = p.findall(f"{{{W}}}r")
            if not runs:
                continue
            # 以第一個 run 的 rPr 當整行的格式範本
            rpr = runs[0].find(f"{{{W}}}rPr")
            rpr_copy = copy.deepcopy(rpr) if rpr is not None else None
            for r in runs:
                p.remove(r)
            new_r = etree.SubElement(p, f"{{{W}}}r")
            if rpr_copy is not None:
                new_r.append(rpr_copy)
            new_t = etree.SubElement(new_r, f"{{{W}}}t")
            new_t.set(XML_SPACE, "preserve")
            new_t.text = xml_safe(header_text)
            changed = True
        if changed:
            tree.write(str(hf), xml_declaration=True, encoding="UTF-8", standalone=True)
            replaced = True
    if replaced:
        log_cb(f"📑 頁首已更新：{header_text}")
    else:
        log_cb("⚠️ 模板頁首找不到標題段落，已略過頁首更新")


def process_docx(template, output, pages, desc_text, location_text, start_num, log_cb, label_merged=True, header_text=None):
    """產生 Word 照片黏貼表，回傳『找不到或讀不到、已留白』的照片清單。

    - 每次用獨立暫存資料夾：避免「開始製作」「儲存」同時跑、或連點兩下時互相刪除
    - 不論成功或失敗，暫存資料夾與暫存照片都會清掉
    - 先寫到暫存檔、完成後才一次換上，中途失敗不會把原本的輸出檔弄壞
    """
    work_dir = Path(tempfile.mkdtemp(prefix="pp_work_", dir=session_tmp_dir()))
    tmp_files = []   # 標示燒印、轉正、格式轉換產生的暫存檔，最後統一刪除
    output_path = Path(output)
    tmp_out = output_path.with_name(output_path.name + ".產生中.tmp")
    try:
        missing = _build_docx(template, work_dir, tmp_files, pages, desc_text, location_text,
                              start_num, log_cb, label_merged, header_text)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(str(tmp_out), 'w', zipfile.ZIP_DEFLATED) as zout:
            for file in work_dir.rglob("*"):
                if file.is_file():
                    zout.write(str(file), str(file.relative_to(work_dir)))
        try:
            os.replace(tmp_out, output_path)
        except PermissionError:
            raise RuntimeError(
                f"輸出檔正在被 Word 或其他程式開啟，無法覆蓋：\n{output_path}\n\n"
                f"請先關閉這個 Word 檔，再按一次。")
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
        for f in tmp_files:
            try: os.remove(f)
            except Exception: pass
        try:
            if tmp_out.exists(): tmp_out.unlink()
        except Exception:
            pass
    if missing:
        log_cb(f"⚠️ 有 {len(missing)} 張照片找不到或無法讀取，該位置已留白")
    log_cb(f"\n🎉 完成！輸出檔案：{output}")
    return missing


def _build_docx(template, work_dir, _stamp_tmps, pages, desc_text, location_text, start_num, log_cb, label_merged=True, header_text=None):
    """把模板解壓到 work_dir 並填入所有頁面（由 process_docx 呼叫，負責打包與清理）"""
    missing = []     # 找不到／讀不到而留白的照片

    with zipfile.ZipFile(template, 'r') as z:
        z.extractall(work_dir)

    doc_xml_path       = work_dir / "word" / "document.xml"
    rels_xml_path      = work_dir / "word" / "_rels" / "document.xml.rels"
    content_types_path = work_dir / "[Content_Types].xml"
    media_dir          = work_dir / "word" / "media"
    media_dir.mkdir(exist_ok=True)

    parser    = etree.XMLParser(remove_blank_text=False)
    doc_tree  = etree.parse(str(doc_xml_path), parser)
    doc_root  = doc_tree.getroot()
    rels_tree = etree.parse(str(rels_xml_path), parser)
    rels_root = rels_tree.getroot()
    ct_tree   = etree.parse(str(content_types_path), parser)
    ct_root   = ct_tree.getroot()

    body   = doc_root.find(f"{{{W}}}body")
    tables = body.findall(f"{{{W}}}tbl")
    if not tables: raise RuntimeError("找不到模板表格")

    template_table = copy.deepcopy(tables[0])

    # 自動偵測模板：每頁幾張照片
    all_rows = template_table.findall(f"{{{W}}}tr")
    # 找出所有「照片格」（單欄、高度較大的列）
    # photo_rows: list of (row_idx, height)
    photo_rows = []
    for ri, row in enumerate(all_rows):
        cells = row.findall(f"{{{W}}}tc")
        trPr  = row.find(f"{{{W}}}trPr")
        trH   = trPr.find(f"{{{W}}}trHeight") if trPr is not None else None
        h     = int(trH.get(f"{{{W}}}val")) if trH is not None else 0
        if len(cells) == 1 and h > 1000:
            photo_rows.append((ri, h))

    photos_per_page = len(photo_rows)  # 1 或 2

    if not photo_rows:
        raise RuntimeError(
            "模板格式不正確：找不到照片格。\n"
            "請確認模板中有「單欄、高度大於 1000 的列」作為照片放置區。"
        )

    # 取第一張照片格的寬高
    first_photo_row = all_rows[photo_rows[0][0]]  # photo_rows[0] = (row_idx, height)
    first_cell = first_photo_row.find(f"{{{W}}}tc")
    tcW_elem   = first_cell.find(f".//{{{W}}}tcW")
    cell_w_dxa = int(tcW_elem.get(f"{{{W}}}w") or 9074) if tcW_elem is not None else 9074

    log_cb(f"📋 模板偵測：每頁 {photos_per_page} 張照片格")

    existing_rids = []
    for rel in rels_root:
        m = re.match(r"rId(\d+)", rel.get("Id", ""))
        if m: existing_rids.append(int(m.group(1)))
    next_rid_num = max(existing_rids, default=15) + 1

    CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
    registered_exts = {e.get("Extension", "").lower() for e in ct_root}

    def ensure_ct(ext_lower, mime):
        if ext_lower not in registered_exts:
            el = etree.SubElement(ct_root, f"{{{CT_NS}}}Default")
            el.set("Extension", ext_lower); el.set("ContentType", mime)
            registered_exts.add(ext_lower)

    def set_cell_text(cell, text, keep_prefix=None):
        """填入表單文字：字型一律標楷體；內容基準14pt、過長才縮（能多小就多小）。

        keep_prefix：若提供且 text 以它開頭，前綴永遠 14pt（標題不縮），只縮後面內容。
        標題格（說明／照片編號）在模板是獨立格、不會經過這裡，本來就維持 14pt。
        """
        text = xml_safe(text)
        if keep_prefix:
            keep_prefix = xml_safe(keep_prefix)
        XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

        def make_rpr(sz):
            """產生標楷體 + 指定字級的 rPr（child 順序符合 OOXML：rFonts→sz→szCs）"""
            rPr = etree.Element(f"{{{W}}}rPr")
            fonts = etree.SubElement(rPr, f"{{{W}}}rFonts")
            for a in ("ascii", "eastAsia", "hAnsi"):
                fonts.set(f"{{{W}}}{a}", FORM_FONT)
            fonts.set(f"{{{W}}}hint", "eastAsia")
            etree.SubElement(rPr, f"{{{W}}}sz").set(f"{{{W}}}val", str(sz))
            etree.SubElement(rPr, f"{{{W}}}szCs").set(f"{{{W}}}val", str(sz))
            return rPr

        def content_sz(s):
            """內容字級：≤門檻維持14pt，超過則線性縮小盡量塞滿，下限 FORM_MIN_SZ"""
            n = len(s)
            if n <= FORM_KEEP_14_UPTO:
                return FORM_BASE_SZ
            return max(FORM_MIN_SZ, int(FORM_BASE_SZ * FORM_KEEP_14_UPTO / n))

        # 保留第一段（含 pPr 對齊等樣式），清掉多餘段落與所有 run
        paragraphs = cell.findall(f"{{{W}}}p")
        if paragraphs:
            p = paragraphs[0]
            for extra in paragraphs[1:]:
                cell.remove(extra)
            for r in p.findall(f"{{{W}}}r"):
                p.remove(r)
        else:
            p = etree.SubElement(cell, f"{{{W}}}p")

        # 切出「永遠14的前綴（標題）」與「可縮的內容」
        if keep_prefix and text.startswith(keep_prefix):
            prefix, body = keep_prefix, text[len(keep_prefix):]
        else:
            prefix, body = "", text

        def add_run(s, sz):
            if not s:
                return
            r = etree.SubElement(p, f"{{{W}}}r")
            r.append(make_rpr(sz))
            t = etree.SubElement(r, f"{{{W}}}t")
            t.text = s
            if s[0] == " " or s[-1] == " ":
                t.set(XML_SPACE, "preserve")

        add_run(prefix, FORM_BASE_SZ)        # 標題/前綴永遠 14pt
        add_run(body, content_sz(body))      # 內容過長才縮

    sect_pr = body.find(f"{{{W}}}sectPr")
    for elem in list(body): body.remove(elem)

    def prepare(src):
        """產檔前檢查一張照片；讀不到就記下來並回傳 None（該格留白，不讓整份失敗）"""
        got = prepare_image_for_docx(src, _stamp_tmps) if src else None
        if got is None:
            missing.append(src)
            log_cb(f"⚠️ 照片找不到或無法讀取，該位置留白：{src}")
        return got

    def add_media(src, ext, stem):
        """把照片原檔複製進 docx 並登記關聯，回傳 rId"""
        nonlocal next_rid_num
        ensure_ct(ext, MIME_TYPES.get(ext, "image/jpeg"))
        dn = f"{stem}.{ext}"
        shutil.copy2(src, media_dir/dn)
        rId = f"rId{next_rid_num}"; next_rid_num += 1
        nr = etree.SubElement(rels_root, f"{{{PKG_REL}}}Relationship")
        nr.set("Id", rId); nr.set("Type", REL_IMAGE); nr.set("Target", f"media/{dn}")
        return rId

    # 輔助：插入一張 page 的圖片到 photo_cell
    def insert_page_image(page, photo_cell, cell_h, gidx):
        nonlocal pic_counter
        paths  = page.get("paths", [])
        layout = page.get("layout", "tb")
        clear_cell_content(photo_cell)
        if not paths:
            etree.SubElement(photo_cell, f"{{{W}}}p"); return
        if len(paths) >= 2:
            GRID_CONF = {"tb":(1,2),"lr":(2,1),"g4":(2,2),"g6":(3,2)}
            gc,gr = GRID_CONF.get(layout,(1,len(paths)))
            if gc*gr < len(paths): gr=(len(paths)+gc-1)//gc
            rids=[]; used_paths=[]
            for k,sp in enumerate(paths):
                got = prepare(sp)
                if got is None:
                    rids.append(None); used_paths.append(None); continue
                sp, ext = got
                # 合併頁：依設定燒上 a/b/c 標示
                if label_merged and k < len(LABEL_CHARS):
                    try:
                        sp = stamp_label(sp, LABEL_CHARS[k])
                        _stamp_tmps.append(sp)
                        ext = "jpg"
                    except Exception as e:
                        log_cb(f"[警告] 標示燒印失敗：{e}")
                rids.append(add_media(sp, ext, f"image_p{gidx+1:03d}_{k}"))
                used_paths.append(sp)
            st,pic_counter=make_grid_subtable(rids,used_paths,pic_counter,gc,gr,cell_w_dxa,cell_h)
            photo_cell.append(st)
            photo_cell.append(etree.fromstring(f'<w:p xmlns:w="{W}"/>'))
        else:
            got = prepare(paths[0])
            if got is None:
                etree.SubElement(photo_cell, f"{{{W}}}p"); return
            ap, ext = got
            rId = add_media(ap, ext, f"image_p{gidx+1:03d}")
            ew,eh=calc_image_emu(ap,cell_w_dxa,cell_h)
            np_=etree.SubElement(photo_cell,f"{{{W}}}p")
            pp=etree.SubElement(np_,f"{{{W}}}pPr")
            jc=etree.SubElement(pp,f"{{{W}}}jc"); jc.set(f"{{{W}}}val","center")
            nr2=etree.SubElement(np_,f"{{{W}}}r")
            nr2.append(make_inline_image_xml(rId,ew,eh,pic_counter))
            pic_counter+=1

    def fill_desc_loc(rows, row_offset, page, photo_num):
        di=row_offset+1; li=row_offset+2
        if di<len(rows):
            c1=rows[di].findall(f"{{{W}}}tc")
            if len(c1)>=4:
                pd=page.get("desc")
                set_cell_text(c1[1], pd if pd is not None else desc_text)
                set_cell_text(c1[3], f"{photo_num:02d}")
        if li<len(rows):
            c2=rows[li].findall(f"{{{W}}}tc")
            if c2:
                pl = page.get("loc")
                # 地點：「地點：」前綴永遠14pt（標題不縮），只縮後面的地址
                set_cell_text(c2[0], pl if pl is not None else location_text,
                              keep_prefix="地點：")

    def clear_number(rows, row_offset):
        """沒放東西的空格：清掉範本預設的編號（雙圖範本第二格原本寫死「02」），避免印出錯的編號"""
        di = row_offset + 1
        if di < len(rows):
            c1 = rows[di].findall(f"{{{W}}}tc")
            if len(c1) >= 4:
                set_cell_text(c1[3], "")

    pic_counter  = 1
    total_pages  = len(pages)
    i = 0

    # 每張表（一張紙）有 photos_per_page 個照片格；清單裡每個項目（單張、合併頁、空白頁）
    # 依序各佔一格、各有一個編號，編號 = 起始編號 + 項目順序，不會重複或跳號。
    while i < total_pages:
        chunk     = pages[i:i + photos_per_page]
        photo_num = start_num + i
        new_table = copy.deepcopy(template_table)
        rows      = new_table.findall(f"{{{W}}}tr")
        last      = i + len(chunk)
        pct       = int(last/total_pages*100)
        bar       = "█"*(pct//10)+"░"*(10-pct//10)

        for s, (ri, rh) in enumerate(photo_rows):
            pc = rows[ri].find(f"{{{W}}}tc")
            if s < len(chunk):
                pg = chunk[s]
                if pg.get("type") == "blank":
                    clear_cell_content(pc)
                    etree.SubElement(pc, f"{{{W}}}p")
                else:
                    insert_page_image(pg, pc, rh, i + s)
                fill_desc_loc(rows, ri, pg, photo_num + s)
            else:
                # 最後一張紙沒填滿（例如雙圖範本照片是單數）：照片格留白、編號清空
                clear_cell_content(pc)
                etree.SubElement(pc, f"{{{W}}}p")
                clear_number(rows, ri)

        if len(chunk) == 1:
            pg = chunk[0]
            if pg.get("type") == "blank":
                log_cb(f"⬜ [{bar}]{pct:3d}%  第{i+1}/{total_pages}頁  空白頁  編號{photo_num:02d}")
            else:
                tag = "🔗" if len(pg.get("paths", [])) >= 2 else "✅"
                log_cb(f"{tag} [{bar}]{pct:3d}%  第{i+1}/{total_pages}頁  編號{photo_num:02d}")
        else:
            log_cb(f"✅ [{bar}]{pct:3d}%  第{i+1}-{last}/{total_pages}頁  "
                   f"編號{photo_num:02d}-{photo_num+len(chunk)-1:02d}")
        i = last

        body.append(new_table)
        if i < total_pages:
            pb=etree.SubElement(body,f"{{{W}}}p")
            pb_r=etree.SubElement(pb,f"{{{W}}}r")
            pb_br=etree.SubElement(pb_r,f"{{{W}}}br")
            pb_br.set(f"{{{W}}}type","page")

    if sect_pr is not None: body.append(sect_pr)

    doc_tree.write(str(doc_xml_path),        xml_declaration=True, encoding="UTF-8", standalone=True)
    rels_tree.write(str(rels_xml_path),       xml_declaration=True, encoding="UTF-8", standalone=True)
    ct_tree.write(str(content_types_path),    xml_declaration=True, encoding="UTF-8", standalone=True)

    # 自訂頁首（只有內建模板會傳入 header_text；空字串/None 則維持模板原樣）
    if header_text:
        apply_custom_header(work_dir, header_text, log_cb)

    # 打包成 docx、清理暫存由 process_docx 負責
    return missing


# ─────────────────────────────────────────────────────────────────────
# 裁切視窗
# ─────────────────────────────────────────────────────────────────────

class CropWindow(tk.Toplevel):
    _last_pos = None   # 記住上次視窗位置，跨次開啟沿用（不再每次固定跳回原處）

    def __init__(self, parent, img_path, callback):
        # 先讀圖再開視窗：照片讀不到時直接丟出錯誤，不會留下一個空的視窗
        with Image.open(img_path) as _im:
            orig_img = ImageOps.exif_transpose(_im).convert("RGB")
        super().__init__(parent)
        self.title("✂  裁切 / 旋轉照片")
        self.configure(bg=C["bg"])
        self.resizable(True, True)
        self.callback  = callback
        self.orig_img  = orig_img
        self._rect    = self._start = self._end = None
        self._angle    = 0.0
        # 預覽用小圖：拖角度滑桿時只轉小圖，畫面才不會卡；按確定時才用原圖計算，畫質不變
        self._pv_src   = self.orig_img.copy()
        self._pv_src.thumbnail((1000, 1000), Image.LANCZOS)
        self._pv_ratio = self.orig_img.width / max(1, self._pv_src.width)   # 原圖 ÷ 預覽圖
        self._rotated  = self._pv_src.copy()

        # 頂部標題
        hdr = tk.Frame(self, bg=C["topbar"], pady=8)
        hdr.pack(fill="x")
        tk.Label(hdr, text="✂  裁切照片  ·  先調整角度，再拖拉選取保留區域",
                 fg="white", bg=C["topbar"], font=("",11,"bold")).pack(padx=14)

        # 畫布
        self._update_scale(self._pv_src)
        self.cv = tk.Canvas(self, width=self.disp_w, height=self.disp_h,
                            bg="#e8e8e8", cursor="crosshair", highlightthickness=2,
                            highlightbackground=C["card_border"])
        self.cv.pack(padx=14, pady=(10,4))
        self.cv.bind("<ButtonPress-1>",   self._press)
        self.cv.bind("<B1-Motion>",       self._drag)
        self.cv.bind("<ButtonRelease-1>", self._release)

        # 旋轉滑桿
        rot_row = tk.Frame(self, bg=C["bg"])
        rot_row.pack(fill="x", padx=14, pady=(0,6))
        tk.Label(rot_row, text="🔄 水平角度：",
                 fg=C["text"], bg=C["bg"], font=("",9,"bold")).pack(side="left")
        self.angle_var = tk.DoubleVar(value=0.0)
        self.angle_lbl = tk.Label(rot_row, text="0.0°",
                                  fg=C["btn_green"], bg=C["bg"],
                                  font=("",10,"bold"), width=6)
        self.angle_lbl.pack(side="right")
        tk.Button(rot_row, text="歸零", command=self._reset_angle,
                  bg=C["btn_gray"], fg="white", relief="flat",
                  padx=8, pady=2, font=("",8), cursor="hand2", bd=0).pack(side="right", padx=4)
        self.slider = tk.Scale(rot_row, from_=-45, to=45, orient="horizontal",
                               resolution=0.5, variable=self.angle_var,
                               command=self._on_angle,
                               bg=C["bg"], fg=C["text"],
                               troughcolor=C["btnbar"],
                               highlightthickness=0, bd=0, showvalue=False)
        self.slider.pack(side="left", fill="x", expand=True, padx=8)

        # 按鈕列：直接放四個選項
        btn_row = tk.Frame(self, bg=C["bg"], pady=8)
        btn_row.pack()
        def btn(text, cmd, color):
            tk.Button(btn_row, text=text, command=cmd, bg=color, fg="white",
                      relief="flat", padx=14, pady=7, font=("",9,"bold"),
                      cursor="hand2", bd=0).pack(side="left", padx=4)
        btn("✅ 取代原圖",   lambda: self._do_confirm("replace"),  C["btn_green"])
        btn("➕ 新增為新頁", lambda: self._do_confirm("new_page"), C["btn_blue"])
        btn("↺ 重選框",     self._reset,                          C["btn_brown"])
        btn("✕ 取消",       self.destroy,                         C["btn_gray"])
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        self._redraw()
        # 還原上次視窗位置：你把裁切視窗拖到哪，下次開就開在那，不再固定跳回原處
        if CropWindow._last_pos:
            try: self.geometry("+%d+%d" % CropWindow._last_pos)
            except Exception: pass
        self.bind("<Configure>", self._remember_pos)

    def _remember_pos(self, e):
        if e.widget is self:
            CropWindow._last_pos = (self.winfo_x(), self.winfo_y())

    def _update_scale(self, img):
        w, h = img.size
        scale = min(800/w, 520/h, 1.0)
        self.disp_w = int(w * scale)
        self.disp_h = int(h * scale)
        self.scale  = scale

    def _on_angle(self, val):
        self._angle = float(val)
        self.angle_lbl.config(text=f"{self._angle:.1f}°")
        if self._rect: self.cv.delete(self._rect)
        self._rect = self._start = self._end = None
        self._redraw()

    def _reset_angle(self):
        self.angle_var.set(0.0); self._angle = 0.0
        self.angle_lbl.config(text="0.0°")
        if self._rect: self.cv.delete(self._rect)
        self._rect = self._start = self._end = None
        self._redraw()

    def _redraw(self):
        self._rotated = self._pv_src.rotate(
            -self._angle, expand=True, resample=Image.BICUBIC,
            fillcolor=(255,255,255)) if self._angle != 0 else self._pv_src.copy()
        self._update_scale(self._rotated)
        self.cv.config(width=self.disp_w, height=self.disp_h)
        disp = self._rotated.resize((self.disp_w, self.disp_h), Image.LANCZOS)
        self._tk_img = ImageTk.PhotoImage(disp)
        self.cv.delete("all")
        self.cv.create_image(0, 0, anchor="nw", image=self._tk_img)

    def _clamp(self, x, y):
        """滑鼠拖到畫布外時，座標夾回圖片範圍內（避免裁出黑邊）"""
        return (min(max(0, x), self.disp_w), min(max(0, y), self.disp_h))

    def _press(self, e):
        self._start = self._clamp(e.x, e.y)
        self._end = None
        if self._rect: self.cv.delete(self._rect)
        self._rect = None

    def _drag(self, e):
        if self._start is None: return
        if self._rect: self.cv.delete(self._rect)
        self._end = self._clamp(e.x, e.y)
        self._rect = self.cv.create_rectangle(
            self._start[0], self._start[1], self._end[0], self._end[1],
            outline="#e67e22", width=2, dash=(5,3))

    def _release(self, e):
        if self._rect is None:
            # 只是點一下、沒有拖拉：當作沒選取（只調角度時仍可直接確定）
            self._start = self._end = None
            return
        self._end = self._clamp(e.x, e.y)

    def _reset(self):
        if self._rect: self.cv.delete(self._rect)
        self._rect = self._start = self._end = None
        self._redraw()

    def _do_confirm(self, mode):
        # 計算裁切後圖片
        has_sel = bool(self._start and self._end)
        if not has_sel and self._angle == 0:
            messagebox.showwarning("提示","請先拖拉選取裁切區域或調整角度",parent=self); return
        # 用原圖（不是預覽小圖）旋轉與裁切，輸出畫質不變
        full = self.orig_img.rotate(
            -self._angle, expand=True, resample=Image.BICUBIC,
            fillcolor=(255,255,255)) if self._angle != 0 else self.orig_img
        if not has_sel:
            tmp = new_tmp_path(".jpg")
            full.save(tmp,"JPEG",quality=95)
        else:
            k = self._pv_ratio / self.scale      # 畫面座標 → 原圖座標
            x1=max(0, int(min(self._start[0],self._end[0])*k))
            y1=max(0, int(min(self._start[1],self._end[1])*k))
            x2=min(full.width,  int(max(self._start[0],self._end[0])*k))
            y2=min(full.height, int(max(self._start[1],self._end[1])*k))
            if x2-x1<20 or y2-y1<20:
                messagebox.showwarning("提示","選取區域太小（最小 20×20 像素）",parent=self); return
            tmp = new_tmp_path(".jpg")
            full.crop((x1,y1,x2,y2)).save(tmp,"JPEG",quality=95)
        self.callback(tmp, mode)
        self.destroy()


# ─────────────────────────────────────────────────────────────────────
# 縮圖卡片
# ─────────────────────────────────────────────────────────────────────

class ThumbCard(tk.Frame):
    def __init__(self, master, page, index, app, card_w=400, **kwargs):
        self.page  = page
        self.index = index
        self.app   = app
        self._selected = False

        self._card_w_for_load = card_w
        thumb_w = card_w - 16
        thumb_h = int(thumb_w * 1.5)  # 固定高度
        placeholder = Image.new("RGB", (thumb_w, thumb_h), (220, 225, 210))
        self._photo = ImageTk.PhotoImage(placeholder)
        self._thumb_h = thumb_h

        # 卡片固定總高度：img + 說明+地點+標題+序號 約需 105px
        card_total_h = thumb_h + 105
        super().__init__(master, bd=0, relief="flat", bg=C["card"],
                         width=card_w, height=card_total_h, **kwargs)
        self.pack_propagate(False)  # 鎖定卡片高度，防止 grid 排列錯位

        # 用固定大小的 Frame 包住 img_label，防止縮圖大小不一造成閃爍
        self._img_frame = tk.Frame(self, bg=C["card"],
                                   width=thumb_w, height=thumb_h)
        self._img_frame.pack(pady=(6, 2))
        self._img_frame.pack_propagate(False)  # 鎖定 Frame 大小
        self.img_label = tk.Label(self._img_frame, image=self._photo,
                                  bg=C["card"], anchor="center")
        self.img_label.place(relx=0.5, rely=0.5, anchor="center")

        # 用執行緒池載入縮圖（標示開關在主執行緒先讀好，背景不碰 Tk 變數）
        _load_pool.submit(self._load_preview_bg, self._show_label())

        if page.get("type") == "blank":
            label = f"#{index+1}  ⬜ 空白頁"
        elif len(page.get("paths", [])) == 6:
            label = f"#{index+1}  🌾 6合1"
        elif len(page.get("paths", [])) == 4:
            label = f"#{index+1}  🔲 4合1"
        elif len(page.get("paths", [])) == 2:
            label = f"#{index+1}  🌱 2合1"
        elif page.get("paths"):
            label = f"#{index+1}  {Path(page['paths'][0]).name}"
        else:
            label = f"#{index+1}"
        short = label if len(label) <= 45 else label[:42] + "..."

        self.num_label = tk.Label(self, text="", bg=C["card"])  # 佔位，實際顯示在 info_row

        # 說明輸入框
        self._syncing = False
        # desc=None 表示跟預設同步，初始值填入 app 的預設說明
        _initial_desc = page.get("desc") if page.get("desc") is not None else (app.desc_var.get() if hasattr(app, "desc_var") else "")
        self.desc_var = tk.StringVar(value=_initial_desc)
        self.desc_entry = tk.Entry(self, textvariable=self.desc_var,
                                   bg="#f8faf0", fg=C["text"],
                                   insertbackground="#000000",
                                   relief="solid", bd=1, font=("",8))
        self.desc_entry.pack(fill="x", padx=6, pady=(0,1), ipady=2)
        fix_ime_entry(self.desc_entry)
        self.desc_var.trace_add("write", self._on_desc_change)
        self.desc_entry.bind("<FocusIn>", lambda e: self.app.select_card(self))

        # 地點輸入框
        _initial_loc = page.get("loc") if page.get("loc") is not None else (app.loc_var.get() if hasattr(app, "loc_var") else "")
        self.loc_var2 = tk.StringVar(value=_initial_loc)
        self.loc_entry = tk.Entry(self, textvariable=self.loc_var2,
                                  bg="#f8faf0", fg=C["text"],
                                  insertbackground="#000000",
                                  relief="solid", bd=1, font=("",8))
        self.loc_entry.pack(fill="x", padx=6, pady=(0,2), ipady=1)
        fix_ime_entry(self.loc_entry)
        self.loc_var2.trace_add("write", self._on_loc_change)
        self.loc_entry.bind("<FocusIn>", lambda e: self.app.select_card(self))

        # 排序號和標題放同一列
        info_row = tk.Frame(self, bg=C["card"])
        info_row.pack(fill="x", padx=6, pady=(0,4))

        self.num_label2 = tk.Label(info_row, text=short,
                                   fg=C["text2"], bg=C["card"],
                                   font=("",9,"bold"), anchor="w")
        self.num_label2.pack(side="left", fill="x", expand=True)

        # 排序號輸入框（預設顯示目前頁碼）
        default_sort = page.get("sort_key","") or str(index+1)
        self.sort_var = tk.StringVar(value=default_sort)
        if not page.get("sort_key",""):
            page["sort_key"] = str(index+1)
        # 允許任意字元的驗證器（確保小數點可輸入）
        vcmd = (info_row.register(lambda s: True), '%P')
        sort_entry = tk.Entry(info_row, textvariable=self.sort_var,
                              bg="#e8f0d8", fg=C["btn_green"],
                              relief="solid", bd=1,
                              font=("",9,"bold"), width=6,
                              justify="center",
                              insertbackground=C["btn_green"],
                              validate="key",
                              validatecommand=vcmd)
        sort_entry.pack(side="right", padx=(4,0), ipady=1)
        tk.Label(info_row, text="序:", fg=C["subtext"], bg=C["card"],
                 font=("",8)).pack(side="right")
        sort_entry.bind("<FocusOut>", lambda e: self._on_sort_change())
        sort_entry.bind("<Return>",   lambda e: self._on_sort_change())
        sort_entry.bind("<FocusIn>",  lambda e: self.app.select_card(self))

        fix_ime_entry(sort_entry)

        for w in (self, self.img_label, self.num_label, self.num_label2,
                  self._img_frame, info_row):
            w.bind("<Button-1>", self._on_click)

    def _show_label(self):
        """合併頁縮圖要不要畫 a/b/c 標示（只在主執行緒呼叫）"""
        try:
            return bool(self.app.label_merged_var.get())
        except Exception:
            return False

    def _make_preview(self, max_w, card_w=None, show_label=False):
        if card_w is None: card_w = max_w
        try:
            if self.page.get("type") == "blank":
                h = max_w * 3 // 4
                img = Image.new("RGB", (max_w, h), (240, 245, 225))
                draw = ImageDraw.Draw(img)
                draw.rectangle([8, 8, max_w-8, h-8], outline=(160, 190, 120), width=2)
                return img

            paths  = self.page.get("paths", [])
            layout = self.page.get("layout", "tb")
            max_h  = int((card_w or max_w) * 1.5)  # 允許直式照片更高

            def fit(img, mw, mh):
                r = min(mw/img.width, mh/img.height)
                return img.resize((int(img.width*r), int(img.height*r)), Image.LANCZOS)

            def draw_cell_label(draw, ox, oy, idx, cell_w):
                """在格子左上角畫小標示"""
                if not show_label or idx >= len(LABEL_CHARS): return
                label = LABEL_CHARS[idx]
                pad    = 2
                margin = 3
                try:
                    bb = draw.textbbox((0, 0), label)
                except Exception:
                    bb = (0, 0, 8, 10)
                rect_x2 = ox + margin + (bb[2] - bb[0]) + pad * 2
                rect_y2 = oy + margin + bb[3] + pad
                draw.rectangle([ox + margin, oy + margin, rect_x2, rect_y2],
                                fill=(20, 20, 20))
                draw.text((ox + margin + pad - bb[0], oy + margin + pad - bb[1]),
                          label, fill=(255, 255, 255))

            if len(paths) == 6:
                # 3x2 網格預覽
                C6, R6, gap = 3, 2, 3
                cw = (max_w - gap*(C6-1)) // C6
                ch = cw * 4 // 3
                combined = Image.new("RGB", (max_w, ch*R6+gap*(R6-1)), (240,242,235))
                draw = ImageDraw.Draw(combined)
                for idx, path in enumerate(paths):
                    try: im = fit(get_thumb(path,cw,ch), cw, ch)
                    except: im = Image.new("RGB",(cw,ch),(200,200,200))
                    col=idx%C6; row=idx//C6
                    px=col*(cw+gap)+(cw-im.width)//2
                    py=row*(ch+gap)+(ch-im.height)//2
                    combined.paste(im,(px, py))
                    draw_cell_label(draw, col*(cw+gap), row*(ch+gap), idx, cw)
                for ci in range(1,C6):
                    x=ci*(cw+gap)-1
                    draw.line([(x,0),(x,ch*R6+gap)],fill=(230,126,34),width=2)
                draw.line([(0,ch+gap//2),(max_w,ch+gap//2)],fill=(230,126,34),width=2)
                return combined

            elif len(paths) == 4:
                # 2x2 網格預覽
                hw=max_w//2; hh=max_h//2
                combined=Image.new("RGB",(max_w,max_h),(235,240,225))
                draw=ImageDraw.Draw(combined)
                for idx,path in enumerate(paths):
                    try: im=fit(get_thumb(path,hw,hh),hw-2,hh-2)
                    except: im=Image.new("RGB",(hw,hh),(200,200,200))
                    col=idx%2; row=idx//2
                    ox=(hw-im.width)//2; oy=(hh-im.height)//2
                    combined.paste(im,(col*hw+ox,row*hh+oy))
                    draw_cell_label(draw, col*hw, row*hh, idx, hw)
                draw.line([(max_w//2,0),(max_w//2,max_h)],fill=(230,126,34),width=2)
                draw.line([(0,max_h//2),(max_w,max_h//2)],fill=(230,126,34),width=2)
                return combined

            elif len(paths) == 2 and layout == "lr":
                # 左右並排
                hw=max_w//2
                il=fit(get_thumb(paths[0],hw,max_h),hw-2,max_h)
                ir=fit(get_thumb(paths[1],hw,max_h),hw-2,max_h)
                h=max(il.height,ir.height)
                combined=Image.new("RGB",(max_w,h),(255,255,255))
                combined.paste(il,((hw-il.width)//2,(h-il.height)//2))
                combined.paste(ir,(hw+(hw-ir.width)//2,(h-ir.height)//2))
                draw=ImageDraw.Draw(combined)
                draw_cell_label(draw, 0, 0, 0, hw)
                draw_cell_label(draw, hw, 0, 1, hw)
                draw.line([(hw,0),(hw,h)],fill=(230,126,34),width=2)
                return combined

            elif len(paths) == 2:
                # 上下排列
                it=fit(get_thumb(paths[0],max_w,max_h//2),max_w,max_h//2)
                ib=fit(get_thumb(paths[1],max_w,max_h//2),max_w,max_h//2)
                combined=Image.new("RGB",(max_w,it.height+ib.height),(255,255,255))
                combined.paste(it,((max_w-it.width)//2,0))
                draw=ImageDraw.Draw(combined)
                draw_cell_label(draw, 0, 0, 0, max_w)
                draw.line([(0,it.height),(max_w,it.height)],fill=(230,126,34),width=2)
                combined.paste(ib,((max_w-ib.width)//2,it.height))
                draw_cell_label(draw, 0, it.height, 1, max_w)
                return combined

            else:
                return fit(get_thumb(paths[0], max_w*2, max_h*2), max_w, max_h)

        except Exception:
            return Image.new("RGB", (max_w, max_w*3//4), (220,230,200))

    def set_selected(self, val):
        self._selected = val
        color = C["card_sel"] if val else C["card"]
        self.config(bg=color, highlightbackground="#2383e2" if val else C["card_border"],
                    highlightthickness=2 if val else 1)
        self.img_label.config(bg=color)
        self.num_label.config(bg=color)
        if hasattr(self, "num_label2"): self.num_label2.config(bg=color)
        if hasattr(self, "loc_entry"): self.loc_entry.config(bg="#f0f8e8" if not val else "#d4edba")
        for child in self.winfo_children():
            if isinstance(child, tk.Frame): child.config(bg=color)

    def _load_preview_bg(self, show_label=False):
        """背景執行緒載入縮圖（只做 PIL 影像處理），完成後交給主執行緒更新畫面"""
        if getattr(self.app, "_closed", False):
            return   # 視窗已關就別再做白工
        try:
            card_w  = self._card_w_for_load
            thumb_w = card_w - 16
            thumb_h = self._thumb_h  # 固定高度（初始化時設定）
            preview = self._make_preview(thumb_w, card_w, show_label)

            # 強制放入固定尺寸畫布（置中，等比縮放）
            # 這確保所有卡片（單圖、合併圖）高度完全一致，不閃爍不錯位
            r = min(thumb_w / max(preview.width, 1),
                    thumb_h / max(preview.height, 1))
            nw = max(1, int(preview.width  * r))
            nh = max(1, int(preview.height * r))
            resized  = preview.resize((nw, nh), Image.LANCZOS)
            canvas   = Image.new("RGB", (thumb_w, thumb_h), (220, 225, 210))
            ox = (thumb_w - nw) // 2
            oy = (thumb_h - nh) // 2
            canvas.paste(resized, (ox, oy))

            def update():
                # Tk 圖片物件一定要在主執行緒建立／釋放，背景建立會偶發當掉
                try:
                    if not self.winfo_exists(): return
                    self._photo = ImageTk.PhotoImage(canvas)
                    self.img_label.config(image=self._photo)
                except Exception:
                    pass
            ui_call(update)
        except Exception:
            pass

    def update_index(self, idx):
        """就地更新卡片顯示的序號與標題（差分重建重用卡片時用），不重載圖片"""
        self.index = idx
        page = self.page
        n = len(page.get("paths", []))
        if page.get("type") == "blank":
            label = f"#{idx+1}  ⬜ 空白頁"
        elif n == 6: label = f"#{idx+1}  🌾 6合1"
        elif n == 4: label = f"#{idx+1}  🔲 4合1"
        elif n == 2: label = f"#{idx+1}  🌱 2合1"
        elif page.get("paths"): label = f"#{idx+1}  {Path(page['paths'][0]).name}"
        else: label = f"#{idx+1}"
        short = label if len(label) <= 45 else label[:42] + "..."
        if hasattr(self, "num_label2"):
            self.num_label2.config(text=short)

    def reload_preview(self):
        """圖片內容變了（旋轉/翻轉/裁切後）就地重載縮圖，不重建整張卡片"""
        try:
            _load_pool.submit(self._load_preview_bg, self._show_label())
        except Exception:
            pass

    def _on_desc_change(self, *args):
        if self._syncing: return
        val = self.desc_var.get().strip()
        default = self.app.desc_var.get().strip()
        self.page["desc"] = None if val == default else self.desc_var.get()

    def sync_desc(self, default_text):
        """從右側說明同步（只有 desc==None 的才同步）"""
        if self.page.get("desc") is None:
            self._syncing = True
            self.desc_var.set(default_text)
            self._syncing = False

    def _on_loc_change(self, *args):
        if self._syncing: return
        val = self.loc_var2.get().strip()
        default = self.app.loc_var.get().strip() if hasattr(self.app, "loc_var") else ""
        self.page["loc"] = None if val == default else self.loc_var2.get()

    def sync_loc(self, default_text):
        """從右側地點同步（只有 loc==None 的才同步）"""
        if self.page.get("loc") is None:
            self._syncing = True
            self.loc_var2.set(default_text)
            self._syncing = False

    def _on_sort_change(self, *args):
        try:
            self.page["sort_key"] = self.sort_var.get()  # 不 strip，保留輸入中狀態
        except Exception:
            pass

    def _on_click(self, e):
        ctrl_held = (e.state & 0x8) != 0 if IS_MAC else (e.state & 0x4) != 0
        self.app.select_card(self, ctrl=ctrl_held)


# ─────────────────────────────────────────────────────────────────────
# 主視窗
# ─────────────────────────────────────────────────────────────────────

class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"照片黏貼表自動填入工具 v{VERSION}  ·  By Kiki")
        self.root.configure(bg=C["bg"])
        self.root.minsize(900, 620)

        self._closed        = False
        self.pages          = []
        self.cards          = []
        self._selected      = None
        self._selected_multi = []
        self._canvas_w      = 800
        self._resize_after  = None
        self.template_path  = ""
        self.template_is_bundled = False   # 是否使用內建模板（決定頁首欄可否編輯）
        self._picker_open    = False       # 模板選擇器是否開著（更新提示要避開它）
        self._pending_update = None        # 待提示的新版本 (latest, exe_url, notes)
        self._history       = []   # undo stack (最多20步)
        self._redo_stack    = []   # redo stack
        self._rebuilding    = False
        self._rebuild_timer = None
        self._rebuild_pending = False      # 分批重建進行中又收到重建請求時，結束後補跑
        self._producing     = False        # 產生 Word 中（開始製作/儲存），避免重複執行
        self._normalizing   = 0            # 背景自動轉正進行中的批次數

        self._build_ui()

        # 主執行緒定時處理背景排進來的畫面更新（記錄、縮圖、完成提示…）
        self.root.after(30, self._pump_ui)
        # 背景清掉以前當機殘留的暫存照片資料夾
        threading.Thread(target=cleanup_stale_session_tmps, daemon=True).start()

        # 視窗關閉時清理執行緒池
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        # 啟動後在背景檢查更新（發現新版先存著，等模板選擇器關掉再提示，避免被 modal 蓋住）
        # on_status 只寫進記錄區、不跳視窗，啟動時不打擾，但留下 DEBUG 軌跡
        check_for_update(self.root, self._on_update_found,
                         lambda k, d: self._on_update_status(k, d, popup=False))

        # 啟動後自動載入內建模板（100ms 後，確保 UI 已繪製完成）
        self.root.after(100, self._auto_load_template)

        # 視窗大小改變時重建縮圖
        self.root.bind("<Configure>", self._on_window_resize)
        self.root.bind_all("<MouseWheel>", self._on_global_scroll)
        self.root.bind_all("<Control-z>", self.undo)
        self.root.bind_all("<Control-y>", self.redo)
        self.root.bind_all("<Control-a>", self.select_all)
        self.root.bind_all("<Control-A>", self.select_all)

        # DEBUG：啟動時在記錄區明確標出目前版本，方便確認更新後真的換版成功
        self.root.after(150, lambda: self.log(f"━━━ 照片黏貼工具 v{VERSION} 已啟動 ━━━"))

    def _build_ui(self):
        # ── 頂部標題列 ──
        top = tk.Frame(self.root, bg=C["topbar"])
        top.pack(fill="x")

        tk.Label(top, text="  照片黏貼工具",
                 fg="#ffffff", bg=C["topbar"],
                 font=("", 12, "bold")).pack(side="left", padx=16, pady=10)

        def tb(text, cmd, color, fg="white"):
            tk.Button(top, text=text, command=cmd, bg=color, fg=fg,
                      relief="flat", padx=14, pady=6,
                      font=("", 9, "bold"), cursor="hand2", bd=0,
                      activebackground=color, activeforeground=fg).pack(
                      side="right", padx=3, pady=8)

        tb("▶  開始製作",  self.run,            "#2383e2")
        tb("💾  儲存",     self.save_project,   "#2f2f2f")
        tb("📥  匯入",     self.load_project,   "#2f2f2f")
        tb("📂  模板",     self.open_template_picker, "#2f2f2f")
        tb("🔄  檢查更新", self.check_update_now,     "#2f2f2f")

        # 分隔線
        tk.Frame(top, bg="#333333", width=1).pack(side="right", fill="y", pady=8, padx=4)

        self.template_lbl = tk.Label(top, text="未選擇模板",
                                     fg="#888888", bg=C["topbar"], font=("", 8))
        self.template_lbl.pack(side="right", padx=8)

        # ── 主體 ──
        main = tk.Frame(self.root, bg=C["bg"])
        main.pack(fill="both", expand=True)

        # ── 左側 ──
        left = tk.Frame(main, bg=C["bg"])
        left.pack(side="left", fill="both", expand=True)

        # ── 工具列（統一一條，分組用間距） ──
        toolbar = tk.Frame(left, bg=C["btnbar"], pady=0)
        toolbar.pack(fill="x")

        def vsep(row):
            tk.Frame(row, bg=C["sep"], width=1).pack(side="left", fill="y", pady=6, padx=5)

        def bb(text, cmd, color="#37352f", row=toolbar):
            tk.Button(row, text=text, command=cmd,
                      bg=color, fg="white", relief="flat",
                      padx=10, pady=5, font=("", 9),
                      cursor="hand2", bd=0,
                      activebackground=color, activeforeground="white"
                      ).pack(side="left", padx=2, pady=6)

        # 群組①：新增
        bb("＋ 新增",   self.add_photos,      "#2383e2")
        bb("📌 插入",   self.insert_photos,   "#1a6fc4")
        bb("空白頁",    self.add_blank,       "#9b9a97")
        vsep(toolbar)
        # 群組②：排列
        bb("← 左移",   self.move_left,       "#37352f")
        bb("→ 右移",   self.move_right,      "#37352f")
        bb("⇅ 顛倒",   self.reverse_order,   "#37352f")
        bb("🔄 重新整理", self.sort_by_key,    "#37352f")
        vsep(toolbar)
        # 群組③：合併
        bb("🔗 合併",   self.merge_selected,  "#9065b0")
        bb("✂ 拆開",   self.unmerge_selected,"#6d4c9e")
        vsep(toolbar)
        # 群組④：刪除
        bb("✕ 移除",   self.remove_selected, "#e03e3e")
        bb("清除全部",  self.clear_all,       "#9b9a97")
        vsep(toolbar)
        # 群組⑤：歷史
        bb("↩ 上一步", self.undo,            "#37352f")
        bb("↪ 下一步", self.redo,            "#37352f")

        # ── 圖片編輯列 ──
        sec2 = tk.Frame(left, bg=C["editbar"])
        sec2.pack(fill="x")

        def eb(text, cmd):
            tk.Button(sec2, text=text, command=cmd,
                      bg=C["editbar"], fg=C["text"], relief="flat",
                      padx=10, pady=4, font=("", 9),
                      cursor="hand2", bd=0,
                      activebackground=C["sep"]).pack(side="left", padx=1, pady=4)

        tk.Label(sec2, text="圖片編輯：", fg=C["subtext"],
                 bg=C["editbar"], font=("", 8)).pack(side="left", padx=(10, 0), pady=4)
        eb("↺ 左轉",   self.rotate_left)
        eb("↻ 右轉",   self.rotate_right)
        eb("↔ 橫翻",   self.flip_h)
        eb("↕ 縱翻",   self.flip_v)
        eb("✂ 裁切",   self.open_crop)

        hint_row = tk.Frame(left, bg=C["bg"])
        hint_row.pack(fill="x", padx=10, pady=(4,2))
        tk.Label(hint_row,
                 text="點選卡片後操作　Ctrl + 點選可多選",
                 fg=C["subtext"], bg=C["bg"], font=("", 8)).pack(side="left")
        self.page_count_lbl = tk.Label(hint_row, text="共 0 頁",
                 fg=C["btn_green"], bg=C["bg"], font=("", 8, "bold"))
        self.page_count_lbl.pack(side="right", padx=8)

        # 縮圖畫布
        canvas_frame = tk.Frame(left, bg=C["bg"])
        canvas_frame.pack(fill="both", expand=True, padx=6, pady=4)

        self.canvas = tk.Canvas(canvas_frame, bg=C["bg2"], highlightthickness=0)
        vscroll = tk.Scrollbar(canvas_frame, orient="vertical", command=self.canvas.yview)
        self.canvas.config(yscrollcommand=vscroll.set)
        vscroll.pack(side="right", fill="y")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(
            int(-1*(e.delta/120)), "units"))

        self.thumb_frame = tk.Frame(self.canvas, bg=C["bg2"])
        self.canvas_win  = self.canvas.create_window((0,0), window=self.thumb_frame, anchor="nw")
        self.thumb_frame.bind("<Configure>", lambda e: self.canvas.config(
            scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", self._on_canvas_configure)


        # ── 右側設定 ──
        right = tk.Frame(main, bg=C["bg3"], width=275)
        right.pack(side="right", fill="y")
        right.pack_propagate(False)

        def sep():
            tk.Frame(right, bg=C["sep"], height=1).pack(fill="x", padx=12, pady=6)

        def lbl(t):
            tk.Label(right, text=t, fg=C["subtext"], bg=C["bg3"],
                     anchor="w", font=("", 8, "bold")).pack(fill="x", padx=14, pady=(8,2))

        def ent(var, h=5):
            e = tk.Entry(right, textvariable=var, bg=C["entry_bg"], fg=C["text"],
                         insertbackground="#000000", relief="flat",
                         font=("", 10), bd=0)
            e.pack(fill="x", padx=14, ipady=h)
            fix_ime_entry(e)
            return e

        tk.Label(right, text="設定", fg=C["text"], bg=C["bg3"],
                 font=("", 10, "bold")).pack(pady=(14, 4), padx=14, anchor="w")
        sep()

        lbl("📑  頁首標題（整行）")
        _saved_header = load_config().get("last_header", DEFAULT_HEADER)
        self.header_var = tk.StringVar(value=_saved_header)
        self.header_var.trace_add("write", self._on_header_change)
        self.header_entry = ent(self.header_var)
        self.header_hint = tk.Label(right, text="",
                 fg=C["subtext"], bg=C["bg3"], font=("", 7))
        self.header_hint.pack(anchor="w", padx=16, pady=(0, 2))
        # 初始先停用，等選到內建模板再開啟（_set_template / load_project 會更新）
        self._update_header_field_state()
        sep()

        lbl("📝  說明文字（共用預設）")
        self.desc_var = tk.StringVar(value="說明文字請填寫。")
        self.desc_var.trace_add("write", self._on_default_desc_change)
        ent(self.desc_var)
        self.sync_desc_lbl = tk.Label(right, text="",
                 fg=C["subtext"], bg=C["bg3"], font=("",7))
        self.sync_desc_lbl.pack(anchor="w", padx=16, pady=(0,2))

        lbl("地點")
        _saved_loc = load_config().get("last_location", DEFAULT_LOCATION)
        self.loc_var = tk.StringVar(value=_saved_loc)
        self.loc_var.trace_add("write", self._on_default_loc_change)
        ent(self.loc_var)
        self.sync_loc_lbl = tk.Label(right, text="",
                 fg=C["subtext"], bg=C["bg3"], font=("",7))
        self.sync_loc_lbl.pack(anchor="w", padx=16, pady=(0,2))

        sep()
        lbl("起始照片編號")
        self.start_var = tk.IntVar(value=1)
        tk.Spinbox(right, from_=1, to=999, textvariable=self.start_var,
                   bg=C["entry_bg"], fg=C["text"], buttonbackground="#3a3f5c",
                   relief="flat", font=("", 10)).pack(fill="x", padx=14, ipady=4)

        sep()
        lbl("📁  輸出路徑")
        self.output_var = tk.StringVar(value="output_照片黏貼.docx")
        frm_out = tk.Frame(right, bg=C["entry_bd"], bd=1)
        frm_out.pack(fill="x", padx=14, pady=1)
        tk.Entry(frm_out, textvariable=self.output_var,
                 bg=C["entry_bg"], fg=C["text"],
                 insertbackground=C["text"], relief="flat",
                 font=("",9), bd=4).pack(fill="x", ipady=4)

        btn_row_out = tk.Frame(right, bg=C["right_bg"])
        btn_row_out.pack(fill="x", padx=14, pady=2)
        tk.Button(btn_row_out, text="📁 瀏覽",
                  command=self.pick_output,
                  bg=C["btn_gray"], fg="white", relief="flat",
                  font=("",8), cursor="hand2", bd=0).pack(
                  side="left", padx=(0,4), ipady=2, ipadx=6)
        tk.Label(btn_row_out, text="可直接修改路徑中的檔名",
                 fg=C["subtext"], bg=C["right_bg"], font=("",7)).pack(
                 side="left")

        # 完成後開啟 Word
        self.open_after_var = tk.BooleanVar(value=True)
        tk.Checkbutton(right, text="完成後自動開啟 Word",
                       variable=self.open_after_var,
                       bg=C["right_bg"], fg=C["text"],
                       selectcolor=C["entry_bg"],
                       activebackground=C["right_bg"],
                       font=("",8), cursor="hand2").pack(
                       anchor="w", padx=14, pady=(2,0))

        # 合併照片自動加標示
        self.label_merged_var = tk.BooleanVar(value=True)
        self.label_merged_var.trace_add("write", lambda *_: self._on_label_merged_toggle())
        tk.Checkbutton(right, text="合併照片自動加標示 (a / b / c…)",
                       variable=self.label_merged_var,
                       bg=C["right_bg"], fg=C["text"],
                       selectcolor=C["entry_bg"],
                       activebackground=C["right_bg"],
                       font=("",8), cursor="hand2").pack(
                       anchor="w", padx=14, pady=(0,2))

        sep()
        lbl("執行記錄")
        self.log_text = tk.Text(right, bg=C["log_bg"], fg=C["log_fg"],
                                font=("Consolas", 8), state="disabled",
                                relief="flat", bd=0, padx=8, pady=6)
        self.log_text.pack(fill="both", expand=True, padx=10, pady=(0,10))

    # ── 版面事件 ──
    def _on_default_desc_change(self, *args):
        """右側說明改變時，同步所有未自訂的縮圖說明欄"""
        default = self.desc_var.get().strip()
        count = sum(1 for c in self.cards if c.page.get("desc") is None)
        if hasattr(self, "sync_desc_lbl"):
            self.sync_desc_lbl.config(
                text=f"將同步至 {count} 頁" if count > 0 else "")
        for card in self.cards:
            card.sync_desc(default)

    def _on_label_merged_toggle(self):
        """切換「合併照片自動加標示」：只需就地重載合併頁縮圖（單張頁沒有標示，不用動）"""
        merged_ids = {id(c.page) for c in self.cards if len(c.page.get("paths", [])) >= 2}
        self._refresh_changed_previews(merged_ids)

    def _on_header_change(self, *args):
        """頁首改變時記憶設定（下次開程式沿用）"""
        save_config({"last_header": self.header_var.get().strip()})

    def _update_header_field_state(self):
        """頁首欄只在使用內建模板時可編輯；自訂上傳的模板則反白停用，
        避免改了頁首卻因模板結構不同而套不上或出錯。"""
        if not hasattr(self, "header_entry"):
            return
        if getattr(self, "template_is_bundled", False):
            self.header_entry.config(state="normal")
            self.header_hint.config(text="")
        else:
            self.header_entry.config(state="disabled")
            self.header_hint.config(text="（自訂模板無法編輯頁首，僅內建模板可改）")

    def _on_default_loc_change(self, *args):
        """右側地點改變時，同步所有未自訂的縮圖地點欄，並記憶設定"""
        default = self.loc_var.get().strip()
        save_config({"last_location": default})
        count = sum(1 for c in self.cards if c.page.get("loc") is None)
        if hasattr(self, "sync_loc_lbl"):
            self.sync_loc_lbl.config(
                text=f"將同步至 {count} 頁" if count > 0 else "")
        for card in self.cards:
            if hasattr(card, "sync_loc"):
                card.sync_loc(default)

    def _on_global_scroll(self, e):
        try:
            cx=self.canvas.winfo_rootx(); cy=self.canvas.winfo_rooty()
            cw=self.canvas.winfo_width(); ch=self.canvas.winfo_height()
            if cx<=e.x_root<=cx+cw and cy<=e.y_root<=cy+ch:
                self.canvas.yview_scroll(int(-1*(e.delta/120)),"units")
        except: pass

    def _on_canvas_configure(self, e):
        self.canvas.itemconfig(self.canvas_win, width=e.width)
        if self._rebuilding: return  # 重建中不觸發
        new_w = e.width
        if new_w > 1 and abs(new_w - self._canvas_w) > 20:
            self._canvas_w = new_w
            self._schedule_rebuild(300)

    def _on_window_resize(self, e):
        if e.widget != self.root: return
        if self._rebuilding: return  # 重建中不觸發
        if self._resize_after: self.root.after_cancel(self._resize_after)
        self._resize_after = self.root.after(300, self._schedule_rebuild)

    # ── 模板 / 輸出 ──
    def _on_update_found(self, latest, exe_url, notes=""):
        """背景查到新版：模板選擇器開著就先存著，等選完再提示，避免被 modal 蓋住"""
        self._pending_update = (latest, exe_url, notes)
        if not self._picker_open:
            self._show_pending_update()

    def _show_pending_update(self):
        """若有待提示的新版本，現在跳出更新提示（含這次的新增功能說明）"""
        if self._pending_update:
            latest, exe_url, notes = self._pending_update
            self._pending_update = None
            _prompt_update(latest, exe_url, notes)

    def check_update_now(self):
        """手動檢查更新（DEBUG 用）：會把結果——含失敗原因——顯示出來"""
        self.log(f"🔄 正在檢查更新…（目前 v{VERSION}）")
        check_for_update(self.root, self._on_update_found,
                         lambda k, d: self._on_update_status(k, d, popup=True))

    def _on_update_status(self, kind, detail, popup=False):
        """更新檢查結果回報：一律寫進記錄區；popup=True 時再跳視窗（手動檢查用）。
        kind=='newer' 由 _on_update_found 負責跳下載提示，這裡不重複跳窗。"""
        self.log(f"🔄 {detail}")
        if not popup:
            return
        if kind == "error":
            messagebox.showwarning("檢查更新", detail, parent=self.root)
        elif kind == "latest":
            messagebox.showinfo("檢查更新", detail, parent=self.root)

    def _auto_load_template(self):
        """啟動時顯示模板選擇器"""
        bundled = get_bundled_templates()
        if bundled:
            self._show_template_picker(bundled)

    def _set_template(self, path, display_name, config_key):
        """設定模板路徑並記憶"""
        self.template_path = path
        self.template_lbl.config(text=f"📄 {display_name}", fg="white")
        save_config({"template": config_key})
        # config_key 以 "bundled:" 開頭代表內建模板
        self.template_is_bundled = config_key.startswith("bundled:")
        self._update_header_field_state()

    def open_template_picker(self):
        """頂列「模板」按鈕 → 顯示選擇器"""
        bundled = get_bundled_templates()
        self._show_template_picker(bundled)

    def _show_template_picker(self, bundled):
        """顯示模板選擇視窗（啟動時 & 按模板按鈕時共用）"""
        dlg = tk.Toplevel(self.root)
        dlg.title("選擇模板")
        dlg.configure(bg=C["bg"])
        dlg.resizable(False, False)
        dlg.grab_set()
        self._picker_open = True

        def close_picker():
            """關閉選擇器並解除 grab；選完後若有待提示的更新就跳出來"""
            self._picker_open = False
            try: dlg.destroy()
            except Exception: pass
            self.root.after(50, self._show_pending_update)
        dlg.protocol("WM_DELETE_WINDOW", close_picker)

        tk.Label(dlg, text="選擇模板",
                 fg=C["text"], bg=C["bg"],
                 font=("", 12, "bold")).pack(pady=(20, 4), padx=24)

        # 顯示目前使用的模板
        cur = Path(self.template_path).name if self.template_path else "尚未選擇"
        tk.Label(dlg, text=f"目前：{cur}",
                 fg=C["subtext"], bg=C["bg"],
                 font=("", 8)).pack(pady=(0, 12))

        btn_frame = tk.Frame(dlg, bg=C["bg"])
        btn_frame.pack(pady=4, padx=24)

        labels = {"照片黏貼A4大圖範本.docx":  "A4 大圖\n（每頁 1 張）",
                  "照片黏貼一頁雙圖範本.docx": "一頁雙圖\n（每頁 2 張）"}

        for bname, bpath in bundled:
            display = labels.get(bname, bname.replace(".docx", ""))
            # 目前使用中的模板加底色區分
            is_current = self.template_path == str(bpath)
            bg_color = C["btn_blue"] if is_current else C["btn_green"]
            mark = " ✓" if is_current else ""
            def pick(p=str(bpath), n=bname):
                self._set_template(p, n, f"bundled:{n}")
                close_picker()
            tk.Button(btn_frame, text=f"📄 {display}{mark}",
                      command=pick,
                      bg=bg_color, fg="white", relief="flat",
                      padx=20, pady=14, font=("", 10, "bold"),
                      cursor="hand2", bd=0, wraplength=160,
                      justify="center").pack(side="left", padx=8)

        def pick_other():
            self._picker_open = False
            try: dlg.destroy()
            except Exception: pass
            self.pick_template()
            self.root.after(50, self._show_pending_update)
        tk.Button(dlg, text="📂 選擇其他檔案…",
                  command=pick_other,
                  bg=C["btn_gray"], fg="white", relief="flat",
                  padx=12, pady=6, font=("", 9),
                  cursor="hand2", bd=0).pack(pady=(8, 18))

    def pick_template(self):
        p = filedialog.askopenfilename(title="選擇模板 DOCX",
            filetypes=[("Word 文件","*.docx"),("所有檔案","*.*")])
        if p:
            self._set_template(p, Path(p).name, p)
            # 只有在輸出路徑還是預設值時才自動更新，避免覆蓋使用者已設定的路徑
            current = self.output_var.get().strip()
            is_default = (not current or
                          current == "output_照片黏貼.docx" or
                          Path(current).name == "output_照片黏貼.docx")
            if is_default:
                self.output_var.set(str(Path(p).parent / "output_照片黏貼.docx"))

    def pick_output(self):
        p = filedialog.asksaveasfilename(title="輸出另存為",
            defaultextension=".docx", filetypes=[("Word 文件","*.docx")])
        if p: self.output_var.set(p)

    # ── 頁面管理 ──
    def add_photos(self):
        """新增照片：選檔案或整個資料夾"""
        dlg = tk.Toplevel(self.root)
        dlg.title("新增照片")
        dlg.configure(bg=C["bg"])
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.focus_force()

        tk.Label(dlg, text="請選擇新增方式",
                 fg=C["text"], bg=C["bg"],
                 font=("",11,"bold")).pack(pady=(20,8), padx=24)

        btn_frame = tk.Frame(dlg, bg=C["bg"])
        btn_frame.pack(pady=4, padx=24)
        result = [None]

        def pick_files():
            result[0] = "files"; dlg.destroy()

        def pick_folder():
            result[0] = "folder"; dlg.destroy()

        tk.Button(btn_frame, text="🖼  選擇照片檔案\n（可多選）",
                  command=pick_files,
                  bg=C["btn_blue"], fg="white", relief="flat",
                  padx=20, pady=14, font=("",10,"bold"),
                  cursor="hand2", bd=0, wraplength=160,
                  justify="center").pack(side="left", padx=8)

        tk.Button(btn_frame, text="📁  選擇資料夾\n（匯入全部照片）",
                  command=pick_folder,
                  bg=C["btn_green"], fg="white", relief="flat",
                  padx=20, pady=14, font=("",10,"bold"),
                  cursor="hand2", bd=0, wraplength=160,
                  justify="center").pack(side="left", padx=8)

        tk.Button(dlg, text="✕ 取消",
                  command=dlg.destroy,
                  bg=C["btn_gray"], fg="white", relief="flat",
                  padx=12, pady=6, font=("",9),
                  cursor="hand2", bd=0).pack(pady=(8,16))

        dlg.wait_window()
        if result[0] is None: return

        if result[0] == "files":
            paths = filedialog.askopenfilenames(
                title="選擇照片（可複選）",
                filetypes=IMPORT_FILETYPES)
            if not paths: return
            final_paths = list(paths)
        else:
            folder = filedialog.askdirectory(title="選擇照片資料夾")
            if not folder: return
            try:
                names = os.listdir(folder)
            except Exception as e:
                messagebox.showerror("錯誤", f"無法讀取資料夾：{e}"); return
            # 自然排序：IMG_2 排在 IMG_10 前面，和檔案總管看到的順序一致
            final_paths = [str(Path(folder)/f) for f in sorted(names, key=natural_key)
                           if Path(f).suffix.lower() in IMPORT_EXTS
                           and (Path(folder)/f).is_file()]
            if not final_paths:
                messagebox.showinfo("提示", "資料夾內找不到照片"); return

        self._save_history()   # 真的有選到照片才記復原點（取消不會多一步）
        new_pages = []
        for p in final_paths:
            pg = {"type":"photo","paths":[p],"orig_path":p,"desc":None,"loc":None,"sort_key":""}
            self.pages.append(pg); new_pages.append(pg)
        self._schedule_rebuild()
        self.log(f"＋ 已新增 {len(final_paths)} 張照片（加在最後）")
        self._normalize_orientation_async(new_pages)

    def insert_photos(self):
        """插入照片到選取頁後面（可一次多選）"""
        paths = filedialog.askopenfilenames(
            title="選擇要插入的照片（可複選）",
            filetypes=IMPORT_FILETYPES)
        if not paths: return

        self._save_history()
        insert_idx = (self._selected.index + 1) if self._selected else len(self.pages)
        new_pages = []
        for k, p in enumerate(paths):
            pg = {"type":"photo","paths":[p],"orig_path":p,"desc":None,"loc":None,"sort_key":""}
            self.pages.insert(insert_idx + k, pg); new_pages.append(pg)
        self._schedule_rebuild()
        self.log(f"📌 已插入 {len(paths)} 張照片（從第 {insert_idx+1} 頁開始）")
        self._normalize_orientation_async(new_pages)

    def add_blank(self):
        self._save_history()
        if self._selected is not None:
            self.pages.insert(self._selected.index + 1, {"type":"blank","paths":[],"desc":None,"loc":None,"sort_key":""})
        else:
            self.pages.append({"type":"blank","paths":[],"desc":None,"loc":None,"sort_key":""})
        self._schedule_rebuild()

    def remove_selected(self):
        if self._selected is None: return
        self._save_history()
        idxs = self.get_selected_indices()
        for i in sorted(idxs, reverse=True):
            self.pages.pop(i)
        self._selected = None; self._selected_multi = []
        self._schedule_rebuild()

    def clear_all(self):
        self._save_history()
        self.pages.clear(); self._selected = None; self._selected_multi = []
        self._schedule_rebuild()

    def move_left(self):
        if not self._selected or self._selected.index == 0: return
        self._save_history()
        self._selected_multi = []
        i = self._selected.index
        self.pages[i-1], self.pages[i] = self.pages[i], self.pages[i-1]
        sel = self.pages[i-1]
        self._schedule_rebuild()
        for c in self.cards:
            if c.page is sel: self.select_card(c); break

    def move_right(self):
        if not self._selected or self._selected.index >= len(self.pages)-1: return
        self._save_history()
        self._selected_multi = []
        i = self._selected.index
        self.pages[i], self.pages[i+1] = self.pages[i+1], self.pages[i]
        sel = self.pages[i+1]
        self._schedule_rebuild()
        for c in self.cards:
            if c.page is sel: self.select_card(c); break

    def merge_selected(self):
        idxs = self.get_selected_indices()
        idxs = [i for i in idxs if self.pages[i].get("type") != "blank"
                and len(self.pages[i].get("paths",[])) == 1]
        if len(idxs) == 0:
            messagebox.showinfo("🌱 提示",
                "請先點選要合併的照片\nCtrl+點選可多選（支援2、4、6張）"); return

        # 超過6張 → 批次合併
        if len(idxs) > 6:
            self._show_batch_merge_dialog(idxs)
            return

        if len(idxs) == 1:
            i = idxs[0]
            if i >= len(self.pages)-1:
                messagebox.showwarning("🌿 無法合併", "已是最後一頁，無下一張"); return
            if self.pages[i+1].get("type") == "blank" or len(self.pages[i+1].get("paths",[])) != 1:
                messagebox.showwarning("🌿 無法合併", "下一頁無法合併"); return
            idxs = [i, i+1]
        if len(idxs) not in (2, 4, 6):
            messagebox.showwarning("🌿 無法合併",
                f"請選取 2、4 或 6 張（目前選了 {len(idxs)} 張）"); return
        paths = [self.pages[i]["paths"][0] for i in idxs]
        self._show_merge_dialog(idxs, paths)

    def _show_batch_merge_dialog(self, idxs):
        """批次合併：多張照片按組自動配對"""
        dlg = tk.Toplevel(self.root)
        dlg.title("🌱 批次合併")
        dlg.configure(bg=C["bg"])
        dlg.resizable(False, False)
        dlg.grab_set()

        tk.Label(dlg, text=f"已選取 {len(idxs)} 張照片",
                 fg=C["text"], bg=C["bg"], font=("",12,"bold")).pack(pady=(16,4), padx=24)
        tk.Label(dlg, text="選擇每組幾張及版面，程式自動分配",
                 fg=C["subtext"], bg=C["bg"], font=("",9)).pack(pady=(0,10))

        # 每組幾張
        tk.Label(dlg, text="每組張數：",
                 fg=C["text"], bg=C["bg"], font=("",10,"bold")).pack(anchor="w", padx=24)
        group_var = tk.IntVar(value=2)
        grp_frame = tk.Frame(dlg, bg=C["bg"])
        grp_frame.pack(anchor="w", padx=32, pady=4)
        for n in [2, 4, 6]:
            tk.Radiobutton(grp_frame, text=f"{n} 張一組",
                           variable=group_var, value=n,
                           bg=C["bg"], fg=C["text"],
                           selectcolor=C["entry_bg"],
                           font=("",10)).pack(side="left", padx=10)

        # 版面
        layout_options = {
            2: [("上下排列", "tb"), ("左右並排", "lr")],
            4: [("2×2 四格", "g4"), ("上下排列", "tb"), ("左右並排", "lr")],
            6: [("3×2 六格", "g6")],
        }
        tk.Label(dlg, text="版面：",
                 fg=C["text"], bg=C["bg"], font=("",10,"bold")).pack(anchor="w", padx=24, pady=(8,0))
        layout_var = tk.StringVar(value="tb")
        layout_frame = tk.Frame(dlg, bg=C["bg"])
        layout_frame.pack(anchor="w", padx=32, pady=4)
        radio_widgets = []

        def update_layout_options(*args):
            for w in radio_widgets: w.destroy()
            radio_widgets.clear()
            n = group_var.get()
            opts = layout_options.get(n, layout_options[2])
            layout_var.set(opts[0][1])
            for label, val in opts:
                r = tk.Radiobutton(layout_frame, text=label,
                                   variable=layout_var, value=val,
                                   bg=C["bg"], fg=C["text"],
                                   selectcolor=C["entry_bg"],
                                   font=("",10))
                r.pack(side="left", padx=10)
                radio_widgets.append(r)

        group_var.trace_add("write", update_layout_options)
        update_layout_options()

        # 預覽說明
        info_lbl = tk.Label(dlg, text="", fg=C["subtext"], bg=C["bg"], font=("",9))
        info_lbl.pack(pady=(4,0))

        def update_info(*args):
            n = group_var.get()
            groups = len(idxs) // n
            remain = len(idxs) % n
            txt = f"→ 合併成 {groups} 組"
            if remain: txt += f"，剩餘 {remain} 張獨立（不合併）"
            info_lbl.config(text=txt)

        group_var.trace_add("write", update_info)
        update_info()

        btn_frame = tk.Frame(dlg, bg=C["bg"])
        btn_frame.pack(pady=16, padx=24)

        def do_batch():
            n = group_var.get()
            layout = layout_var.get()
            self._save_history()
            self._selected = None
            self._selected_multi = []
            groups = [idxs[i:i+n] for i in range(0, len(idxs), n)]
            # 從最後一組往前合併，避免 index 位移
            for group in reversed(groups):
                if len(group) < 2: continue
                paths = [self.pages[i]["paths"][0] for i in group]
                first_desc = next((self.pages[i].get("desc") for i in group
                                   if self.pages[i].get("desc") is not None), None)
                first_loc  = next((self.pages[i].get("loc")  for i in group
                                   if self.pages[i].get("loc")  is not None), None)
                new_page = {"type":"photo","paths":paths,"layout":layout,
                            "desc":first_desc,"loc":first_loc,
                            "sort_key":"","orig_path":paths[0]}
                for i in sorted(group, reverse=True):
                    self.pages.pop(i)
                self.pages.insert(group[0], new_page)
            merged = len([g for g in groups if len(g) >= 2])
            self._schedule_rebuild()
            dlg.destroy()
            self.log(f"🌱 批次合併完成：{merged} 組，版面：{layout}")

        tk.Button(btn_frame, text="✅ 開始合併",
                  command=do_batch,
                  bg=C["btn_green"], fg="white", relief="flat",
                  padx=20, pady=10, font=("",10,"bold"),
                  cursor="hand2", bd=0).pack(side="left", padx=8)
        tk.Button(btn_frame, text="✕ 取消",
                  command=dlg.destroy,
                  bg=C["btn_gray"], fg="white", relief="flat",
                  padx=14, pady=10, font=("",9),
                  cursor="hand2", bd=0).pack(side="left", padx=8)

    def _show_merge_dialog(self, idxs, paths):
        n = len(paths)
        dlg = tk.Toplevel(self.root)
        dlg.title("🌱 選擇合併版面")
        dlg.configure(bg=C["bg"])
        dlg.resizable(False, False)
        dlg.grab_set()

        tk.Label(dlg, text=f"已選取 {n} 張照片，請選擇合併版面：",
                 fg=C["text"], bg=C["bg"], font=("",11,"bold")).pack(pady=(16,4), padx=20)
        tk.Label(dlg, text="合併後共用一個說明欄與照片編號",
                 fg=C["subtext"], bg=C["bg"], font=("",9)).pack(pady=(0,10))

        btn_frame = tk.Frame(dlg, bg=C["bg"])
        btn_frame.pack(pady=6, padx=20)

        def do_merge(layout):
            self._save_history()
            # 按下當下才讀路徑：期間若背景自動轉正完成，才會拿到轉正後的照片
            paths = [self.pages[i]["paths"][0] for i in idxs]
            first_desc = None
            first_loc  = None
            for i in idxs:
                if self.pages[i].get("desc") is not None and first_desc is None:
                    first_desc = self.pages[i].get("desc")
                if self.pages[i].get("loc") is not None and first_loc is None:
                    first_loc = self.pages[i].get("loc")
            new_page = {"type":"photo","paths":paths,"layout":layout,
                        "desc":first_desc,"loc":first_loc,"sort_key":"","orig_path":paths[0]}
            for i in sorted(idxs, reverse=True): self.pages.pop(i)
            self.pages.insert(idxs[0], new_page)
            self._selected = None
            self._selected_multi = []
            self._schedule_rebuild()
            dlg.destroy()

        def mbtn(text, layout):
            tk.Button(btn_frame, text=text,
                      command=lambda l=layout: do_merge(l),
                      bg=C["btn_green"], fg="white", relief="flat",
                      padx=18, pady=12, font=("",10,"bold"),
                      cursor="hand2", wraplength=180,
                      justify="center", bd=0).pack(side="left", padx=8)

        if n == 2:
            mbtn("📐  上下排列\n（橫式推薦）", "tb")
            mbtn("📋  左右並排\n（直式推薦）", "lr")
        elif n == 4:
            mbtn("🔲  四格 2×2", "g4")
            mbtn("📐  上下排列", "tb")
            mbtn("📋  左右並排", "lr")
        elif n == 6:
            mbtn("🌾  六格 3×2\n（每格獨立可調整）", "g6")

        tk.Button(dlg, text="✕  取消", command=dlg.destroy,
                  bg=C["btn_gray"], fg="white", relief="flat",
                  padx=14, pady=8, font=("",9),
                  cursor="hand2", bd=0).pack(pady=(8,16))

    def unmerge_selected(self):
        # 多選或全選時，批次拆開所有合併頁
        idxs = self.get_selected_indices()
        merged_idxs = [i for i in idxs if len(self.pages[i].get("paths",[])) >= 2]

        if len(merged_idxs) > 1:
            # 批次拆開
            self._save_history()
            # 從後往前拆，避免 index 位移
            for i in sorted(merged_idxs, reverse=True):
                page  = self.pages[i]
                paths = page["paths"]
                n     = len(paths)
                self.pages[i] = {"type":"photo","paths":[paths[0]],"desc":None,"loc":None,"sort_key":"","orig_path":paths[0]}
                for k in range(1, n):
                    self.pages.insert(i+k, {"type":"photo","paths":[paths[k]],"desc":None,"loc":None,"sort_key":"","orig_path":paths[k]})
            self._selected = None
            self._selected_multi = []
            self._schedule_rebuild()
            self.log(f"✂ 已拆開 {len(merged_idxs)} 個合併頁")
            return

        # 單選
        if self._selected is None:
            messagebox.showinfo("🌱 提示", "請先點選要拆開的合併頁"); return
        page = self._selected.page
        n = len(page.get("paths",[]))
        if n < 2:
            messagebox.showinfo("🌱 提示", "這頁不是合併頁"); return
        i = self._selected.index
        paths = page["paths"]
        self._save_history()
        self.pages[i] = {"type":"photo","paths":[paths[0]],"desc":None,"loc":None,"sort_key":"","orig_path":paths[0]}
        for k in range(1, n):
            self.pages.insert(i+k, {"type":"photo","paths":[paths[k]],"desc":None,"loc":None,"sort_key":"","orig_path":paths[k]})
        self._selected = None
        self._selected_multi = []
        self._schedule_rebuild()

    def select_card(self, card, ctrl=False):
        if ctrl:
            if card in self._selected_multi:
                card.set_selected(False)
                self._selected_multi.remove(card)
                self._selected = self._selected_multi[-1] if self._selected_multi else None
            else:
                if self._selected and self._selected not in self._selected_multi:
                    self._selected_multi.append(self._selected)
                card.set_selected(True)
                self._selected_multi.append(card)
                self._selected = card
        else:
            for c in self._selected_multi: c.set_selected(False)
            self._selected_multi = []
            if self._selected: self._selected.set_selected(False)
            self._selected = card
            card.set_selected(True)

    def get_selected_indices(self):
        if self._selected_multi:
            return sorted(set(c.index for c in self._selected_multi))
        if self._selected:
            return [self._selected.index]
        return []

    # ── 圖片編輯 ──
    def _apply_transform(self, transform_fn):
        # 多選時套用到所有選取的單張照片
        targets = []
        seen_ids = set()
        if self._selected_multi:
            for card in self._selected_multi:
                page = card.page
                if id(page) not in seen_ids and page.get("type") != "blank" and len(page.get("paths",[])) == 1:
                    targets.append(page)
                    seen_ids.add(id(page))
        # 不管 _selected_multi 有無，_selected 若是單張照片也要加入
        if self._selected:
            page = self._selected.page
            if id(page) not in seen_ids and page.get("type") != "blank" and len(page.get("paths",[])) == 1:
                targets.append(page)
                seen_ids.add(id(page))

        if not targets:
            if self._selected is None:
                messagebox.showinfo("提示", "請先點選要編輯的照片縮圖，再使用圖片編輯功能"); return
            messagebox.showinfo("提示", "合併頁無法直接編輯，請先按「✂ 拆開」再編輯"); return

        # 防止批次處理途中又被點一次而同時跑兩批
        if getattr(self, "_transforming", False):
            self.log("⏳ 上一批影像還在處理中，請稍候…"); return
        # 剛匯入的照片還在背景自動轉正：同時旋轉同一張，會有一邊的結果被蓋掉
        if getattr(self, "_normalizing", 0) > 0:
            messagebox.showinfo("請稍候", "照片正在自動轉正中，請等幾秒再旋轉／翻轉。"); return

        self._save_history()
        total = len(targets)
        self._transforming = True
        self.log(f"🔄 開始處理 {total} 張…（背景執行，不會卡住視窗）")

        def worker():
            changed_pages = set()
            try:
                for idx, page in enumerate(targets):
                    if getattr(self, "_closed", False): return
                    try:
                        path = page["paths"][0]
                        self.log(f"  [{idx+1}/{total}] 處理中：{Path(path).name}")
                        with Image.open(path) as im:
                            img = im.convert("RGB")
                        result = transform_fn(img)
                        tmp = new_tmp_path(".jpg")
                        result.save(tmp, "JPEG", quality=95)
                        with _thumb_lock:
                            keys_to_del = [k for k in _thumb_cache if k.startswith(path + "|")]
                            for k in keys_to_del:
                                del _thumb_cache[k]
                        page["paths"][0] = tmp
                        page["orig_path"] = tmp
                        changed_pages.add(id(page))
                    except Exception as e:
                        self.log(f"[錯誤] {e}")
                self.log(f"✅ 完成，共處理 {len(changed_pages)} 張")
            finally:
                self._transforming = False
                # 回主執行緒，就地重載有變動的縮圖（不重建整張卡片）
                ui_call(lambda: self._refresh_changed_previews(changed_pages))

        threading.Thread(target=worker, daemon=True).start()

    def rotate_left(self):
        self._apply_transform(lambda img: img.rotate(90, expand=True))

    def rotate_right(self):
        self._apply_transform(lambda img: img.rotate(-90, expand=True))

    def flip_h(self):
        self._apply_transform(lambda img: ImageOps.mirror(img))

    def flip_v(self):
        self._apply_transform(lambda img: ImageOps.flip(img))

    def open_crop(self):
        if self._selected is None:
            messagebox.showinfo("🌱 提示", "請先點選要裁切的照片縮圖"); return
        page = self._selected.page
        if page.get("type") == "blank":
            messagebox.showinfo("🌱 提示", "空白頁無法編輯"); return
        if len(page.get("paths",[])) != 1:
            messagebox.showinfo("🌱 提示", "合併頁無法直接裁切，請先按「✂ 拆開」再裁切"); return
        if getattr(self, "_normalizing", 0) > 0:
            messagebox.showinfo("請稍候", "照片正在自動轉正中，請等幾秒再裁切。"); return
        # 永遠從原始圖開始裁切
        orig = page.get("orig_path") or page["paths"][0]
        if not Path(orig).exists():
            orig = page["paths"][0]
        if not Path(orig).exists():
            messagebox.showerror("錯誤", f"找不到這張照片：\n{orig}"); return
        def on_crop_done(new_path, mode):
            # 用開啟裁切時的那一頁（不依賴目前選取，期間畫面重建也不會出錯）
            self._save_history()
            if mode == "replace":
                changed_id = id(page)
                # 清除快取
                old_path = page["paths"][0]
                with _thumb_lock:
                    keys_to_del = [k for k in _thumb_cache if k.startswith(old_path + "|")]
                    for k in keys_to_del: del _thumb_cache[k]
                page["paths"][0] = new_path
                page["orig_path"] = orig
                self._refresh_changed_previews({changed_id})
            elif mode == "new_page":
                sel_idx = next((k for k, p in enumerate(self.pages) if p is page),
                               len(self.pages) - 1)
                self.pages.insert(sel_idx + 1,
                                   {"type":"photo","paths":[new_path],
                                    "orig_path":orig,"desc":None,"loc":None,"sort_key":""})
                self._schedule_rebuild()
        try:
            CropWindow(self.root, orig, on_crop_done)
        except Exception as e:
            messagebox.showerror("錯誤", f"無法開啟這張照片：\n{orig}\n\n{e}")

    # ── 復原 ──
    def _sync_descs_to_pages(self):
        """把縮圖說明欄和地點欄的內容同步回 page"""
        for card in self.cards:
            val = card.desc_var.get()
            default_desc = self.desc_var.get().strip()
            card.page["desc"] = None if val == default_desc else val
            if hasattr(card, "loc_var2"):
                loc_val = card.loc_var2.get()
                default_loc = self.loc_var.get().strip()
                card.page["loc"] = None if loc_val == default_loc else loc_val

    def _save_history(self):
        """每次修改 pages 前呼叫，先同步說明再存快照"""
        self._sync_descs_to_pages()
        snap = copy.deepcopy(self.pages)
        self._history.append(snap)
        if len(self._history) > 20:
            self._history.pop(0)
        # 有新操作時清空 redo stack
        self._redo_stack.clear()

    def undo(self, event=None):
        if not self._history:
            self.log("↩ 已無可復原的步驟")
            return
        # 把目前狀態存到 redo stack
        self._sync_descs_to_pages()
        self._redo_stack.append(copy.deepcopy(self.pages))
        if len(self._redo_stack) > 20:
            self._redo_stack.pop(0)
        restored = self._history.pop()
        self.pages.clear()
        self.pages.extend(restored)
        self._selected = None
        self._selected_multi = []
        self._schedule_rebuild()
        self.log(f"↩ 復原上一步（可復原 {len(self._history)} 步，可重做 {len(self._redo_stack)} 步）")

    def redo(self, event=None):
        if not self._redo_stack:
            self.log("↪ 已無可重做的步驟")
            return
        self._sync_descs_to_pages()
        self._history.append(copy.deepcopy(self.pages))
        if len(self._history) > 20:
            self._history.pop(0)
        restored = self._redo_stack.pop()
        self.pages.clear()
        self.pages.extend(restored)
        self._selected = None
        self._selected_multi = []
        self._schedule_rebuild()
        self.log(f"↪ 重做下一步（可復原 {len(self._history)} 步，可重做 {len(self._redo_stack)} 步）")

    def select_all(self, event=None):
        """Ctrl+A 全選所有頁面"""
        if not self.cards: return
        # 把焦點從 Entry 移走，避免 Entry 攔截
        try: self.root.focus_set()
        except: pass
        for c in self._selected_multi: c.set_selected(False)
        self._selected_multi = []
        if self._selected: self._selected.set_selected(False)
        self._selected = None
        for card in self.cards:
            card.set_selected(True)
            self._selected_multi.append(card)
        if self.cards:
            self._selected = self.cards[-1]
        return "break"  # 防止事件繼續傳遞

    def reverse_order(self):
        if len(self.pages) < 2: return
        self._save_history()
        self.pages.reverse()
        self._schedule_rebuild()

    def sort_by_key(self):
        """依排序號重新排列（支援 1、1.1、1.2、2 等格式）"""
        # 先從所有卡片讀取最新的排序號
        for card in self.cards:
            val = card.sort_var.get().strip()
            card.page["sort_key"] = val

        def parse_key(page):
            k = str(page.get("sort_key","")).strip()
            if not k:
                return (float("inf"), 0)
            try:
                f = float(k)
                return (f, 0)
            except ValueError:
                return (float("inf"), 0)

        self._save_history()
        self.pages.sort(key=parse_key)
        for idx, page in enumerate(self.pages):
            page["sort_key"] = str(idx + 1)
        self._schedule_rebuild()
        self.log(f"🔢 已依序號排列並重新編號（共 {len(self.pages)} 頁）")

    # ── 縮圖重建 ──
    def _refresh_changed_previews(self, page_ids):
        """就地重載指定 page 的縮圖（旋轉/翻轉/裁切後用）：只換圖，不重建卡片、不動選取。
        很輕量，300 張全選旋轉也不會卡。"""
        if not page_ids: return
        for card in self.cards:
            if id(card.page) in page_ids:
                card.reload_preview()

    def _normalize_orientation_async(self, pages):
        """背景把剛匯入、含 EXIF 方向的照片自動轉正（只重存需要的），完成後刷新縮圖。
        在背景執行緒跑，匯入 300 張也不會卡住視窗。"""
        targets = [p for p in pages
                   if p.get("type") != "blank" and len(p.get("paths", [])) == 1]
        if not targets: return

        self._normalizing += 1   # 標記背景轉正進行中，讓「開始製作」知道要等

        def worker():
            changed = set()
            try:
                for page in targets:
                    if getattr(self, "_closed", False): return
                    try:
                        p = page["paths"][0]
                        np_ = normalize_orientation(p)
                        if np_ != p:
                            page["paths"][0] = np_
                            page["orig_path"] = np_
                            changed.add(id(page))
                    except Exception:
                        pass
            finally:
                self._normalizing = max(0, self._normalizing - 1)
                if changed:
                    def done():
                        self._refresh_changed_previews(changed)
                        self.log(f"🔄 已自動轉正 {len(changed)} 張")
                    ui_call(done)

        threading.Thread(target=worker, daemon=True).start()

    def _busy_reason(self):
        """回傳目前『不該產檔』的原因字串；沒有就回 None。"""
        if getattr(self, "_producing", False):
            return "正在產生 Word，請稍候完成再操作。"
        if getattr(self, "_transforming", False):
            return "照片正在旋轉／翻轉處理中，請稍候。"
        if getattr(self, "_normalizing", 0) > 0:
            return "照片正在自動轉正中，請稍候再產出，以免夾雜未轉正的照片。"
        return None

    def _grid_metrics(self, canvas_w):
        """依畫布寬度算欄數與卡片寬度：視窗越寬排越多欄，每張縮圖維持易讀大小。
        card_w 有扣掉卡片間距(PAD)，確保整排塞得下、最後一欄不會被切掉。"""
        TARGET = 330   # 每張卡片目標寬度(px)，最大化時約 4 欄、看得清楚
        PAD    = 8     # 每張左右 padx 各 4
        usable = max(1, canvas_w - 24)                       # 預留捲軸寬
        cols   = max(COLS, int(usable // (TARGET + PAD)))    # 至少 COLS(3) 欄
        card_w = max(150, (usable // cols) - PAD)            # 扣間距，避免切邊
        return cols, card_w

    def _schedule_rebuild(self, delay=80):
        """防抖重建：delay ms 後執行，期間若再呼叫重置計時"""
        if hasattr(self, "_rebuild_timer") and self._rebuild_timer:
            self.root.after_cancel(self._rebuild_timer)
        self._rebuild_timer = self.root.after(delay, self._do_full_rebuild)

    def _do_full_rebuild(self):
        """差分重建：以 id(page) 為身分，重用現有卡片（只重定位+改序號、不重載圖），
        只有新增的頁才建新卡片、被刪的頁才銷毀。新卡片很多時（初次載入大量照片）
        會分批用 root.after 排程建立，避免一次建幾千個元件卡住主執行緒。
        視窗寬度變了（縮放）時，寬度不符的卡片才會整個重建。"""
        self._rebuild_timer = None
        if self._rebuilding:
            self._rebuild_pending = True   # 分批建立中又收到請求：結束後補跑一次
            return
        self._rebuilding = True
        try:
            self.canvas.update_idletasks()
            actual_w = self.canvas.winfo_width()
            canvas_w = max(600, actual_w if actual_w > 1 else self._canvas_w)
            cols, card_w = self._grid_metrics(canvas_w)
            default_desc = self.desc_var.get() if hasattr(self, "desc_var") else ""
            default_loc  = self.loc_var.get()  if hasattr(self, "loc_var")  else ""
            sel_page_id  = id(self._selected.page) if self._selected else None
            sel_multi_ids = {id(c.page) for c in self._selected_multi}

            pages_snapshot = list(self.pages)   # 分批期間若 pages 有變，用快照建完再補跑

            existing = {}
            for card in self.cards:
                existing.setdefault(id(card.page), card)

            # 第一輪：能重用的先就地定位（快），其餘記下待建
            new_cards = [None] * len(pages_snapshot)
            to_create = []
            used = set()
            for i, page in enumerate(pages_snapshot):
                card = existing.get(id(page))
                if (card is not None and id(page) not in used
                        and getattr(card, "_card_w_for_load", None) == card_w):
                    used.add(id(page))
                    if card.index != i:
                        card.update_index(i)
                    card.grid(row=i // cols, column=i % cols, padx=4, pady=4, sticky="nw")
                    new_cards[i] = card
                else:
                    to_create.append(i)

            # 銷毀不再需要（被刪或需重建）的舊卡片；self.cards 立刻只留有效卡片，
            # 避免分批期間有人碰到已銷毀的卡片
            reused_ids = set(id(c) for c in new_cards if c is not None)
            for card in self.cards:
                if id(card) not in reused_ids:
                    card.destroy()
            self.cards = [c for c in new_cards if c is not None]

            def make(i):
                try:
                    page = pages_snapshot[i]
                    card = ThumbCard(self.thumb_frame, page, i, self, card_w=card_w)
                    if page.get("desc") is None:
                        card._syncing = True; card.desc_var.set(default_desc); card._syncing = False
                    if page.get("loc") is None and hasattr(card, "loc_var2"):
                        card._syncing = True; card.loc_var2.set(default_loc); card._syncing = False
                    sk = page.get("sort_key","") or str(i+1)
                    if not page.get("sort_key",""):
                        page["sort_key"] = str(i+1)
                    if hasattr(card, "sort_var"):
                        card.sort_var.set(sk)
                    card.grid(row=i // cols, column=i % cols, padx=4, pady=4, sticky="nw")
                    new_cards[i] = card
                    self.cards.append(card)
                except Exception:
                    pass

            def finalize():
                self.cards = [c for c in new_cards if c is not None]   # 依頁面順序整理
                self._selected = None
                self._selected_multi = []
                for card in self.cards:
                    pid = id(card.page)
                    if pid in sel_multi_ids:
                        card.set_selected(True); self._selected_multi.append(card)
                    if pid == sel_page_id:
                        card.set_selected(True); self._selected = card
                try:
                    self.thumb_frame.update_idletasks()
                    self.canvas.config(scrollregion=self.canvas.bbox("all"))
                except Exception:
                    pass
                if hasattr(self, "page_count_lbl"):
                    self.page_count_lbl.config(text=f"共 {len(self.pages)} 頁")
                desc_sync = sum(1 for c in self.cards if c.page.get("desc") is None)
                loc_sync  = sum(1 for c in self.cards if c.page.get("loc")  is None)
                if hasattr(self, "sync_desc_lbl"):
                    self.sync_desc_lbl.config(text=f"將同步至 {desc_sync} 頁" if desc_sync > 0 else "")
                if hasattr(self, "sync_loc_lbl"):
                    self.sync_loc_lbl.config(text=f"將同步至 {loc_sync} 頁" if loc_sync > 0 else "")
                self._rebuilding = False
                if getattr(self, "_rebuild_pending", False):
                    self._rebuild_pending = False
                    self._schedule_rebuild(0)   # 期間 pages 有變，補跑一次修正

            if len(to_create) <= 60:
                # 少量：直接建立（避免分批的排程開銷與閃爍）
                for i in to_create:
                    make(i)
                finalize()
            else:
                # 大量：分批建立，每批之間讓出主執行緒，畫面不會卡住
                CHUNK = 30
                def do_chunk(pos):
                    if getattr(self, "_closed", False):
                        self._rebuilding = False; return
                    for i in to_create[pos:pos + CHUNK]:
                        make(i)
                    try: self.canvas.config(scrollregion=self.canvas.bbox("all"))
                    except Exception: pass
                    if pos + CHUNK < len(to_create):
                        self.root.after(1, lambda: do_chunk(pos + CHUNK))
                    else:
                        finalize()
                do_chunk(0)
        except Exception:
            self._rebuilding = False
            raise

    # ── 產檔前共用檢查（開始製作、儲存共用）──
    def _read_start_num(self):
        """讀「起始照片編號」；不是 1 以上整數就提示並回傳 None"""
        try:
            n = int(self.start_var.get())
        except Exception:
            n = None
        if n is None or n < 1:
            messagebox.showerror("錯誤", "「起始照片編號」請填 1 以上的整數。")
            return None
        return n

    def _clean_output_text(self):
        """讀輸出路徑：去掉前後空白與引號（Win11「複製路徑」會帶引號）、自動補 .docx"""
        output = self.output_var.get().strip().strip('"').strip()
        if not output:
            return ""
        if not output.lower().endswith(".docx"):
            output += ".docx"
        if output != self.output_var.get():
            self.output_var.set(output)
        return output

    @staticmethod
    def _file_locked(path):
        """檔案已存在而且被 Word 等程式開著（無法覆蓋）就回傳 True"""
        if not os.path.exists(path):
            return False
        try:
            with open(path, "r+b"):
                return False
        except PermissionError:
            return True
        except Exception:
            return False

    def _confirm_unreadable_photos(self, pages):
        """產檔前確認每張照片都讀得到；有問題就列出來，問要不要繼續（那些位置留白）"""
        bad = []
        for pg in pages:
            if pg.get("type") == "blank":
                continue
            for p in pg.get("paths", []):
                try:
                    with Image.open(p):
                        pass
                except Exception:
                    bad.append(str(p))
        if not bad:
            return True
        detail = "\n".join(bad[:5])
        if len(bad) > 5:
            detail += f"\n...（共 {len(bad)} 張）"
        return messagebox.askyesno("⚠️ 有照片讀不到",
            f"有 {len(bad)} 張照片找不到或無法讀取（可能被移動、刪除，或不是照片檔）：\n\n"
            f"{detail}\n\n仍要產生 Word 嗎？（這些位置會留白，編號照舊）")

    def _template_key(self):
        """記在專案檔裡的模板代號：內建模板記名稱（每次開程式內建模板的位置都不同）"""
        if getattr(self, "template_is_bundled", False):
            return "bundled:" + Path(self.template_path).name
        return self.template_path

    # ── 專案存檔 / 匯入 ──
    def save_project(self):
        """儲存專案：輸出 Word + 複製照片 + 存 .phk"""
        reason = self._busy_reason()
        if reason:
            messagebox.showinfo("請稍候", reason); return
        if not self.template_path or not Path(self.template_path).exists():
            messagebox.showerror("錯誤", "請先選擇模板 DOCX！"); return
        if not self.pages:
            messagebox.showerror("錯誤", "請先新增照片！"); return

        output = self._clean_output_text()
        if not output:
            messagebox.showerror("錯誤", "請設定輸出路徑！"); return
        start_num = self._read_start_num()
        if start_num is None: return

        output_path = Path(os.path.abspath(output))
        # 資料夾名稱 = Word 檔名（不含副檔名）
        folder_name = output_path.stem
        if output_path.parent.name == folder_name:
            # 已經在同名的專案資料夾裡（例如匯入專案後再儲存）：直接存回這個資料夾，
            # 不再往下多建一層「專案\專案\」
            folder_path = output_path.parent
        else:
            folder_path = output_path.parent / folder_name
        photos_dir = folder_path / "photos"
        word_out = str(folder_path / f"{folder_name}.docx")
        if self._file_locked(word_out):
            messagebox.showerror("錯誤", f"這個 Word 檔正在開啟中，無法覆蓋：\n{word_out}\n\n請先關閉它再儲存。")
            return

        if not self._confirm_unreadable_photos(self.pages): return

        # 複製所有照片到 photos/，更新 page 路徑
        import pickle
        saved_pages = copy.deepcopy(self.pages)
        copied = {}   # {原路徑: 新路徑}，避免同一張複製多次
        photos_dir_norm = os.path.normcase(os.path.abspath(str(photos_dir)))

        def copy_photo(src):
            """複製一張照片，相同來源只複製一次。
            已經在這個專案 photos 資料夾裡的照片（匯入後再儲存）直接沿用、不重複複製；
            新照片取不重複的檔名，絕不覆蓋 photos 裡已有的照片。"""
            if not src or not Path(src).exists():
                return src
            if src in copied:
                return copied[src]
            if os.path.normcase(os.path.abspath(os.path.dirname(src))) == photos_dir_norm:
                copied[src] = src
                return src
            ext = Path(src).suffix or ".jpg"
            n = 1
            while (photos_dir / f"img_{n:04d}{ext}").exists():
                n += 1
            dst = photos_dir / f"img_{n:04d}{ext}"
            shutil.copy2(src, dst)
            copied[src] = str(dst)
            return str(dst)

        try:
            photos_dir.mkdir(parents=True, exist_ok=True)
            for page in saved_pages:
                page["paths"] = [copy_photo(p) for p in page.get("paths", [])]
                # orig_path 不複製到 photos 資料夾（避免重複）
                # photos 資料夾只放最終使用的照片（paths[0]）
                page["orig_path"] = page["paths"][0] if page.get("paths") else None

            # 儲存 .phk
            phk_path = folder_path / f"{folder_name}.phk"
            project_data = {
                "version":       1,
                "pages":         saved_pages,
                "desc":          self.desc_var.get(),
                "location":      self.loc_var.get(),
                "header":        self.header_var.get(),
                "start_num":     start_num,
                "template_path": self.template_path,
                "template_key":  self._template_key(),
                "output_path":   word_out,
            }
            with open(str(phk_path), "wb") as f:
                pickle.dump(project_data, f)
        except Exception as e:
            messagebox.showerror("錯誤", f"儲存專案失敗：\n{e}"); return

        # 輸出 Word 到資料夾內
        self.log(f"💾 儲存專案到：{folder_path}")
        self._producing = True
        # Tk 的設定值在主執行緒先讀好，背景執行緒不碰 Tk
        template    = self.template_path
        desc_text   = self.desc_var.get().strip()
        loc_text    = self.loc_var.get().strip()
        label_mg    = self.label_merged_var.get()
        header_text = (self.header_var.get().strip()
                       if getattr(self, "template_is_bundled", False) else None)

        def worker():
            try:
                missing = process_docx(template, word_out, saved_pages,
                             desc_text, loc_text, start_num, self.log,
                             label_merged=label_mg, header_text=header_text)
                self.log(f"📦 專案已儲存：{phk_path}")
                def done():
                    extra = (f"\n\n⚠️ 有 {len(missing)} 張照片讀不到，該位置已留白。"
                             if missing else "")
                    messagebox.showinfo("💾 儲存完成",
                        f"專案已儲存！\n\n資料夾：{folder_path}\n"
                        f"Word：{folder_name}.docx\n"
                        f"存檔：{folder_name}.phk{extra}")
                    if self.open_after_var.get():
                        try:
                            import os, sys
                            if sys.platform == "win32":
                                os.startfile(word_out)
                        except Exception as ex:
                            self.log(f"無法開啟：{ex}")
                ui_call(done)
            except Exception as e:
                import traceback
                err_msg = str(e)   # 先存起來：except 結束後 e 會被回收，lambda 是延後執行
                self.log(f"[ERROR] {e}\n{traceback.format_exc()}")
                ui_call(lambda m=err_msg: messagebox.showerror("錯誤", m))
            finally:
                self._producing = False

        threading.Thread(target=worker, daemon=True).start()

    def load_project(self):
        """匯入專案：選 .phk 檔，載入設定繼續編輯"""
        phk_path = filedialog.askopenfilename(
            title="選擇專案檔案",
            filetypes=[("照片黏貼專案", "*.phk"), ("所有檔案", "*.*")])
        if not phk_path: return

        try:
            import pickle
            with open(phk_path, "rb") as f:
                data = pickle.load(f)
        except Exception as e:
            messagebox.showerror("錯誤", f"無法讀取專案檔案：{e}"); return

        # 驗證照片是否存在
        missing = []
        for page in data.get("pages", []):
            for p in page.get("paths", []):
                if p and not Path(p).exists():
                    missing.append(p)
        if missing:
            detail = "\n".join(missing[:5])
            if len(missing) > 5:
                detail += f"\n...（共 {len(missing)} 個）"
            ans = messagebox.askyesno("⚠️ 找不到照片",
                f"有 {len(missing)} 個照片檔案找不到：\n\n{detail}\n\n"
                f"可能原因：\n"
                f"• 照片已被移動或刪除\n"
                f"• 換了電腦或磁碟機\n\n"
                f"仍要載入嗎？（找不到的照片會顯示為空白）")
            if not ans: return

        # 套用設定
        self._save_history()
        self.pages.clear()
        self.pages.extend(data.get("pages", []))
        self.desc_var.set(data.get("desc", ""))
        self.loc_var.set(data.get("location", DEFAULT_LOCATION))
        self.header_var.set(data.get("header", DEFAULT_HEADER))
        self.start_var.set(data.get("start_num", 1))

        tmpl = data.get("template_path", "") or ""
        key  = data.get("template_key", "") or ""
        bundled = {n: str(p) for n, p in get_bundled_templates()}
        # 內建模板每次開程式的位置都不同，用名稱找回（舊專案檔沒有 template_key，看檔名）
        bname = key[len("bundled:"):] if key.startswith("bundled:") else Path(tmpl).name
        if (key.startswith("bundled:") or not (tmpl and Path(tmpl).exists())) and bname in bundled:
            self._set_template(bundled[bname], bname, f"bundled:{bname}")
        elif tmpl and Path(tmpl).exists():
            self._set_template(tmpl, Path(tmpl).name, tmpl)
        elif tmpl:
            self.log(f"⚠️ 專案原本的模板找不到：{tmpl}，沿用目前的模板")

        out = data.get("output_path", "")
        if out: self.output_var.set(out)

        self._selected = None
        self._selected_multi = []
        self._schedule_rebuild()
        self.log(f"📥 已匯入專案：{Path(phk_path).name}（{len(self.pages)} 頁）")
        messagebox.showinfo("匯入完成", f"已載入 {len(self.pages)} 頁，可繼續編輯！")

    def _pump_ui(self):
        """主執行緒：取出背景排進來的畫面更新逐一執行，之後每 30ms 再來一次"""
        if self._closed:
            return
        for _ in range(300):          # 一次最多做 300 件，避免卡住畫面
            try:
                fn = _ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except Exception:
                pass
        try:
            self.root.after(30, self._pump_ui)
        except Exception:
            pass

    def _on_close(self):
        """關閉視窗時清理執行緒池與暫存照片，避免程式關不乾淨、行程殘留背景"""
        if getattr(self, "_producing", False):
            if not messagebox.askyesno("還在產生 Word",
                    "Word 檔還在產生中，現在關閉的話這次的檔案不會完成。\n\n確定要關閉嗎？",
                    parent=self.root):
                return
        self._closed = True   # 讓背景 worker 知道視窗已關閉
        try:
            # cancel_futures 丟掉還沒開始的預覽任務（Python 3.9+），不等它跑完
            try:
                _load_pool.shutdown(wait=False, cancel_futures=True)
            except TypeError:
                _load_pool.shutdown(wait=False)
        except Exception:
            pass
        try:
            self.root.quit()      # 結束 mainloop
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass
        # 旋轉、裁切、轉正產生的暫存照片一併刪除，電腦裡不留卷宗照片
        cleanup_session_tmp()

    def log(self, msg):
        """執行緒安全的 log：統一排到主執行緒執行"""
        if getattr(self, "_closed", False):
            return
        def _do():
            if getattr(self, "_closed", False): return
            try:
                self.log_text.config(state="normal")
                self.log_text.insert(tk.END, msg + "\n")
                self.log_text.see(tk.END)
                self.log_text.config(state="disabled")
            except Exception:
                pass
        ui_call(_do)

    # ── 執行 ──
    def run(self):
        reason = self._busy_reason()
        if reason:
            messagebox.showinfo("請稍候", reason); return
        if not self.template_path or not Path(self.template_path).exists():
            messagebox.showerror("錯誤", "請先選擇模板 DOCX！"); return
        if not self.pages:
            messagebox.showerror("錯誤", "請先新增照片！"); return
        output = self._clean_output_text()   # 去引號、自動補 .docx
        if not output:
            messagebox.showerror("錯誤", "請設定輸出路徑！"); return
        start_num = self._read_start_num()
        if start_num is None: return
        output = os.path.abspath(output)     # 完成訊息顯示完整路徑，才知道存在哪
        if self._file_locked(output):
            messagebox.showerror("錯誤", f"輸出的 Word 檔正在開啟中，無法覆蓋：\n{output}\n\n"
                                 "請先關閉它，或改一個檔名再按一次。")
            return
        if not self._confirm_unreadable_photos(self.pages): return

        # 按下當下先拍快照：產檔途中再拖動、刪除也不會影響這次輸出
        pages_snap  = copy.deepcopy(self.pages)
        template    = self.template_path
        desc_text   = self.desc_var.get().strip()
        loc_text    = self.loc_var.get().strip()
        label_mg    = self.label_merged_var.get()
        header_text = (self.header_var.get().strip()
                       if getattr(self, "template_is_bundled", False) else None)

        self._producing = True
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.config(state="disabled")

        def worker():
            try:
                total = len(pages_snap)
                self.log(f"🌿 開始處理 {total} 頁...")
                missing = process_docx(template, output, pages_snap,
                             desc_text, loc_text, start_num, self.log,
                             label_merged=label_mg, header_text=header_text)
                def on_complete():
                    extra = (f"\n\n⚠️ 有 {len(missing)} 張照片讀不到，該位置已留白。"
                             if missing else "")
                    messagebox.showinfo("🌿 完成", f"輸出完成！\n\n{output}{extra}")
                    if self.open_after_var.get():
                        import subprocess, sys
                        try:
                            if sys.platform == "win32":
                                import os
                                os.startfile(output)
                            else:
                                subprocess.run(["open", output])
                        except Exception as ex:
                            messagebox.showwarning("提示", f"無法自動開啟：{ex}")
                ui_call(on_complete)
            except Exception as e:
                import traceback
                err_msg = str(e)   # 先存起來：except 結束後 e 會被回收，lambda 是延後執行
                self.log(f"[ERROR] {e}\n{traceback.format_exc()}")
                ui_call(lambda m=err_msg: messagebox.showerror("錯誤", m))
            finally:
                self._producing = False

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
    # 視窗關閉後強制結束行程，避免執行緒池等背景任務造成程式殘留在背景
    os._exit(0)
