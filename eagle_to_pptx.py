#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Eagle → PPT 自动填充脚本
========================
每次在 Eagle 选中图片按 Ctrl+C → 自动生成一页 PPT
- 1-2 张：模板版式（1_Image / 2_Images）
- 3-5 张：智能排版引擎（根据横竖方向自动选布局）
- 6+ 张：自适应网格
- Contain 自适应完整显示，不裁切
- 白色大字页脚
- 每次 Ctrl+C = 一个活动 = 一页 PPT（不拆分）
"""

import os
import sys
import json
import warnings
import time
from pathlib import Path
from collections import defaultdict

from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from PIL import Image as PILImage
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn

try:
    import pyperclip
except ImportError:
    pyperclip = None

warnings.filterwarnings("ignore", category=UserWarning, module="zipfile")

# UTF-8 输出
for stream in [sys.stdout, sys.stderr]:
    if stream is not None and hasattr(stream, 'encoding') and stream.encoding != "utf-8":
        try:
            import io
            if stream is sys.stdout:
                sys.stdout = io.TextIOWrapper(stream.buffer, encoding='utf-8', errors='replace')
            else:
                sys.stderr = io.TextIOWrapper(stream.buffer, encoding='utf-8', errors='replace')
        except Exception:
            pass

# ================= 配置 =================
if getattr(sys, 'frozen', False):
    basedir = os.path.dirname(sys.executable)
else:
    basedir = os.path.dirname(os.path.abspath(__file__))

TEMPLATE_PATH = os.path.join(basedir, "temple1.pptx")
OUTPUT_PATH = os.path.join(basedir, "Final_Report.pptx")
ACTIVITY_MAPPING_PATH = os.path.join(basedir, "activity_mapping.json")

print(f"DEBUG: 正在尋找模板: {TEMPLATE_PATH}")
if not os.path.exists(TEMPLATE_PATH):
    print("!!! 錯誤: 找不到模板檔案，請確認 temple1.pptx 和 exe 在同一個資料夾 !!!")

LAYOUT_MAP = {1: "1_Image", 2: "2_Images", 3: "3_Images_1"}

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def log(msg):
    print(f"[INFO] {msg}")

def err(msg):
    print(f"[ERROR] {msg}", file=sys.stderr)


def load_mapping():
    """加载活动映射文件。"""
    if not os.path.exists(ACTIVITY_MAPPING_PATH):
        return {}
    try:
        with open(ACTIVITY_MAPPING_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        err(f"加载映射文件失败: {e}")
        return {}


def get_activity_name(paths, mapping):
    """
    从 Eagle 侧边栏文件夹中识别活动名。
    活动名特征：以年份开头（如 2023_09_12_Bosch @ Sogo）。
    优先级：Eagle 文件夹(年份匹配) > 手动映射 > 直接文件夹名 > fallback
    """
    import re
    YEAR_PATTERN = re.compile(r'^\d{4}[_\-]')  # 以4位数字+下划线或横线开头

    # 1. 优先从 Eagle 侧边栏文件夹树中查找
    library_root = None
    for p in paths:
        parts = Path(p).parts
        for i, part in enumerate(parts):
            if part.endswith('.library'):
                library_root = Path(*parts[:i+1])
                break
        if library_root:
            break

    if library_root:
        lib_meta_file = library_root / "metadata.json"
        if lib_meta_file.exists():
            try:
                with open(lib_meta_file, 'r', encoding='utf-8') as f:
                    lib_meta = json.load(f)

                folder_map = {}       # {id: name}
                parent_map = {}       # {id: parent_id}

                def flatten_folders(folders, parent_id=None):
                    for folder in folders:
                        fid = folder.get('id')
                        fname = folder.get('name')
                        if fid and fname:
                            folder_map[fid] = fname
                            if parent_id:
                                parent_map[fid] = parent_id
                        children = folder.get('children', [])
                        if children and fid:
                            flatten_folders(children, parent_id=fid)

                folders = lib_meta.get('folders', [])
                flatten_folders(folders)

                if folder_map:
                    log(f"  已加载 {len(folder_map)} 个 Eagle 文件夹")

                    # 读取图片的 metadata.json，获取文件夹 ID
                    for p in paths:
                        info_dir = Path(p).parent
                        if not info_dir.name.endswith('.info'):
                            continue

                        img_meta_file = info_dir / "metadata.json"
                        if not img_meta_file.exists():
                            continue

                        try:
                            with open(img_meta_file, 'r', encoding='utf-8') as f:
                                img_meta = json.load(f)
                        except Exception:
                            continue

                        folder_ids = img_meta.get('folders', [])
                        if not folder_ids:
                            continue

                        folder_id = folder_ids[0]
                        if folder_id not in folder_map:
                            continue

                        # 从当前文件夹向上找，找到第一个以年份开头的文件夹名
                        current_id = folder_id
                        visited = set()
                        while current_id and current_id not in visited:
                            visited.add(current_id)
                            name = folder_map.get(current_id, '')
                            if YEAR_PATTERN.match(name):
                                log(f"  活动名(Eagle年份匹配): '{name}'")
                                return name
                            current_id = parent_map.get(current_id)

                        # 没有找到年份开头的，记住直接文件夹名作为备选
                        direct_name = folder_map.get(folder_id, '')
                        if direct_name:
                            # 2. Eagle 没找到年份匹配，尝试手动映射
                            for p2 in paths:
                                filename = Path(p2).name
                                if filename in mapping:
                                    log(f"  活动名(映射文件): '{mapping[filename]}'")
                                    return mapping[filename]
                            # 3. 映射也没有，返回直接文件夹名
                            log(f"  文件夹名(无年份匹配): '{direct_name}'")
                            return direct_name

            except Exception as e:
                err(f"  无法读取库 metadata.json: {e}")

    # 4. Eagle 文件夹检测失败，尝试手动映射
    for p in paths:
        filename = Path(p).name
        if filename in mapping:
            log(f"  活动名(映射文件): '{mapping[filename]}'")
            return mapping[filename]

    log("  未找到匹配的文件夹或映射")
    return "Activity"


def delete_all_slides(prs):
    """正确删除所有幻灯片。"""
    sldIdLst = prs.slides._sldIdLst
    R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    for sldId in list(sldIdLst):
        rId = sldId.get(f'{R_NS}id')
        if rId:
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass
        sldIdLst.remove(sldId)


def get_pic_placeholders(layout):
    """从版式中提取图片占位符位置和属性。"""
    placeholders = []
    for ph in layout.placeholders:
        ph_node = ph._element.find(f'.//{{{P_NS}}}ph')
        if ph_node is not None and ph_node.get('type') == 'pic':
            placeholders.append({
                'idx': int(ph_node.get('idx', '0')),
                'left': ph.left, 'top': ph.top,
                'width': ph.width, 'height': ph.height,
                'ph_attrs': dict(ph_node.attrib),
            })
    placeholders.sort(key=lambda p: p['idx'])
    return placeholders


def add_cover_image(slide, img_path, ph_info):
    """
    Contain 自适应模式：图片完整显示，不裁切，等比缩放居中放置。
    自动处理 EXIF 方向纠正 + MPO 等不支持的格式转换。
    """
    import tempfile
    from PIL import ImageOps

    MARGIN = Inches(0.02)

    # 打开图片，纠正 EXIF 方向（物理旋转像素），统一转为 RGB
    actual_path = img_path
    temp_file = None
    try:
        with PILImage.open(img_path) as pil:
            # exif_transpose 自动根据 EXIF 方向标记旋转图片
            pil = ImageOps.exif_transpose(pil)
            orig_w, orig_h = pil.size

            # 始终保存为临时 JPEG（解决 MPO/HEIF 等格式问题 + 固化旋转结果）
            temp_file = tempfile.NamedTemporaryFile(suffix='.jpg', delete=False)
            temp_file.close()
            rgb = pil.convert('RGB')
            rgb.save(temp_file.name, 'JPEG', quality=95)
            actual_path = temp_file.name
            orig_w, orig_h = rgb.size
    except Exception as e:
        err(f"  无法读取图片 {img_path}: {e}")
        return

    a_l = ph_info['left'] + MARGIN
    a_t = ph_info['top'] + MARGIN
    a_w = ph_info['width'] - MARGIN * 2
    a_h = ph_info['height'] - MARGIN * 2

    # Contain：等比缩放居中，不裁切
    if orig_w > 0 and orig_h > 0 and a_w > 0 and a_h > 0:
        ratio_img = orig_w / orig_h
        ratio_area = a_w / a_h
        if ratio_img > ratio_area:
            # 图片更宽 → 以宽度为基准
            pic_w = a_w
            pic_h = int(a_w / ratio_img)
        else:
            # 图片更高 → 以高度为基准
            pic_h = a_h
            pic_w = int(a_h * ratio_img)
        pic_left = a_l + (a_w - pic_w) // 2
        pic_top = a_t + (a_h - pic_h) // 2
    else:
        pic_w, pic_h = a_w, a_h
        pic_left, pic_top = a_l, a_t

    # 添加图片（contain 尺寸和居中位置，用转换后的路径）
    pic = slide.shapes.add_picture(actual_path, pic_left, pic_top, pic_w, pic_h)
    el = pic._element

    # 注入 <p:ph> 让 PowerPoint 识别为占位符填充
    nvPicPr = el.find(f'{{{P_NS}}}nvPicPr')
    if nvPicPr is not None:
        for old in nvPicPr.findall(f'{{{P_NS}}}nvPr'):
            nvPicPr.remove(old)
        new_nvPr = etree.SubElement(nvPicPr, f'{{{P_NS}}}nvPr')
        ph = etree.SubElement(new_nvPr, f'{{{P_NS}}}ph')
        for k, v in ph_info['ph_attrs'].items():
            if not k.startswith('{'):
                ph.set(k, v)
        ph.set('type', 'pic')
        ph.set('idx', str(ph_info['idx']))
        # 重排子元素
        cNvPr = nvPicPr.find(f'{{{P_NS}}}cNvPr')
        cNvPicPr = nvPicPr.find(f'{{{P_NS}}}cNvPicPr')
        for child in list(nvPicPr):
            nvPicPr.remove(child)
        if cNvPr is not None: nvPicPr.append(cNvPr)
        if cNvPicPr is not None: nvPicPr.append(cNvPicPr)
        nvPicPr.append(new_nvPr)

    # 清理临时文件
    if temp_file and os.path.exists(temp_file.name):
        try:
            os.unlink(temp_file.name)
        except Exception:
            pass

    return pic


def clear_shapes(slide):
    """清除版式继承的所有占位符形状。"""
    spTree = slide.shapes._spTree
    for shape in list(slide.shapes):
        try:
            spTree.remove(shape._element)
        except Exception:
            pass


def add_footer(slide, text, prs):
    """在页面底部添加白色大字页脚。"""
    try:
        sw = prs.slide_width
        sh = prs.slide_height

        txBox = slide.shapes.add_textbox(0, int(sh - Inches(0.4)), int(sw), Inches(0.35))
        tf = txBox.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(14)
        p.font.name = 'Arial'
        p.font.bold = True
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        p.alignment = PP_ALIGN.CENTER

        log(f"  [页脚] '{text}'")
    except Exception as e:
        err(f"  [页脚] 失败: {e}")


def add_smart_slide(prs, image_paths):
    """
    智能排版引擎：根据图片数量和横竖方向自动选择最优布局。
    2张: 全竖=左右 / 全横=上下 / 混合=竖左横右
    3张: 1竖+2横=左大右叠 / 2竖+1横=横图居中竖图左右 / 3竖=横排 / 3横=左主右叠
    4张: 1竖+3横=左大右三 / 全同=2x2田字 / 2竖+2横=左竖右横
    5张: 1竖+4横=左大右2x2 / 1横+4竖=上大下排 / 其他=2+3
    6张: 2x3网格 / 7-9张: 3x3网格 / 10+: 自适应网格
    """
    import math
    from PIL import ImageOps

    n = len(image_paths)

    # --- 读取每张图片的 EXIF 纠正后宽高比和横竖 ---
    img_info = []
    for img_path in image_paths:
        try:
            with PILImage.open(img_path) as pil:
                pil = ImageOps.exif_transpose(pil)
                w, h = pil.size
                ratio = w / h if h > 0 else 1.5
                img_info.append({'ratio': ratio, 'portrait': h > w})
        except Exception:
            img_info.append({'ratio': 1.5, 'portrait': False})

    n_p = sum(1 for ii in img_info if ii['portrait'])
    n_l = n - n_p

    # 选占位符最少的版式
    layout = min(prs.slide_layouts, key=lambda l: len(list(l.placeholders)))
    slide = prs.slides.add_slide(layout)
    clear_shapes(slide)

    sw = prs.slide_width
    sh = prs.slide_height
    SIDE = Inches(0.05)
    TOP  = Inches(0.05)
    BOT  = Inches(0.45)
    GAP  = Inches(0.04)

    AW = int(sw - SIDE * 2)   # available width
    AH = int(sh - TOP - BOT)  # available height

    # ========== 计算 placements ==========
    P = []  # each: {left, top, width, height}
    img_order = None  # 图片重排顺序（仅用于需要调整的情况）

    if n == 1:
        P = [{'l': SIDE, 't': TOP, 'w': AW, 'h': AH}]

    elif n == 2:
        if n_p == 2:
            # 全竖: 左右对半
            cw = (AW - GAP) // 2
            for c in range(2):
                P.append({'l': SIDE + c * (cw + GAP), 't': TOP, 'w': cw, 'h': AH})
        elif n_l == 2:
            # 全横: 上下对半
            ch = (AH - GAP) // 2
            for r in range(2):
                P.append({'l': SIDE, 't': TOP + r * (ch + GAP), 'w': AW, 'h': ch})
        else:
            # 1竖+1横: 竖左横右
            pw = int(AW * img_info[0]['ratio'] / (img_info[0]['ratio'] + img_info[1]['ratio']))
            pw = max(pw, int(AW * 0.38))
            pw = min(pw, int(AW * 0.45))
            if img_info[0]['portrait']:
                P.append({'l': SIDE, 't': TOP, 'w': pw, 'h': AH})
                P.append({'l': SIDE + pw + GAP, 't': TOP, 'w': AW - pw - GAP, 'h': AH})
            else:
                lw = AW - pw - GAP
                P.append({'l': SIDE, 't': TOP, 'w': lw, 'h': AH})
                P.append({'l': SIDE + lw + GAP, 't': TOP, 'w': pw, 'h': AH})

    elif n == 3:
        if n_p == 1:
            # 1竖+2横: 竖图左大主图，右侧2横图上下叠放
            p_idx = next(i for i in range(3) if img_info[i]['portrait'])
            l_idxs = [i for i in range(3) if not img_info[i]['portrait']]
            pw = int(AH * img_info[p_idx]['ratio'])
            pw = max(pw, int(AW * 0.38))
            rw = AW - pw - GAP
            rx = SIDE + pw + GAP
            P.append({'l': SIDE, 't': TOP, 'w': pw, 'h': AH})
            # 右侧2横图按比例分高度
            r1, r2 = img_info[l_idxs[0]]['ratio'], img_info[l_idxs[1]]['ratio']
            h1 = int(AH * (1.0 / r1)) if r1 > 0 else AH // 2
            h2 = int(AH * (1.0 / r2)) if r2 > 0 else AH // 2
            tot = h1 + h2
            h1 = int(AH * h1 / tot) if tot > 0 else AH // 2
            h2 = AH - h1 - GAP
            P.append({'l': rx, 't': TOP, 'w': rw, 'h': h1})
            P.append({'l': rx, 't': TOP + h1 + GAP, 'w': rw, 'h': h2})
            img_order = [p_idx, l_idxs[0], l_idxs[1]]
            log("  排版: 1竖+2横 → 左大右叠")
        elif n_p == 2:
            # 2竖+1横: 横图居中，2张竖图左右平铺
            # 找出横图和竖图的索引
            l_idx = next(i for i in range(3) if not img_info[i]['portrait'])
            p_idxs = [i for i in range(3) if img_info[i]['portrait']]
            r_l = img_info[l_idx]['ratio']
            r_p0 = img_info[p_idxs[0]]['ratio']
            r_p1 = img_info[p_idxs[1]]['ratio']
            # 数学推导：竖图高=AH，宽=AH×ratio；横图高=H，宽=H×r_l
            # 总宽 = AH*r_p0 + H*r_l + AH*r_p1 + 2*GAP = AW
            # H = (AW - 2*GAP - AH*(r_p0+r_p1)) / r_l
            center_h = (AW - 2 * GAP - AH * (r_p0 + r_p1)) / r_l
            center_h = int(center_h)
            center_h = max(center_h, int(AH * 0.45))
            center_h = min(center_h, AH)
            center_w = int(center_h * r_l)
            pw0 = int(AH * r_p0)
            pw1 = int(AH * r_p1)
            # 如果竖图总宽+横图宽超过页面，按比例缩放
            total_w = pw0 + center_w + pw1 + 2 * GAP
            if total_w > AW:
                scale = AW / total_w
                pw0 = int(pw0 * scale)
                pw1 = int(pw1 * scale)
                center_w = AW - pw0 - pw1 - 2 * GAP
                center_h = int(center_w / r_l) if r_l > 0 else AH
                center_h = min(center_h, AH)
            # 左竖图
            P.append({'l': SIDE, 't': TOP, 'w': pw0, 'h': AH})
            # 中间横图（垂直居中）
            cy = TOP + (AH - center_h) // 2
            P.append({'l': SIDE + pw0 + GAP, 't': cy, 'w': center_w, 'h': center_h})
            # 右竖图
            P.append({'l': SIDE + pw0 + GAP + center_w + GAP, 't': TOP, 'w': pw1, 'h': AH})
            img_order = [p_idxs[0], l_idx, p_idxs[1]]
            log("  排版: 2竖+1横 → 横图居中，竖图左右")
        elif n_p == 3:
            # 3竖: 横向等分
            cw = (AW - GAP * 2) // 3
            for c in range(3):
                P.append({'l': SIDE + c * (cw + GAP), 't': TOP, 'w': cw, 'h': AH})
            log("  排版: 3竖 → 横排并列")
        else:
            # 3横: 左边1张主图，右边2张上下堆叠
            lw = int(AW * 0.55)
            rw = AW - lw - GAP
            rx = SIDE + lw + GAP
            P.append({'l': SIDE, 't': TOP, 'w': lw, 'h': AH})
            # 右侧2横图按比例分高度
            r1, r2 = img_info[1]['ratio'], img_info[2]['ratio']
            h1 = int(AH * (1.0 / r1)) if r1 > 0 else AH // 2
            h2 = int(AH * (1.0 / r2)) if r2 > 0 else AH // 2
            tot = h1 + h2
            h1 = int(AH * h1 / tot) if tot > 0 else AH // 2
            h2 = AH - h1 - GAP
            P.append({'l': rx, 't': TOP, 'w': rw, 'h': h1})
            P.append({'l': rx, 't': TOP + h1 + GAP, 'w': rw, 'h': h2})
            log("  排版: 3横 → 左主右叠")

    elif n == 4:
        if n_p == 1:
            # 1竖+3横: 竖图左侧主图，右侧3横图竖排
            p_idx = next(i for i in range(4) if img_info[i]['portrait'])
            l_idxs = [i for i in range(4) if not img_info[i]['portrait']]
            pw = int(AH * img_info[p_idx]['ratio'])
            pw = max(pw, int(AW * 0.38))
            rw = AW - pw - GAP
            rx = SIDE + pw + GAP
            P.append({'l': SIDE, 't': TOP, 'w': pw, 'h': AH})
            ch = (AH - GAP * 2) // 3
            for r in range(3):
                P.append({'l': rx, 't': TOP + r * (ch + GAP), 'w': rw, 'h': ch})
            img_order = [p_idx] + l_idxs
            log("  排版: 1竖+3横 → 左大右三")
        elif n_p == 3:
            # 3竖+1横: 横图下方全宽，上方3竖图横排
            l_idx = next(i for i in range(4) if not img_info[i]['portrait'])
            p_idxs = [i for i in range(4) if img_info[i]['portrait']]
            bot_h = int(AH * 0.40)
            top_h = AH - bot_h - GAP
            cw = (AW - GAP * 2) // 3
            for c in range(3):
                P.append({'l': SIDE + c * (cw + GAP), 't': TOP, 'w': cw, 'h': top_h})
            P.append({'l': SIDE, 't': TOP + top_h + GAP, 'w': AW, 'h': bot_h})
            img_order = p_idxs + [l_idx]
            log("  排版: 3竖+1横 → 上三下大")
        elif n_p == 0 or n_p == 4:
            # 全横或全竖: 2x2 田字格
            cw = (AW - GAP) // 2
            ch = (AH - GAP) // 2
            for r in range(2):
                for c in range(2):
                    P.append({'l': SIDE + c * (cw + GAP),
                              't': TOP + r * (ch + GAP), 'w': cw, 'h': ch})
            log("  排版: 全同向 → 2x2田字")
        else:
            # 2竖+2横: 左侧2竖图上下叠放，右侧2横图上下叠放
            p_idxs = [i for i in range(4) if img_info[i]['portrait']]
            l_idxs = [i for i in range(4) if not img_info[i]['portrait']]
            lw = int(AW * 0.42)
            rw = AW - lw - GAP
            rx = SIDE + lw + GAP
            ch = (AH - GAP) // 2
            P.append({'l': SIDE, 't': TOP, 'w': lw, 'h': ch})
            P.append({'l': SIDE, 't': TOP + ch + GAP, 'w': lw, 'h': ch})
            P.append({'l': rx, 't': TOP, 'w': rw, 'h': ch})
            P.append({'l': rx, 't': TOP + ch + GAP, 'w': rw, 'h': ch})
            img_order = p_idxs + l_idxs
            log("  排版: 2竖+2横 → 左竖右横")

    elif n == 5:
        if n_p == 1:
            # 1竖+4横: 左侧1大竖图，右侧4张2x2方阵
            p_idx = next(i for i in range(5) if img_info[i]['portrait'])
            l_idxs = [i for i in range(5) if not img_info[i]['portrait']]
            pw = int(AH * img_info[p_idx]['ratio'])
            pw = max(pw, int(AW * 0.38))
            rw = AW - pw - GAP
            rx = SIDE + pw + GAP
            P.append({'l': SIDE, 't': TOP, 'w': pw, 'h': AH})
            cw = (rw - GAP) // 2
            ch = (AH - GAP) // 2
            for r in range(2):
                for c in range(2):
                    P.append({'l': rx + c * (cw + GAP),
                              't': TOP + r * (ch + GAP), 'w': cw, 'h': ch})
            img_order = [p_idx] + l_idxs
            log("  排版: 1竖+4横 → 左大右2x2")
        elif n_l == 1:
            # 1横+4竖: 上方1大横图，下方4竖图一字排开
            l_idx = next(i for i in range(5) if not img_info[i]['portrait'])
            p_idxs = [i for i in range(5) if img_info[i]['portrait']]
            top_h = int(AH * 0.45)
            bh = AH - top_h - GAP
            by = TOP + top_h + GAP
            P.append({'l': SIDE, 't': TOP, 'w': AW, 'h': top_h})
            cw = (AW - GAP * 3) // 4
            for c in range(4):
                P.append({'l': SIDE + c * (cw + GAP), 't': by, 'w': cw, 'h': bh})
            img_order = [l_idx] + p_idxs
            log("  排版: 1横+4竖 → 上大下排")
        else:
            # 无主次: 2+3 布局（上2下3）
            top_h = int(AH * 0.45)
            bh = AH - top_h - GAP
            by = TOP + top_h + GAP
            cw2 = (AW - GAP) // 2
            for c in range(2):
                P.append({'l': SIDE + c * (cw2 + GAP), 't': TOP, 'w': cw2, 'h': top_h})
            cw3 = (AW - GAP * 2) // 3
            for c in range(3):
                P.append({'l': SIDE + c * (cw3 + GAP), 't': by, 'w': cw3, 'h': bh})
            log("  排版: 2+3 布局")

    else:
        # 6+ 张: 固定网格布局
        # 6张=2行3列, 7-9张=3行3列, 10+=自适应
        if n <= 6:
            cols, rows = 3, 2
        elif n <= 9:
            cols, rows = 3, 3
        else:
            import math as m
            cols = m.ceil(m.sqrt(n))
            rows = m.ceil(n / cols)

        cw = (AW - GAP * (cols - 1)) // cols

        # 行高按比例分配
        row_weights = []
        for r in range(rows):
            rr = []
            for c in range(cols):
                idx = r * cols + c
                rr.append(img_info[idx]['ratio'] if idx < n else 1.5)
            avg_r = sum(rr) / len(rr) if rr else 1.5
            row_weights.append(1.0 / avg_r if avg_r > 0 else 1.0)
        tw = sum(row_weights)
        uh = AH - GAP * (rows - 1)
        rh = [int(uh * w / tw) for w in row_weights]

        for idx in range(n):
            r, c = idx // cols, idx % cols
            ct = TOP + sum(rh[:r]) + GAP * r
            cl = SIDE + c * (cw + GAP)
            P.append({'l': cl, 't': ct, 'w': cw, 'h': rh[r]})
        log(f"  排版: {n}张 → {rows}x{cols}网格")

    # ========== 统一放置图片 ==========
    for i, plc in enumerate(P):
        if i >= n:
            break
        src = img_order[i] if img_order else i
        ph_data = {
            'left': plc['l'], 'top': plc['t'],
            'width': plc['w'], 'height': plc['h'],
            'idx': 200 + i,
            'ph_attrs': {'type': 'pic', 'sz': 'quarter'},
        }
        try:
            add_cover_image(slide, image_paths[src], ph_data)
            log(f"  [{i}←{src}] {Path(image_paths[src]).name}")
        except Exception as e:
            err(f"  填充失败 {image_paths[src]}: {e}")

    return slide


def main(mapping):
    """每次调用处理一批图片 = 一个活动 = 一页 PPT。"""
    if not os.path.exists(TEMPLATE_PATH):
        err(f"模板不存在: {TEMPLATE_PATH}")
        return

    raw = pyperclip.paste()
    paths = [p.strip().strip('"') for p in raw.split('\n') if p.strip()]
    paths = [p for p in paths if os.path.isfile(p)]

    if not paths:
        return

    log(f"收到 {len(paths)} 张图片")

    # 推断活动名称
    activity_name = get_activity_name(paths, mapping)
    log(f"活动名称: {activity_name}")

    # 打开或创建 PPT
    if os.path.exists(OUTPUT_PATH):
        prs = Presentation(OUTPUT_PATH)
        log("追加到现有 PPT")
    else:
        prs = Presentation(TEMPLATE_PATH)
        delete_all_slides(prs)
        log("创建新 PPT")

    count = len(paths)
    if count == 1 or count == 2:
        # 1-2 张：使用模板版式
        layout_name = LAYOUT_MAP.get(count, "1_Image")
        layout = None
        for l in prs.slide_layouts:
            if l.name == layout_name:
                layout = l
                break
        if not layout:
            layout = prs.slide_layouts[0]
            log(f"  未找到版式 '{layout_name}'，使用默认")
        else:
            log(f"  {count}张图片，模板版式: {layout_name}")

        slide = prs.slides.add_slide(layout)
        pic_holders = get_pic_placeholders(layout)
        clear_shapes(slide)

        for i, img_path in enumerate(paths):
            if i >= len(pic_holders):
                break
            if not os.path.isfile(img_path):
                continue
            try:
                add_cover_image(slide, img_path, pic_holders[i])
                log(f"  [{i}] {Path(img_path).name}")
            except Exception as e:
                err(f"  填充失败 {img_path}: {e}")
    else:
        # 3+ 张：智能排版引擎
        log(f"  {count}张图片，智能排版")
        slide = add_smart_slide(prs, paths)

    # 添加页脚
    add_footer(slide, activity_name, prs)

    # 保存
    try:
        prs.save(OUTPUT_PATH)
        log(f"PPT 已更新: {OUTPUT_PATH}")
    except PermissionError:
        err(f"保存失败！请先关闭 PowerPoint 中的 {OUTPUT_PATH}")
    except Exception as e:
        err(f"保存失败: {e}")


# ================= 监听器 =================
if __name__ == "__main__":
    print("=" * 50)
    print("Eagle → PPT 自动填充")
    print("每次在 Eagle 选中图片按 Ctrl+C → 自动生成一页")
    print("=" * 50)

    mapping = load_mapping()
    if mapping:
        print(f"已加载映射: {len(mapping)} 条")

    last_content = ""
    while True:
        try:
            content = pyperclip.paste()
            if content != last_content and "\\" in content:
                paths = [p.strip().strip('"') for p in content.split('\n') if p.strip()]
                if any(os.path.isfile(p) for p in paths):
                    print(f"\n[EVENT] 新批次 ({len(paths)} 张)")
                    main(mapping)
                    print("[EVENT] 完成，继续监听...\n")
                    last_content = content
            time.sleep(1)
        except KeyboardInterrupt:
            print("\n已停止。")
            break
        except Exception as e:
            err(f"监听异常: {e}")
            time.sleep(2)
