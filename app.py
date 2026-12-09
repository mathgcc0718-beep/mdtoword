import io
import math
import os
import random
import shutil
import subprocess
import tempfile

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import streamlit as st
import sympy as sp
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from matplotlib.patches import Arc, Circle, Polygon

# ============================================================
# 基本設定
# ============================================================
st.set_page_config(page_title="數學教材工具箱", page_icon="📐", layout="wide")

x = sp.symbols("x")
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

# 欄寬比例：先存成變數（tuple），避免複製時被誤判格式
EDITOR_RATIO = (2, 1)

DEFAULT_MD = r"""# 一元二次方程式練習

## 一、基本觀念

一元二次方程式的一般式為 $ax^2 + bx + c = 0$，其中 $a \neq 0$。

公式解為：

$$
x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}
$$

判別式 $D = b^2 - 4ac$ 決定根的性質：

| 判別式 | 根的性質 |
| --- | --- |
| $D > 0$ | 兩相異實根 |
| $D = 0$ | 重根 |
| $D < 0$ | 無實根 |

## 二、練習題

1. 因式分解 $x^2 + 5x + 6$
2. 解方程式 $x^2 - 9 = 0$
3. 求 $2x^2 - 3x + 1 = 0$ 的兩根

---

**提示**：先觀察常數項的因數組合。
"""


# ============================================================
# Word 排版：產生 Pandoc 用的「樣板檔」(reference.docx)
# layout = (字型, 字級, 行距, 邊界cm, 是否加頁碼)
# ============================================================
def _set_rfonts(rpr, font):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for att in list(rf.attrib):  # 清掉 theme 字型設定
        del rf.attrib[att]
    rf.set(qn("w:ascii"), "Times New Roman")
    rf.set(qn("w:hAnsi"), "Times New Roman")
    rf.set(qn("w:cs"), "Times New Roman")
    rf.set(qn("w:eastAsia"), font)


def _add_page_number(section):
    p = section.footer.paragraphs[0] if section.footer.paragraphs else section.footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for kind, text in (("begin", None), (None, "PAGE"), ("end", None)):
        r = p.add_run()
        if kind:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._r.append(fc)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = text
            r._r.append(it)


def build_reference_docx(layout, path):
    font, size, line, margin, pagenum = layout
    default = subprocess.run(
        ["pandoc", "--print-default-data-file", "reference.docx"],
        capture_output=True,
        check=True,
    ).stdout
    with open(path, "wb") as f:
        f.write(default)

    doc = Document(path)

    # 預設字型
    dd = doc.styles.element.find(qn("w:docDefaults"))
    if dd is not None:
        rpr = dd.find(qn("w:rPrDefault")).find(qn("w:rPr"))
        _set_rfonts(rpr, font)

    black = RGBColor(0, 0, 0)
    for st_ in doc.styles:
        if st_.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        _set_rfonts(st_.element.get_or_add_rPr(), font)
        name = st_.name
        if name.startswith("Heading"):
            st_.font.color.rgb = black
            st_.font.bold = True
            st_.font.size = Pt({"Heading 1": size + 4, "Heading 2": size + 2}.get(name, size))
            st_.paragraph_format.space_before = Pt(12)
            st_.paragraph_format.space_after = Pt(6)
        elif name in ("Normal", "Body Text", "First Paragraph", "Compact", "Block Text"):
            st_.font.size = Pt(size)
            st_.paragraph_format.line_spacing = line
            st_.paragraph_format.space_before = Pt(0)
            st_.paragraph_format.space_after = Pt(2 if name == "Compact" else 6)

    # 自訂樣式：試卷標題、學生資訊列
    title = doc.styles.add_style("ExamTitle", WD_STYLE_TYPE.PARAGRAPH)
    title.base_style = doc.styles["Normal"]
    _set_rfonts(title.element.get_or_add_rPr(), font)
    title.font.size = Pt(size + 6)
    title.font.bold = True
    title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(6)

    info = doc.styles.add_style("ExamInfo", WD_STYLE_TYPE.PARAGRAPH)
    info.base_style = doc.styles["Normal"]
    _set_rfonts(info.element.get_or_add_rPr(), font)
    info.font.size = Pt(size)
    info.paragraph_format.space_after = Pt(10)

    # 頁面：A4 與邊界
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(margin)
    sec.top_margin = sec.bottom_margin = Cm(margin)
    if pagenum:
        _add_page_number(sec)

    doc.save(path)


# ============================================================
# 共用函式：Pandoc 轉檔（可套用排版樣板，可嵌入圖片）
# ============================================================
@st.cache_data(show_spinner=False)
def markdown_to_docx(md_text: str, layout: tuple, images: tuple = ()) -> bytes:
    """寫入暫存檔 → 呼叫 Pandoc → 讀回 docx 位元組。相同內容會使用快取。
    images：((檔名, png位元組), ...)，供 Markdown 內 ![](檔名) 使用。"""
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "input.md")
        out = os.path.join(tmp, "output.docx")
        ref = os.path.join(tmp, "reference.docx")
        build_reference_docx(layout, ref)
        with open(src, "w", encoding="utf-8") as f:
            f.write(md_text)
        for name, data in images:
            with open(os.path.join(tmp, name), "wb") as f:
                f.write(data)
        result = subprocess.run(
            [
                "pandoc", src, "-f", "markdown", "-t", "docx",
                "--reference-doc", ref,
                "--resource-path", tmp,
                "-o", out,
            ],
            capture_output=True,
            text=True,
            cwd=tmp,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or "Pandoc 轉換失敗")
        with open(out, "rb") as f:
            return f.read()


def safe_filename(name: str, default: str = "document") -> str:
    """移除檔名中不合法的字元，並補上 .docx 副檔名。"""
    name = (name or "").strip() or default
    for ch in '\\/:*?"<>|':
        name = name.replace(ch, "_")
    if name.lower().endswith(".docx"):
        return name
    return name + ".docx"


# ============================================================
# 因式分解出題機函式
# ============================================================
def generate_questions(n):
    """先隨機選兩個根，再展開成題目，答案在出題時就已知。"""
    items = []
    for _ in range(n):
        r1 = random.randint(-9, 9)
        r2 = random.randint(-9, 9)
        expr = sp.expand((x - r1) * (x - r2))
        items.append((sp.latex(expr), sp.latex(sp.factor(expr))))
    return items


def build_markdown(items):
    q_lines = []
    a_lines = []
    for i, (e, fct) in enumerate(items, start=1):
        q_lines.append(f"{i}. 因式分解 ${e}$")
        a_lines.append(f"{i}. ${fct}$")
    q = "\n".join(q_lines)
    a = "\n".join(a_lines)
    return f"# 因式分解練習\n\n{q}\n\n# 參考答案\n\n{a}\n"


# ============================================================
# 三角形三心：幾何與繪圖工具
# ============================================================
K = "black"


def _tri_by_angles(angB, angC, base=4.0):
    """B 在原點、C 在 (base,0)，依 ∠B、∠C 算出 A。"""
    B = np.array([0.0, 0.0])
    C = np.array([base, 0.0])
    angA = 180 - angB - angC
    c = base * math.sin(math.radians(angC)) / math.sin(math.radians(angA))
    A = c * np.array([math.cos(math.radians(angB)), math.sin(math.radians(angB))])
    return A, B, C


def _circumcenter(A, B, C):
    ax, ay = A
    bx, by = B
    cx, cy = C
    d = 2 * (ax * (by - cy) + bx * (cy - ay) + cx * (ay - by))
    ux = ((ax**2 + ay**2) * (by - cy) + (bx**2 + by**2) * (cy - ay) + (cx**2 + cy**2) * (ay - by)) / d
    uy = ((ax**2 + ay**2) * (cx - bx) + (bx**2 + by**2) * (ax - cx) + (cx**2 + cy**2) * (bx - ax)) / d
    return np.array([ux, uy])


def _incenter(A, B, C):
    a = np.linalg.norm(B - C)
    b = np.linalg.norm(A - C)
    c = np.linalg.norm(A - B)
    return (a * A + b * B + c * C) / (a + b + c)


def _inradius(A, B, C):
    a = np.linalg.norm(B - C)
    b = np.linalg.norm(A - C)
    c = np.linalg.norm(A - B)
    s = (a + b + c) / 2
    area = abs((B - A)[0] * (C - A)[1] - (B - A)[1] * (C - A)[0]) / 2
    return area / s


def _canvas(pts, pad=0.7, w=3.0):
    pts = np.array(pts)
    x0, y0 = pts.min(axis=0) - pad
    x1, y1 = pts.max(axis=0) + pad
    h = min(max(w * (y1 - y0) / (x1 - x0), 1.6), 3.6)
    fig, ax = plt.subplots(figsize=(w, h))
    ax.set_xlim(x0, x1)
    ax.set_ylim(y0, y1)
    ax.set_aspect("equal")
    ax.axis("off")
    return fig, ax


def _png(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=200, bbox_inches="tight", pad_inches=0.05, facecolor="white")
    plt.close(fig)
    return buf.getvalue()


def _tri(ax, A, B, C):
    ax.add_patch(Polygon([A, B, C], closed=True, fill=False, ec=K, lw=1.6))


def _seg(ax, P, Q, ls="-", lw=1.0):
    ax.plot([P[0], Q[0]], [P[1], Q[1]], color=K, lw=lw, ls=ls)


def _dot(ax, P):
    ax.plot(*P, "o", color=K, ms=3.2)


def _text(ax, P, t, fs=11):
    ax.text(P[0], P[1], t, fontsize=fs, ha="center", va="center")


def _vlab(ax, P, t, ref, off=0.32):
    """頂點標籤：往遠離 ref 的方向放。"""
    d = np.array(P) - np.array(ref)
    n = np.linalg.norm(d)
    d = d / n if n > 1e-9 else np.array([0.0, 1.0])
    _text(ax, np.array(P) + d * off, t)


def _free_label(ax, P, targets, t, off=0.3):
    """內部點（O、I、G）的標籤：放在離所有連線最遠的方向。"""
    dirs = [math.atan2(q[1] - P[1], q[0] - P[0]) for q in targets]
    best, best_gap = 0, -1
    for deg in range(0, 360, 15):
        th = math.radians(deg)
        gap = min(abs((th - d + math.pi) % (2 * math.pi) - math.pi) for d in dirs) if dirs else 3
        if gap > best_gap:
            best, best_gap = th, gap
    _text(ax, (P[0] + off * math.cos(best), P[1] + off * math.sin(best)), t)


def _arc(ax, V, P, Q, text, r=0.5):
    """在頂點 V 畫 ∠PVQ 的小弧並標示度數。"""
    a1 = math.degrees(math.atan2(P[1] - V[1], P[0] - V[0]))
    a2 = math.degrees(math.atan2(Q[1] - V[1], Q[0] - V[0]))
    d = (a2 - a1) % 360
    if d > 180:
        a1, d = a2, 360 - d
    ax.add_patch(Arc(V, 2 * r, 2 * r, theta1=a1, theta2=a1 + d, color=K, lw=0.9))
    mid = math.radians(a1 + d / 2)
    ax.text(V[0] + (r + 0.32) * math.cos(mid), V[1] + (r + 0.32) * math.sin(mid), text,
            fontsize=9, ha="center", va="center")


def _right_mark(ax, C, d1, d2, s=0.25):
    d1 = np.array(d1) / np.linalg.norm(d1)
    d2 = np.array(d2) / np.linalg.norm(d2)
    p1, p2, p3 = C + d1 * s, C + (d1 + d2) * s, C + d2 * s
    ax.plot([p1[0], p2[0], p3[0]], [p1[1], p2[1], p3[1]], color=K, lw=0.9)


# ---------------- 圖形：外心 ----------------
def fig_oc_acute(a, b, c):
    A, B, C = _tri_by_angles(b, c)
    O = _circumcenter(A, B, C)
    fig, ax = _canvas([A, B, C, O])
    _tri(ax, A, B, C)
    _seg(ax, O, B)
    _seg(ax, O, C)
    _dot(ax, O)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    _free_label(ax, O, [A, B, C], "O")
    _arc(ax, A, B, C, f"{a}°", r=0.45)
    return _png(fig)


def fig_oc_two(b, c):
    A, B, C = _tri_by_angles(b, c)
    O = _circumcenter(A, B, C)
    fig, ax = _canvas([A, B, C, O])
    _tri(ax, A, B, C)
    for P in (A, B, C):
        _seg(ax, O, P, ls="--")
    _dot(ax, O)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    _free_label(ax, O, [A, B, C], "O")
    _arc(ax, B, C, A, f"{b}°", r=0.55)
    _arc(ax, C, A, B, f"{c}°", r=0.55)
    return _png(fig)


def fig_oc_obtuse(b, c):
    A, B, C = _tri_by_angles(b, c)
    O = _circumcenter(A, B, C)
    fig, ax = _canvas([A, B, C, O])
    _tri(ax, A, B, C)
    _seg(ax, O, A, ls="--")
    _seg(ax, O, C, ls="--")
    _dot(ax, O)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    _free_label(ax, O, [A, C], "O")
    _arc(ax, B, A, C, f"{b}°", r=0.45)
    return _png(fig)


def fig_oc_right(a, b):
    """C 在原點，AC=a 為鉛直股，BC=b 為水平股；畫出外接圓。"""
    s = 3.0 / max(a, b)
    C = np.array([0.0, 0.0])
    A = np.array([0.0, a * s])
    B = np.array([b * s, 0.0])
    O = (A + B) / 2
    R = np.linalg.norm(A - B) / 2
    fig, ax = _canvas([O - R, O + R, C], pad=0.5)
    ax.add_patch(Circle(O, R, fill=False, ec=K, lw=1.0))
    _tri(ax, A, B, C)
    _dot(ax, O)
    _vlab(ax, A, "A", O, 0.3)
    _vlab(ax, B, "B", O, 0.3)
    _vlab(ax, C, "C", O, 0.3)
    _free_label(ax, O, [A, B, C], "O", 0.28)
    _right_mark(ax, C, (1, 0), (0, 1))
    _text(ax, (-0.3, A[1] / 2), f"{a}", 10)
    _text(ax, (B[0] / 2, -0.3), f"{b}", 10)
    return _png(fig)


# ---------------- 圖形：內心 ----------------
def fig_ic_right(a, b, c):
    s = 3.0 / max(a, b)
    C = np.array([0.0, 0.0])
    A = np.array([0.0, a * s])
    B = np.array([b * s, 0.0])
    r = (a + b - c) / 2 * s
    I = np.array([r, r])
    fig, ax = _canvas([A, B, C], pad=0.6)
    ax.add_patch(Circle(I, r, fill=False, ec=K, lw=1.0))
    _tri(ax, A, B, C)
    _dot(ax, I)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen, 0.3)
    _free_label(ax, I, [], "I", 0.3)
    _right_mark(ax, C, (1, 0), (0, 1))
    _text(ax, (-0.3, A[1] / 2), f"{a}", 10)
    _text(ax, (B[0] / 2, -0.3), f"{b}", 10)
    return _png(fig)


def fig_ic_iso(l, m, h):
    s = 1.8 / m
    B = np.array([-m * s, 0.0])
    C = np.array([m * s, 0.0])
    A = np.array([0.0, h * s])
    r = m * h / (l + m) * s
    I = np.array([0.0, r])
    fig, ax = _canvas([A, B, C], pad=0.7)
    ax.add_patch(Circle(I, r, fill=False, ec=K, lw=1.0))
    _tri(ax, A, B, C)
    _dot(ax, I)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen, 0.3)
    _free_label(ax, I, [], "I", 0.3)
    _text(ax, ((A + B) / 2 + np.array([-0.55, 0.05])), f"{l}", 10)
    _text(ax, ((A + C) / 2 + np.array([0.55, 0.05])), f"{l}", 10)
    _text(ax, (0.0, -0.35), f"{2 * m}", 10)
    return _png(fig)


def fig_ic_bic(value, mode, b, c):
    """mode='A'：標示 ∠A；mode='I'：標示 ∠BIC。"""
    A, B, C = _tri_by_angles(b, c)
    I = _incenter(A, B, C)
    fig, ax = _canvas([A, B, C])
    _tri(ax, A, B, C)
    _seg(ax, I, B)
    _seg(ax, I, C)
    _dot(ax, I)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    if mode == "A":
        _free_label(ax, I, [B, C], "I")
        _arc(ax, A, B, C, f"{value}°", r=0.45)
    else:
        _free_label(ax, I, [B, C], "I", 0.28)
        _arc(ax, I, B, C, f"{value}°", r=0.3)
    return _png(fig)


def fig_ic_generic():
    A, B, C = _tri_by_angles(62, 58)
    I = _incenter(A, B, C)
    r = _inradius(A, B, C)
    fig, ax = _canvas([A, B, C])
    ax.add_patch(Circle(I, r, fill=False, ec=K, lw=1.0))
    _tri(ax, A, B, C)
    _dot(ax, I)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    foot = np.array([I[0], 0.0])
    _seg(ax, I, foot, ls="--")
    _text(ax, (I[0] + 0.22, r / 2), "r", 10)
    _text(ax, (I[0] - 0.28, I[1] + 0.12), "I", 11)
    return _png(fig)


# ---------------- 圖形：重心 ----------------
def fig_cg_median(ad):
    A, B, C = _tri_by_angles(55, 60)
    D = (B + C) / 2
    G = (A + B + C) / 3
    fig, ax = _canvas([A, B, C])
    _tri(ax, A, B, C)
    _seg(ax, A, D)
    _dot(ax, G)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    _text(ax, D + np.array([0.0, -0.3]), "D")
    _free_label(ax, G, [A, D], "G", 0.28)
    mid = (A + D) / 2
    _text(ax, mid + np.array([-0.82, 0.0]), f"AD={ad}", 9)
    return _png(fig)


def fig_cg_right(a, b):
    s = 3.0 / max(a, b)
    C = np.array([0.0, 0.0])
    A = np.array([0.0, a * s])
    B = np.array([b * s, 0.0])
    M = (A + B) / 2
    G = (A + B + C) / 3
    fig, ax = _canvas([A, B, C], pad=0.6)
    _tri(ax, A, B, C)
    _seg(ax, C, M)
    _dot(ax, G)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen, 0.3)
    _vlab(ax, M, "M", cen, 0.3)
    _free_label(ax, G, [C, M], "G", 0.28)
    _right_mark(ax, C, (1, 0), (0, 1))
    _text(ax, (-0.3, A[1] / 2), f"{a}", 10)
    _text(ax, (B[0] / 2, -0.3), f"{b}", 10)
    return _png(fig)


def fig_cg_area(n1="D", n2="E", shade=True):
    A, B, C = _tri_by_angles(55, 65)
    D = (B + C) / 2
    E = (A + C) / 2
    G = (A + B + C) / 3
    fig, ax = _canvas([A, B, C])
    if shade:
        ax.add_patch(Polygon([G, D, C, E], closed=True, fc="#d9d9d9", ec="none"))
    _tri(ax, A, B, C)
    _seg(ax, A, D)
    _seg(ax, B, E)
    _dot(ax, G)
    cen = (A + B + C) / 3
    for P, t in ((A, "A"), (B, "B"), (C, "C")):
        _vlab(ax, P, t, cen)
    _vlab(ax, D, n1, cen, 0.3)
    _vlab(ax, E, n2, cen, 0.3)
    _free_label(ax, G, [A, B, D, E], "G", 0.25)
    return _png(fig)


def fig_cg_para():
    A = np.array([0.8, 2.6])
    B = np.array([0.0, 0.0])
    C = np.array([4.0, 0.0])
    D = A + C - B
    O = (A + C) / 2
    M = (B + C) / 2
    P = (A + B + C) / 3
    fig, ax = _canvas([A, B, C, D])
    ax.add_patch(Polygon([A, B, C, D], closed=True, fill=False, ec=K, lw=1.6))
    _seg(ax, A, C)
    _seg(ax, B, D)
    _seg(ax, A, M)
    _dot(ax, O)
    _dot(ax, P)
    _text(ax, A + np.array([-0.05, 0.3]), "A")
    _text(ax, B + np.array([-0.3, -0.2]), "B")
    _text(ax, C + np.array([0.3, -0.2]), "C")
    _text(ax, D + np.array([0.3, 0.2]), "D")
    _text(ax, M + np.array([0.0, -0.3]), "M")
    _text(ax, O + np.array([0.12, 0.28]), "O")
    _text(ax, P + np.array([-0.05, -0.3]), "P")
    return _png(fig)


# ============================================================
# 三角形三心：題目產生器
# 每題回傳 dict：sec(外心/內心/重心)、q(題目 Markdown)、a(答案)、s(詳解)、fig(PNG 位元組)
# ============================================================
_TRIPLES = [(3, 4, 5), (5, 12, 13), (8, 15, 17), (7, 24, 25)]


def _deg(n):
    return f"{n}^\\circ"


def _fr(p, q=1):
    return sp.latex(sp.Rational(p, q))


def _rand_triple():
    a, b, c = random.choice(_TRIPLES)
    k = random.choice([1, 2, 3]) if (a, b, c) == (3, 4, 5) else random.choice([1, 2])
    a, b, c = a * k, b * k, c * k
    if random.random() < 0.5:
        a, b = b, a
    return a, b, c


def _rand_angles_acute(lo=40, hi=80):
    """回傳三個都在 [lo, hi] 的銳角 (a, b, c)，和為 180。"""
    while True:
        a = random.randint(lo, hi)
        b = random.randint(lo, hi)
        c = 180 - a - b
        if lo <= c <= hi:
            return a, b, c


# ---------- 外心 ----------
def q_oc_right():
    a, b, c = _rand_triple()
    q = (f"直角$\\triangle ABC$中，$\\angle C={_deg(90)}$，$\\overline{{AC}}={a}$，"
         f"$\\overline{{BC}}={b}$，求$\\triangle ABC$的外接圓半徑。")
    s = (f"斜邊$\\overline{{AB}}=\\sqrt{{{a}^2+{b}^2}}={c}$。直角三角形的外心是斜邊中點，"
         f"所以$R={c}\\div 2={_fr(c, 2)}$。")
    return dict(sec="外心", q=q, a=f"$R={_fr(c, 2)}$", s=s, fig=fig_oc_right(a, b))


def q_oc_acute():
    a, b, c = _rand_angles_acute(40, 80)
    q = f"銳角$\\triangle ABC$中，$O$點為外心。若$\\angle A={_deg(a)}$，求$\\angle BOC$的度數。"
    s = f"圓心角是圓周角的 2 倍，$\\angle BOC=2\\angle A=2\\times {_deg(a)}={_deg(2 * a)}$。"
    return dict(sec="外心", q=q, a=f"$\\angle BOC={_deg(2 * a)}$", s=s, fig=fig_oc_acute(a, b, c))


def q_oc_obtuse():
    b = random.choice(range(100, 131, 5))
    rest = 180 - b
    c = random.randint(25, rest - 25)
    q = (f"$\\triangle ABC$中，$\\angle B={_deg(b)}$，$O$點為外心，求$\\angle AOC$的度數。")
    s = (f"$\\angle B$為鈍角，外心在三角形外部，"
         f"$\\angle AOC=360^\\circ-2\\angle B=360^\\circ-{_deg(2 * b)}={_deg(360 - 2 * b)}$。")
    return dict(sec="外心", q=q, a=f"$\\angle AOC={_deg(360 - 2 * b)}$", s=s, fig=fig_oc_obtuse(b, c))


def q_oc_two():
    a, b, c = _rand_angles_acute(40, 80)
    q = (f"銳角$\\triangle ABC$中，$O$點為外心。若$\\angle ABC={_deg(b)}$，$\\angle ACB={_deg(c)}$，"
         f"求$\\angle AOB$與$\\angle BOC$的度數。")
    s = (f"$\\angle BAC=180^\\circ-{_deg(b)}-{_deg(c)}={_deg(a)}$。"
         f"$\\angle AOB=2\\angle C={_deg(2 * c)}$，$\\angle BOC=2\\angle A={_deg(2 * a)}$。")
    ans = f"$\\angle AOB={_deg(2 * c)}$，$\\angle BOC={_deg(2 * a)}$"
    return dict(sec="外心", q=q, a=ans, s=s, fig=fig_oc_two(b, c))


# ---------- 內心 ----------
def q_ic_right():
    a, b, c = _rand_triple()
    r = (a + b - c) // 2
    q = (f"直角$\\triangle ABC$中，$\\angle C={_deg(90)}$，兩股長$\\overline{{AC}}={a}$，"
         f"$\\overline{{BC}}={b}$，求$\\triangle ABC$的內切圓半徑。")
    s = (f"斜邊$\\overline{{AB}}={c}$。直角三角形內切圓半徑 "
         f"$r=\\dfrac{{a+b-c}}{{2}}=\\dfrac{{{a}+{b}-{c}}}{{2}}={r}$。")
    return dict(sec="內心", q=q, a=f"$r={r}$", s=s, fig=fig_ic_right(a, b, c))


_ISO = [(13, 12, 5), (10, 6, 8), (13, 5, 12), (17, 8, 15), (15, 9, 12), (15, 12, 9), (25, 24, 7), (20, 12, 16), (26, 24, 10)]


def q_ic_iso():
    l, m, h = random.choice(_ISO)
    area = m * h
    peri = 2 * l + 2 * m
    r = sp.Rational(2 * area, peri)
    q = (f"等腰$\\triangle ABC$中，$\\overline{{AB}}=\\overline{{AC}}={l}$，$\\overline{{BC}}={2 * m}$，"
         f"求$\\triangle ABC$的內切圓半徑。")
    s = (f"底邊上的高為$\\sqrt{{{l}^2-{m}^2}}={h}$，面積為$\\dfrac{{1}}{{2}}\\times {2 * m}\\times {h}={area}$，"
         f"周長為${peri}$。由面積$=\\dfrac{{1}}{{2}}\\times r\\times$周長，得${area}=\\dfrac{{1}}{{2}}\\times r\\times {peri}$，"
         f"所以$r={sp.latex(r)}$。")
    return dict(sec="內心", q=q, a=f"$r={sp.latex(r)}$", s=s, fig=fig_ic_iso(l, m, h))


def q_ic_bic():
    if random.random() < 0.5:
        a = random.choice(range(40, 81, 2))
        bic = 90 + a // 2
        b = random.randint(45, 75)
        c = 180 - a - b
        while not (30 <= c <= 85):
            b = random.randint(45, 75)
            c = 180 - a - b
        q = f"$I$點為$\\triangle ABC$的內心。若$\\angle A={_deg(a)}$，求$\\angle BIC$的度數。"
        s = f"$\\angle BIC=90^\\circ+\\dfrac{{1}}{{2}}\\angle A=90^\\circ+{_deg(a // 2)}={_deg(bic)}$。"
        return dict(sec="內心", q=q, a=f"$\\angle BIC={_deg(bic)}$", s=s, fig=fig_ic_bic(a, "A", b, c))
    bic = random.choice(range(112, 132, 2))
    a = 2 * (bic - 90)
    b = random.randint(45, 75)
    c = 180 - a - b
    while not (30 <= c <= 85):
        b = random.randint(45, 75)
        c = 180 - a - b
    q = f"$I$點為$\\triangle ABC$的內心。若$\\angle BIC={_deg(bic)}$，求$\\angle A$的度數。"
    s = (f"$\\angle BIC=90^\\circ+\\dfrac{{1}}{{2}}\\angle A$，所以$\\dfrac{{1}}{{2}}\\angle A={_deg(bic)}-90^\\circ={_deg(bic - 90)}$，"
         f"$\\angle A={_deg(a)}$。")
    return dict(sec="內心", q=q, a=f"$\\angle A={_deg(a)}$", s=s, fig=fig_ic_bic(bic, "I", b, c))


def q_ic_area():
    r = random.choice([2, 3, 4, 5])
    peri = random.choice([24, 30, 36, 40, 42, 48])
    area = peri * r // 2
    if random.random() < 0.5:
        q = f"$\\triangle ABC$的周長為${peri}$，內切圓半徑為${r}$，求$\\triangle ABC$的面積。"
        s = f"面積$=\\dfrac{{1}}{{2}}\\times r\\times$周長$=\\dfrac{{1}}{{2}}\\times {r}\\times {peri}={area}$。"
        return dict(sec="內心", q=q, a=f"面積為${area}$", s=s, fig=fig_ic_generic())
    q = f"$\\triangle ABC$的面積為${area}$，周長為${peri}$，求$\\triangle ABC$的內切圓半徑。"
    s = (f"面積$=\\dfrac{{1}}{{2}}\\times r\\times$周長，${area}=\\dfrac{{1}}{{2}}\\times r\\times {peri}$，"
         f"所以$r={r}$。")
    return dict(sec="內心", q=q, a=f"$r={r}$", s=s, fig=fig_ic_generic())


# ---------- 重心 ----------
def q_cg_median():
    n = random.randint(3, 10)
    ad = 3 * n
    q = (f"$G$點為$\\triangle ABC$的重心，$D$點為$\\overline{{BC}}$的中點。"
         f"若$\\overline{{AD}}={ad}$，求$\\overline{{AG}}$與$\\overline{{GD}}$的長度。")
    s = (f"重心到頂點的距離是重心到對邊中點距離的 2 倍，所以$\\overline{{AG}}=\\dfrac{{2}}{{3}}\\times {ad}={2 * n}$，"
         f"$\\overline{{GD}}=\\dfrac{{1}}{{3}}\\times {ad}={n}$。")
    return dict(sec="重心", q=q, a=f"$\\overline{{AG}}={2 * n}$，$\\overline{{GD}}={n}$", s=s, fig=fig_cg_median(ad))


def q_cg_right():
    a, b, c = _rand_triple()
    cm = sp.Rational(c, 2)
    cg = sp.Rational(c, 3)
    q = (f"直角$\\triangle ABC$中，$\\angle C={_deg(90)}$，$\\overline{{AC}}={a}$，$\\overline{{BC}}={b}$，"
         f"$G$點為重心，$M$點為斜邊$\\overline{{AB}}$的中點，求$\\overline{{CM}}$與$\\overline{{CG}}$的長度。")
    s = (f"斜邊$\\overline{{AB}}={c}$。直角三角形斜邊的中線長等於斜邊的一半，所以$\\overline{{CM}}={sp.latex(cm)}$。"
         f"重心在中線上，且$\\overline{{CG}}=\\dfrac{{2}}{{3}}\\overline{{CM}}={sp.latex(cg)}$。")
    return dict(sec="重心", q=q, a=f"$\\overline{{CM}}={sp.latex(cm)}$，$\\overline{{CG}}={sp.latex(cg)}$", s=s, fig=fig_cg_right(a, b))


def q_cg_area():
    if random.random() < 0.5:
        S = random.choice([36, 48, 54, 60, 72, 90, 108])
        q = (f"$G$點為$\\triangle ABC$的重心，$D$、$E$分別為$\\overline{{BC}}$、$\\overline{{AC}}$的中點。"
             f"若$\\triangle ABC$的面積為${S}$，求四邊形$GDCE$（圖中灰色部分）的面積。")
        s = (f"三條中線把三角形分成 6 個面積相等的小三角形，每個面積為${S}\\div 6={S // 6}$。"
             f"四邊形$GDCE$由 2 個小三角形組成，面積為${S // 6}\\times 2={S // 3}$。")
        return dict(sec="重心", q=q, a=f"${S // 3}$", s=s, fig=fig_cg_area("D", "E"))
    n = random.choice([10, 12, 14, 16, 18, 20, 24])
    q = (f"$G$點為$\\triangle ABC$的重心，$M$、$N$分別為$\\overline{{BC}}$、$\\overline{{AC}}$的中點。"
         f"若四邊形$GMCN$（圖中灰色部分）的面積為${n}$，求$\\triangle GBM$與$\\triangle ABC$的面積。")
    s = (f"四邊形$GMCN$是 2 個小三角形，所以每個小三角形面積為${n}\\div 2={n // 2}$，"
         f"$\\triangle GBM={n // 2}$，$\\triangle ABC={n // 2}\\times 6={3 * n}$。")
    return dict(sec="重心", q=q, a=f"$\\triangle GBM={n // 2}$，$\\triangle ABC={3 * n}$", s=s, fig=fig_cg_area("M", "N"))


def q_cg_para():
    p = random.choice([4, 5, 6, 8, 9, 10])
    t = random.choice([10, 15, 20, 24, 30, 36])
    q = (f"平行四邊形$ABCD$的兩對角線$\\overline{{AC}}$、$\\overline{{BD}}$交於$O$點，$M$點是$\\overline{{BC}}$的中點，"
         f"$\\overline{{AM}}$與$\\overline{{BD}}$交於$P$點。(1) 若$\\overline{{OP}}={p}$，求$\\overline{{BO}}$的長度。"
         f"(2) 若$\\triangle ABP$的面積為${t}$，求平行四邊形$ABCD$的面積。")
    s = (f"$\\overline{{AM}}$、$\\overline{{BO}}$都是$\\triangle ABC$的中線，所以$P$是$\\triangle ABC$的重心。"
         f"(1) $\\overline{{BP}}=2\\overline{{OP}}={2 * p}$，$\\overline{{BO}}={2 * p}+{p}={3 * p}$。"
         f"(2) $\\triangle ABP=\\dfrac{{1}}{{3}}\\triangle ABC$，$\\triangle ABC=3\\times {t}={3 * t}$，"
         f"平行四邊形面積為$2\\times {3 * t}={6 * t}$。")
    return dict(sec="重心", q=q, a=f"(1) $\\overline{{BO}}={3 * p}$　(2) ${6 * t}$", s=s, fig=fig_cg_para())


TYPES = {
    "外心": [q_oc_right, q_oc_acute, q_oc_obtuse, q_oc_two],
    "內心": [q_ic_right, q_ic_iso, q_ic_bic, q_ic_area],
    "重心": [q_cg_median, q_cg_right, q_cg_area, q_cg_para],
}


def generate_center_questions(n_oc, n_ic, n_cg):
    """各單元盡量不重複題型，題數超過題型數時再隨機補足。"""
    items = []
    for sec, n in (("外心", n_oc), ("內心", n_ic), ("重心", n_cg)):
        pool = TYPES[sec][:]
        random.shuffle(pool)
        chosen = pool[: min(n, len(pool))]
        while len(chosen) < n:
            chosen.append(random.choice(TYPES[sec]))
        items.extend(f() for f in chosen)
    return items


def _gap_block(cm):
    tw = max(int(cm * 567), 1)
    return ('```{=openxml}\n<w:p><w:pPr><w:spacing w:before="0" w:after="0" '
            f'w:line="{tw}" w:lineRule="exact"/></w:pPr></w:p>\n```\n')


def assemble_center_markdown(items, title, info_line, show_fig, ans_mode, newpage, gap_cm, fig_in):
    """把題目整理成 Markdown，並回傳 (markdown, images)。ans_mode：'不附'、'只列答案'、'含詳解'。"""
    images = []
    out = []
    if title.strip():
        out.append(f'::: {{custom-style="ExamTitle"}}\n{title.strip()}\n:::\n')
    if info_line:
        out.append('::: {custom-style="ExamInfo"}\n班級：＿＿＿＿　座號：＿＿＿＿　姓名：＿＿＿＿＿＿＿　得分：＿＿＿＿\n:::\n')

    cn = ["一", "二", "三"]
    sec_idx = 0
    for sec in ("外心", "內心", "重心"):
        group = [(i, it) for i, it in enumerate(items, start=1) if it["sec"] == sec]
        if not group:
            continue
        out.append(f"## {cn[sec_idx]}、{sec}\n")
        sec_idx += 1
        for i, it in group:
            if show_fig and it.get("fig"):
                fname = f"fig{i}.png"
                images.append((fname, it["fig"]))
                out.append(
                    "| | |\n"
                    f"|{'-' * 60}|{'-' * 24}|\n"
                    f"| **{i}.** {it['q']} | ![]({fname}){{width={fig_in}in}} |\n"
                )
            else:
                out.append(f"**{i}.** {it['q']}\n")
            if gap_cm > 0:
                out.append(_gap_block(gap_cm))

    if ans_mode != "不附" and items:
        if newpage:
            out.append('```{=openxml}\n<w:p><w:r><w:br w:type="page"/></w:r></w:p>\n```\n')
        out.append("## 參考答案\n")
        for i, it in enumerate(items, start=1):
            if ans_mode == "只列答案":
                out.append(f"**{i}.** {it['a']}\n")
            else:
                out.append(f"**{i}.** 答：{it['a']}\\\n解：{it['s']}\n")
    return "\n".join(out), tuple(images)


# ============================================================
# Callback：必須在 widget 建立前修改 session_state
# ============================================================
def send_quiz_to_editor():
    st.session_state.editor_md = st.session_state.quiz_md


def load_uploaded_file():
    f = st.session_state.get("md_upload")
    if f is not None:
        try:
            st.session_state.editor_md = f.getvalue().decode("utf-8")
        except UnicodeDecodeError:
            st.session_state.upload_error = "檔案不是 UTF-8 編碼，請另存為 UTF-8 後再上傳。"


def reset_editor():
    st.session_state.editor_md = DEFAULT_MD


# ============================================================
# 初始化
# ============================================================
st.session_state.setdefault("editor_md", DEFAULT_MD)

st.title("📐 數學教材工具箱")

if shutil.which("pandoc") is None:
    st.error("伺服器找不到 Pandoc，請確認 packages.txt 已設定。")
    st.stop()

# ------------------------------------------------------------
# 側邊欄：Word 排版設定（三個分頁的下載檔都會套用）
# ------------------------------------------------------------
with st.sidebar:
    st.header("🖨️ Word 排版設定")
    st.caption("三個分頁下載的 Word 都會套用這裡的設定。")
    font_name = st.selectbox("中文字型", ["標楷體", "新細明體", "微軟正黑體"], index=0)
    font_size = st.selectbox("字級（pt）", [11, 12, 13, 14], index=1)
    line_sp = st.selectbox("行距", [1.0, 1.15, 1.3, 1.5], index=2)
    margin_cm = st.selectbox("頁面邊界（cm）", [1.5, 2.0, 2.54], index=1)
    page_num = st.checkbox("頁尾加頁碼", value=True)

LAYOUT = (font_name, font_size, line_sp, margin_cm, page_num)

tab_centers, tab_quiz, tab_editor = st.tabs(
    ["🔺 三角形三心出題機", "🎲 因式分解出題機", "📝 Markdown 轉 Word"]
)

# ============================================================
# 分頁零：三角形三心出題機（附圖）
# ============================================================
with tab_centers:
    st.subheader("三角形的外心、內心、重心出題機（題目＋圖形＋答案）")
    st.caption("題目的數字與圖形由同一組資料產生，圖中標示的角度、邊長與題目一致；圖形為示意，不是精確比例。")

    c1, c2, c3 = st.columns(3)
    n_oc = c1.number_input("外心題數", 0, 8, 3, key="n_oc")
    n_ic = c2.number_input("內心題數", 0, 8, 4, key="n_ic")
    n_cg = c3.number_input("重心題數", 0, 8, 3, key="n_cg")

    o1, o2, o3 = st.columns(3)
    exam_title = o1.text_input("試卷標題", "三角形的外心、內心、重心 練習卷", key="tc_title")
    ans_mode = o2.radio("答案", ["含詳解", "只列答案", "不附"], horizontal=True, key="tc_ans")
    gap_cm = o3.slider("每題下方留白（cm）", 0.0, 6.0, 2.0, 0.5, key="tc_gap")

    p1, p2, p3, p4 = st.columns(4)
    show_fig = p1.checkbox("題目附圖", value=True, key="tc_fig")
    info_line = p2.checkbox("加班級座號姓名列", value=True, key="tc_info")
    newpage = p3.checkbox("答案另起新頁", value=True, key="tc_newpage")
    fig_in = p4.slider("圖形寬度（吋）", 1.2, 2.4, 1.7, 0.1, key="tc_figw")

    if st.button("🎲 產生題目", type="primary", key="gen_tc"):
        if n_oc + n_ic + n_cg == 0:
            st.warning("請至少選擇一題。")
        else:
            with st.spinner("出題與畫圖中…"):
                st.session_state.tc_items = generate_center_questions(int(n_oc), int(n_ic), int(n_cg))

    items = st.session_state.get("tc_items")
    if items:
        st.markdown("**預覽**")
        with st.container(height=520, border=True):
            for i, it in enumerate(items, start=1):
                left, right = st.columns([3, 1])
                with left:
                    st.markdown(f"**{i}.**（{it['sec']}）{it['q']}")
                with right:
                    st.image(it["fig"], width=190)
                st.divider()
        if ans_mode != "不附":
            with st.expander("參考答案（預覽）"):
                for i, it in enumerate(items, start=1):
                    st.markdown(f"**{i}.** 答：{it['a']}")
                    if ans_mode == "含詳解":
                        st.markdown(f"解：{it['s']}")

        md_c, imgs_c = assemble_center_markdown(
            items, exam_title, info_line, show_fig, ans_mode, newpage, gap_cm, round(fig_in, 1)
        )
        d1, d2 = st.columns(2)
        with d1:
            try:
                with st.spinner("轉換 Word 中…"):
                    docx_c = markdown_to_docx(md_c, LAYOUT, imgs_c)
                st.download_button(
                    "⬇️ 下載 Word（公式可編輯、圖形已嵌入）",
                    data=docx_c,
                    file_name="三心練習卷.docx",
                    mime=DOCX_MIME,
                    key="dl_centers",
                    type="primary",
                    width="stretch",
                )
            except Exception as e:
                st.error(f"轉檔失敗：{e}")
        with d2:
            st.download_button(
                "⬇️ 下載 Markdown 原始碼",
                data=md_c.encode("utf-8"),
                file_name="三心練習卷.md",
                mime="text/markdown",
                key="dl_centers_md",
                width="stretch",
            )
    else:
        st.info("設定題數後，按「產生題目」。")

# ============================================================
# 分頁一：因式分解出題機
# ============================================================
with tab_quiz:
    st.subheader("因式分解出題機")

    n = st.slider("題數", 5, 50, 10)

    if st.button("產生題目", type="primary"):
        st.session_state.quiz_md = build_markdown(generate_questions(n))

    if "quiz_md" in st.session_state:
        quiz_md = st.session_state.quiz_md

        col1, col2 = st.columns(2)
        with col1:
            st.markdown("**Markdown 原始碼**")
            st.code(quiz_md, language="markdown")
        with col2:
            st.markdown("**預覽**")
            with st.container(height=450, border=True):
                st.markdown(quiz_md)

        b1, b2 = st.columns(2)
        with b1:
            try:
                st.download_button(
                    "⬇️ 下載 Word 試卷（公式可編輯）",
                    data=markdown_to_docx(quiz_md, LAYOUT),
                    file_name="exam.docx",
                    mime=DOCX_MIME,
                    key="dl_quiz",
                    width="stretch",
                )
            except RuntimeError as e:
                st.error(f"轉檔失敗：{e}")
        with b2:
            st.button(
                "✏️ 送到 Markdown 編輯器修改",
                on_click=send_quiz_to_editor,
                width="stretch",
            )
        st.caption("按下「送到編輯器」後，請點上方「📝 Markdown 轉 Word」分頁繼續編輯。")

# ============================================================
# 分頁二：Markdown 轉 Word（支援數學公式）
# ============================================================
with tab_editor:
    st.subheader("Markdown 轉 Word（支援數學公式）")

    with st.expander("📂 上傳 .md 檔／重設內容"):
        st.file_uploader(
            "上傳 Markdown 檔案（會取代目前內容）",
            type=["md", "markdown", "txt"],
            key="md_upload",
            on_change=load_uploaded_file,
        )
        if "upload_error" in st.session_state:
            st.error(st.session_state.pop("upload_error"))
        st.button("↺ 恢復預設範例", on_click=reset_editor)

    col_in, col_out = st.columns(2)

    with col_in:
        st.markdown("**輸入區**")
        st.text_area(
            "Markdown 內容",
            key="editor_md",
            height=500,
            label_visibility="collapsed",
        )
        st.caption("輸入後按 Ctrl + Enter（Mac：⌘ + Enter）或點擊輸入框外，預覽即更新。")

    with col_out:
        st.markdown("**預覽區**")
        with st.container(height=500, border=True):
            st.markdown(st.session_state.editor_md)

    st.divider()

    md_text = st.session_state.editor_md
    c1, c2 = st.columns(EDITOR_RATIO, vertical_alignment="bottom")
    with c1:
        fname = st.text_input("Word 檔名", value="document")
    with c2:
        if md_text.strip():
            try:
                with st.spinner("轉換中…"):
                    docx_bytes = markdown_to_docx(md_text, LAYOUT)
                st.download_button(
                    "⬇️ 轉成 Word 下載",
                    data=docx_bytes,
                    file_name=safe_filename(fname),
                    mime=DOCX_MIME,
                    key="dl_editor",
                    type="primary",
                    width="stretch",
                )
            except RuntimeError as e:
                st.error(f"轉檔失敗：{e}")
        else:
            st.info("請先在左側輸入內容")

    with st.expander("💡 數學公式語法提示"):
        st.markdown(
            r"""
- 行內公式：`$x^2 + 1$`，開頭的 `$` 後面與結尾的 `$` 前面**不能有空格**
- 區塊公式：`$$` 單獨一行，公式寫在中間
- 分數 `\frac{a}{b}`、根號 `\sqrt{x}`、上下標 `x^{2}`、`a_{n}`
- 不等號 `\neq`、`\leq`、`\geq`，正負號 `\pm`
"""
        )
