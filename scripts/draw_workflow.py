#!/usr/bin/env python3
"""Render the README workflow diagram as an offline, self-contained SVG.

Requires matplotlib and a local Noto Sans CJK font (or WORD_STUDIO_DIAGRAM_FONT).
Run: python scripts/draw_workflow.py [--preview /tmp/word-studio-workflow.png]
The SVG outlines text, so GitHub viewers need no fonts, scripts or network access.
"""
from __future__ import annotations

import argparse
import os
from pathlib import Path
import re

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch, Polygon
from matplotlib.path import Path as PlotPath

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs/assets/workflow.svg"
WIDTH, HEIGHT = 1440, 1080
NAVY = "#17334F"
BLUE = "#2C67A6"
TEAL = "#0B7E78"
TEXT = "#233C51"
MUTED = "#536C7E"
LINE = "#94A9BA"


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--preview", type=Path, help="Optional PNG for visual inspection")
    args = parser.parse_args()
    font_path = os.environ.get("WORD_STUDIO_DIAGRAM_FONT", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")
    bold_path = str(Path(font_path).with_name("NotoSansCJK-Bold.ttc"))
    if not Path(font_path).is_file():
        raise SystemExit("Set WORD_STUDIO_DIAGRAM_FONT to a local Chinese-capable TTF/OTF/TTC font.")
    normal = FontProperties(fname=font_path)
    bold = FontProperties(fname=bold_path if Path(bold_path).exists() else font_path)
    plt.rcParams["svg.fonttype"] = "path"
    plt.rcParams["svg.hashsalt"] = "word-studio-workflow-1.0.1"
    fig = plt.figure(figsize=(WIDTH / 100, HEIGHT / 100), dpi=100, facecolor="#FFFFFF")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, WIDTH)
    ax.set_ylim(HEIGHT, 0)
    ax.axis("off")

    def text(x, y, value, size=21, color=TEXT, weight=False, align="center"):
        # Pixels map to 0.72 typographic points at the fixed 100 dpi canvas.
        ax.text(x, y, value, fontproperties=bold if weight else normal,
                fontsize=size * .72, color=color, ha=align, va="center", zorder=5)

    def box(x, y, width, height, fill="#FFFFFF", stroke="#CCD8E2", radius=12, lw=1.5):
        ax.add_patch(FancyBboxPatch((x, y), width, height,
            boxstyle=f"round,pad=0,rounding_size={radius}", facecolor=fill,
            edgecolor=stroke, linewidth=lw, zorder=2))

    def arrow(points, color=LINE, dashed=False, width=1.8):
        path = PlotPath(points, [PlotPath.MOVETO] + [PlotPath.LINETO] * (len(points) - 1))
        ax.add_patch(FancyArrowPatch(path=path, arrowstyle="-|>", mutation_scale=13,
            linewidth=width, color=color, linestyle=(0, (4, 3)) if dashed else "solid",
            joinstyle="round", capstyle="round", zorder=3))

    def step(x, y, title, subtitle, color):
        box(x, y, 500, 82, stroke="#CAD9E3")
        box(x, y, 5, 82, fill=color, stroke=color, radius=2, lw=0)
        text(x + 250, y + 30, title, 24, color, True)
        text(x + 250, y + 59, subtitle, 19, MUTED)

    text(720, 44, "从批注到修订，保留人工审阅", 34, NAVY, True)
    text(720, 85, "一个交互界面 · 两种文档模式 · 按需刷新与继续修改", 21, MUTED)

    box(470, 122, 500, 76, "#EEF4FA", "#B9CEE1")
    text(720, 150, "Antigravity App 对话 / 右侧面板", 25, NAVY, True)
    text(720, 179, "打开 Word Studio · App 2.34.0+", 19, MUTED)
    arrow([(720, 199), (720, 233)], BLUE)
    box(470, 236, 500, 64)
    text(720, 268, "选择要处理的 Word 文档", 25, NAVY, True)
    arrow([(720, 301), (720, 328)], BLUE)

    diamond = [(720, 330), (960, 388), (720, 446), (480, 388)]
    ax.add_patch(Polygon(diamond, closed=True, facecolor="#F3F6FA", edgecolor="#B5C8D8", linewidth=1.5, zorder=2))
    text(720, 375, "是否已在 Windows Word 打开", 22, NAVY, True)
    text(720, 404, "且能通过 COM 访问？", 22, NAVY, True)

    arrow([(480, 388), (370, 388), (370, 487)], TEAL)
    text(260, 436, "是 · 实时联动", 22, TEAL, True)
    arrow([(960, 388), (1080, 388), (1080, 487)], BLUE)
    # Otherwise an available, unoccupied local DOCX is required. A failed COM
    # connection to an open document is not an offline fallback (see footer).
    text(1100, 436, "否则：本地 .docx 可用且未被占用", 20, BLUE, True, align="left")

    box(60, 490, 635, 505, "#F2FAF8", "#C5E2DD", radius=18)
    box(745, 490, 635, 505, "#F3F7FC", "#CBDCF0", radius=18)
    text(88, 526, "实时模式", 24, TEAL, True, align="left")
    box(375, 507, 290, 37, "#D7EFE9", "#D7EFE9", radius=8, lw=0)
    text(520, 526, "Word 窗口保持打开", 22, TEAL, True)
    text(773, 526, "离线模式", 24, BLUE, True, align="left")
    text(1349, 526, "Windows / macOS / Linux", 18, MUTED, align="right")

    step(145, 570, "添加批注，点击刷新", "在 Word 或预览中批注，读取最新内容", TEAL)
    arrow([(395, 653), (395, 688)], TEAL)
    step(145, 692, "AI 按批注以修订模式修改", "直接操作同一份已打开文档", TEAL)
    arrow([(395, 775), (395, 810)], TEAL)
    step(145, 814, "在 Word 中人工审阅", "接受 / 拒绝修订 · 按需保存", TEAL)
    arrow([(395, 897), (395, 927)], TEAL)
    box(170, 930, 450, 36, "#E3F2EE", "#E3F2EE", radius=8, lw=0)
    text(395, 948, "继续批注 → 点击刷新 → 再次处理", 20, TEAL)
    arrow([(170, 948), (103, 948), (103, 611), (142, 611)], TEAL, dashed=True, width=1.5)

    step(810, 570, "读取本地 .docx 并添加批注", "预览正文 · 写入原生 Word 批注", BLUE)
    arrow([(1060, 653), (1060, 688)], BLUE)
    step(810, 692, "AI 写入原生 Word 修订", "写入指定 .docx · 保留修改痕迹", BLUE)
    arrow([(1060, 775), (1060, 810)], BLUE)
    step(810, 814, "稍后在 Word 中打开审阅", "接受 / 拒绝修订 · 保存", BLUE)
    text(1060, 948, "离线写入前，文件必须未被 Word 占用", 19, MUTED)

    box(60, 1020, 1320, 42, "#F5F7FA", "#E7EDF3", radius=8, lw=1)
    text(720, 1041, "连接保护：Word 已打开但 COM 无法访问时，停止并提示；不转为离线覆盖。", 19, MUTED)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(OUT, format="svg", metadata={"Date": None, "Creator": "Word Studio workflow renderer"})
    content = OUT.read_text(encoding="utf-8")
    content = re.sub(r"<!DOCTYPE[^>]*>\n?", "", content)
    # Accessible text remains available even though glyphs are outlined.
    content = re.sub(r'(<svg\b[^>]*>)', r'\1\n <title>Word Studio：实时联动与离线编辑工作流</title>\n <desc>在 Antigravity App 2.34.0+ 的对话或右侧面板选择文档。Windows Word 已打开且可通过 COM 访问时，在保持 Word 窗口打开的情况下读取批注、让 AI 以修订模式修改，再由用户审阅和保存。点击刷新可继续处理。其他可用且未被占用的本地 DOCX 使用离线原生批注和修订，稍后在 Word 中审阅。Word 已打开但 COM 不可访问时停止并提示，不转为离线覆盖。</desc>', content, count=1)
    content = "\n".join(line.rstrip() for line in content.splitlines()).rstrip() + "\n"
    OUT.write_text(content, encoding="utf-8")
    if args.preview:
        args.preview.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(args.preview, format="png", dpi=100)
    plt.close(fig)
    print(OUT)


if __name__ == "__main__":
    main()
