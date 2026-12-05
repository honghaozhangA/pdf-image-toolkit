"""生成本地测试素材：合同样例（4 页，含中英文、表格、公章、位图）、扫描件、印章、签名。"""
import io
import math
import os

import fitz
from PIL import Image, ImageDraw

FONT = r"C:\Windows\Fonts\simsun.ttc"

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_files")
os.makedirs(OUT, exist_ok=True)


def seal_png(path):
    img = Image.new("RGBA", (600, 600), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse((20, 20, 580, 580), outline=(200, 20, 20, 255), width=14)
    d.ellipse((70, 70, 530, 530), outline=(200, 20, 20, 160), width=3)
    d.text((232, 250), "合同专用章", fill=(200, 20, 20, 255))
    d.text((250, 300), "XX科技", fill=(200, 20, 20, 255))
    img.save(path)
    return path


def signature_jpg(path):
    img = Image.new("RGB", (900, 320), (255, 255, 255))
    d = ImageDraw.Draw(img)
    pts = [(80, 240), (170, 90), (250, 230), (330, 100), (410, 250), (500, 120), (600, 220), (700, 110), (820, 210)]
    d.line(pts, fill=(15, 15, 20), width=9, joint="curve")
    d.line([(300, 170), (360, 240), (420, 150)], fill=(15, 15, 20), width=6, joint="curve")
    img.save(path, quality=92)
    return path


def logo_png(path):
    img = Image.new("RGB", (360, 160), (28, 110, 190))
    d = ImageDraw.Draw(img)
    d.rectangle((10, 10, 350, 150), outline=(255, 255, 255), width=4)
    d.text((60, 70), "XX LOGO", fill=(255, 255, 255))
    img.save(path)
    return path


def contract_pdf(path):
    doc = fitz.open()
    pages = 4
    for i in range(pages):
        p = doc.new_page(width=595, height=842)
        # 页眉
        p.insert_text((72, 60), "XX科技有限公司", fontsize=9, fontname="F0", fontfile=FONT, color=(0.35, 0.35, 0.35))
        p.draw_line((72, 70), (523, 70), color=(0.6, 0.6, 0.6), width=0.6)
        # 标题
        p.insert_text((200, 110), "采 购 合 同", fontsize=17, fontname="F0", fontfile=FONT)
        p.insert_text((72, 140), f"合同编号：HT-2026-00{i + 1}", fontsize=10, fontname="F0", fontfile=FONT)
        # 正文
        body = [
            "甲方：XX科技有限公司",
            "乙方：YY供应链管理有限公司",
            "签订地点：上海市浦东新区",
            "合同金额：人民币 128,000.00 元（含税）",
        ]
        y = 178
        for line in body:
            p.insert_text((72, y), line, fontsize=10.5, fontname="F0", fontfile=FONT)
            y += 24
        # 条款段落（长句，用来试改字不重排）
        p.insert_text((72, y + 10), "第一条  乙方应按甲方确认的规格、数量与交期供货，验收不合格的批次甲方有权拒收。", fontsize=10, fontname="F0", fontfile=FONT)
        p.insert_text((72, y + 32), "第二条  付款方式：货到验收合格后 30 日内电汇支付，逾期按日万分之五计息。", fontsize=10, fontname="F0", fontfile=FONT)
        p.insert_text((72, y + 54), "第三条  本合同一式两份，双方各执一份，自双方盖章之日起生效。", fontsize=10, fontname="F0", fontfile=FONT)

        if i == 0:
            # 带边框表格
            xs = [72, 202, 302, 402, 523]
            ys = [340, 366, 392, 418]
            for x in xs:
                p.draw_line((x, ys[0]), (x, ys[-1]), color=(0, 0, 0), width=0.8)
            for yy in ys:
                p.draw_line((xs[0], yy), (xs[-1], yy), color=(0, 0, 0), width=0.8)
            rows = [["物料名称", "数量", "单价(元)", "小计(元)"],
                    ["螺栓 M8×40", "1200", "3.50", "4200.00"],
                    ["不锈钢垫片", "800", "1.20", "960.00"]]
            for r, row in enumerate(rows):
                for c, text in enumerate(row):
                    p.insert_text((xs[c] + 5, ys[r] + 18), text, fontsize=9, fontname="F0", fontfile=FONT)
            # 位图（测试原始字节透传）
            p.insert_image(fitz.Rect(400, 150, 520, 203), stream=open(logo_png(os.path.join(OUT, "_logo.png")), "rb").read())

        if i == pages - 1:
            # 矢量公章
            cx, cy, r = 455, 700, 42
            p.draw_circle((cx, cy), r, color=(0.85, 0.1, 0.1), fill=(1, 1, 1), width=2)
            for k in range(24):
                a = k * math.pi / 12
                p.draw_line((cx, cy), (cx + (r - 4) * math.cos(a), cy + (r - 4) * math.sin(a)),
                            color=(0.85, 0.1, 0.1), width=1.0)
            p.insert_text((cx - 30, cy + 4), "XX科技", fontsize=9, fontname="F0", fontfile=FONT, color=(0.85, 0.1, 0.1))
            p.insert_text((cx - 26, cy + 22), "合同专用章", fontsize=6, fontname="F0", fontfile=FONT, color=(0.85, 0.1, 0.1))

        # 页脚页码
        p.insert_text((280, 800), f"第 {i + 1} 页 / 共 {pages} 页", fontsize=9, fontname="F0", fontfile=FONT)

    try:
        doc.subset_fonts()
    except Exception:
        pass
    doc.save(path, garbage=4, deflate=True)
    doc.close()
    os.remove(os.path.join(OUT, "_logo.png"))
    return path


def scanned_pdf(path):
    """整页图片、没有文字层：用来验证「扫描件被拦下」。"""
    src = fitz.open()
    p = src.new_page(width=595, height=842)
    p.insert_text((80, 120), "SCANNED PAGE ONLY", fontsize=22, fontname="hebo")
    p.insert_text((80, 160), "no text layer", fontsize=12, fontname="helv")
    pix = p.get_pixmap(dpi=120)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=85)
    src.close()

    doc = fitz.open()
    q = doc.new_page(width=595, height=842)
    q.insert_image(fitz.Rect(0, 0, 595, 842), stream=buf.getvalue())
    doc.save(path)
    doc.close()
    return path


contract = contract_pdf(os.path.join(OUT, "合同样例_4页.pdf"))
scanned = scanned_pdf(os.path.join(OUT, "扫描件样例.pdf"))
seal = seal_png(os.path.join(OUT, "印章_透明底.png"))
sig = signature_jpg(os.path.join(OUT, "签名_白底.jpg"))

for f in (contract, scanned, seal, sig):
    print(f, round(os.path.getsize(f) / 1024, 1), "KB")
