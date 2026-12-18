# -*- coding: utf-8 -*-
"""样例全量测试：构造 docx/doc/rtf/xlsx/xls/pptx/ppt/图片 样例，覆盖
中文+空格+全角括号路径、递归、合并书签、跳过/覆盖、重名自动后缀、--formats、
损坏/伪装/空文件/不支持格式/缺失路径、旧格式 .doc/.xls/.ppt 与多页 TIFF。

运行：python tests\\test_samples.py（在项目根目录下）
产物只写入项目根目录下的 test-output\\samples（已 .gitignore）。
"""
from __future__ import annotations

import gc
import json
import re
import shutil
import sys
import time
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from _common import (  # noqa: E402
    WORK, Checks, fresh_dir, natural_key, norm_text, pdf_info, run_cli, sha256_file,
)

WORKDIR = WORK / "samples"
SRC = WORKDIR / "输入 样例"
NEST = SRC / "嵌套 子文件夹"
OUT = WORKDIR / "输出 样例"
DUP = WORKDIR / "重名 输入"
CORRUPT = WORKDIR / "损坏 样例"

MARK = {
    "docx": "数据结构样例测试",
    "docx_nested": "嵌套子目录中的文档",
    "doc": "旧格式Word文档内容",
    "rtf": "RTF富文本样例内容",
    "xlsx": "表格测试标题",
    "xls": "旧格式表格数据",
    "pptx": "演示文稿第一页",
    "ppt": "旧格式演示文稿",
}


# ---------------------------------------------------------------------------
# 构造样例
# ---------------------------------------------------------------------------
def build_samples() -> dict:
    from docx import Document
    from openpyxl import Workbook
    from pptx import Presentation
    from pptx.util import Inches
    from PIL import Image, ImageDraw

    paths = {}

    # --- Word 新格式 ---
    d = Document()
    d.add_heading(MARK["docx"], level=1)
    d.add_paragraph("这是用于批量格式转换器测试的 Word 文档（文件名含中文、空格与全角括号）。")
    d.add_paragraph("第一段：栈与队列。第二段：二叉树与图。")
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text = "项目"
    t.cell(0, 1).text = "说明"
    t.cell(1, 0).text = "转换器"
    t.cell(1, 1).text = "Word → PDF"
    p_docx = SRC / "中文 样例（一） 第1套.docx"
    d.save(p_docx)
    paths["docx"] = p_docx

    d2 = Document()
    d2.add_heading(MARK["docx_nested"], level=1)
    d2.add_paragraph("位于嵌套子文件夹中，用于验证 --recursive 递归扫描。")
    p_nested = NEST / "深层 样例 文档.docx"
    d2.save(p_nested)
    paths["docx_nested"] = p_nested

    # --- Excel 新格式 ---
    wb = Workbook()
    ws = wb.active
    ws.title = "成绩表"
    ws["A1"] = MARK["xlsx"]
    ws["A2"] = "姓名"
    ws["B2"] = "分数"
    ws["A3"] = "张三"
    ws["B3"] = 95
    ws["A4"] = "李四"
    ws["B4"] = 88
    ws["A5"] = "王五"
    ws["B5"] = 76
    ws2 = wb.create_sheet("第二页")
    ws2["A1"] = "第二张工作表的内容"
    p_xlsx = SRC / "表格 样例（含中文）.xlsx"
    wb.save(p_xlsx)
    paths["xlsx"] = p_xlsx

    # --- PowerPoint 新格式 ---
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    tb = s1.shapes.add_textbox(Inches(1), Inches(1), Inches(10), Inches(2.2))
    tf = tb.text_frame
    tf.text = MARK["pptx"]
    p = tf.add_paragraph()
    p.text = "PowerPoint 转换测试"
    s2 = prs.slides.add_slide(blank)
    tb2 = s2.shapes.add_textbox(Inches(1), Inches(1), Inches(10), Inches(2.2))
    tb2.text_frame.text = "演示文稿第二页"
    p_pptx = SRC / "演示 样例（两页）.pptx"
    prs.save(p_pptx)
    paths["pptx"] = p_pptx

    # --- 图片 ---
    png = SRC / "图片 样例（透明）.png"
    im = Image.new("RGBA", (1200, 800), (15, 108, 189, 180))
    dr = ImageDraw.Draw(im)
    dr.rectangle([80, 80, 1120, 720], fill=(255, 255, 255, 230), outline=(15, 108, 189, 255), width=8)
    dr.ellipse([400, 200, 800, 600], fill=(15, 108, 189, 255))
    im.save(png)
    paths["png"] = png

    jpg = SRC / "照片 样例.jpg"
    im = Image.new("RGB", (1200, 800), (240, 240, 240))
    dr = ImageDraw.Draw(im)
    for i in range(0, 1200, 40):
        dr.rectangle([i, 0, i + 20, 800], fill=(15 + i // 8, 108, 189))
    im.save(jpg, quality=90)
    paths["jpg"] = jpg

    bmp = SRC / "位图 样例.bmp"
    Image.new("RGB", (800, 600), (220, 235, 250)).save(bmp)
    paths["bmp"] = bmp

    tif = SRC / "多页 样例.tif"
    f1 = Image.new("RGB", (1000, 700), (255, 255, 255))
    dr = ImageDraw.Draw(f1)
    dr.rectangle([50, 50, 950, 650], outline=(200, 40, 40), width=12)
    f2 = Image.new("RGB", (1000, 700), (250, 245, 230))
    dr = ImageDraw.Draw(f2)
    dr.ellipse([150, 100, 850, 600], fill=(40, 120, 200))
    f1.save(tif, save_all=True, append_images=[f2])
    paths["tif"] = tif

    webp = SRC / "网络 样例.webp"
    Image.new("RGB", (1000, 700), (30, 140, 90)).save(webp)
    paths["webp"] = webp

    gif = SRC / "动图 样例.gif"
    g1 = Image.new("P", (800, 600), 0)
    g1.putpalette([255, 255, 255, 15, 108, 189] + [0] * 762)
    g2 = Image.new("P", (800, 600), 1)
    g2.putpalette([255, 255, 255, 15, 108, 189] + [0] * 762)
    g1.save(gif, save_all=True, append_images=[g2], duration=200, loop=0)
    paths["gif"] = gif

    # --- 重名文件（不同子目录、同文件名、不同内容） ---
    (DUP / "子目录一").mkdir(parents=True, exist_ok=True)
    (DUP / "子目录二").mkdir(parents=True, exist_ok=True)
    for sub, text in (("子目录一", "来自子目录一的内容"), ("子目录二", "来自子目录二的内容")):
        dd = Document()
        dd.add_heading("重名 测试", level=1)
        dd.add_paragraph(text)
        dd.save(DUP / sub / "重复 名称.docx")

    # --- 旧格式：.doc / .rtf / .xls / .ppt（通过本机 Office SaveAs 生成） ---
    import pythoncom
    import win32com.client as win32

    p_doc = SRC / "旧格式 样例（Word 97-2003）.doc"
    p_rtf = SRC / "富文本 样例.rtf"
    p_xls = SRC / "旧格式 表格.xls"
    p_ppt = SRC / "旧格式 演示.ppt"

    pythoncom.CoInitialize()
    word = win32.DispatchEx("Word.Application")
    try:
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(FileName=str(p_docx), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False, Visible=False)
        doc.SaveAs2(FileName=str(p_doc), FileFormat=0)  # wdFormatDocument97
        doc.Close(SaveChanges=0)
        doc = word.Documents.Open(FileName=str(p_docx), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False, Visible=False)
        doc.SaveAs2(FileName=str(p_rtf), FileFormat=6)  # wdFormatRTF
        doc.Close(SaveChanges=0)
    finally:
        word.Quit()
        del word
        gc.collect()

    excel = win32.DispatchEx("Excel.Application")
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        wb2 = excel.Workbooks.Open(str(p_xlsx), ReadOnly=True, UpdateLinks=0, AddToMru=False)
        wb2.SaveAs(str(p_xls), FileFormat=56)  # xlExcel8（97-2003）
        wb2.Close(False)
    finally:
        excel.Quit()
        del excel
        gc.collect()

    ppt = win32.DispatchEx("PowerPoint.Application")
    try:
        pres = ppt.Presentations.Open(str(p_pptx), ReadOnly=True, Untitled=False, WithWindow=False)
        pres.SaveAs(str(p_ppt), 1)  # ppSaveAsPresentation（97-2003）
        pres.Close()
    finally:
        ppt.Quit()
        del ppt
        gc.collect()
    pythoncom.CoUninitialize()

    for key, p in (("doc", p_doc), ("rtf", p_rtf), ("xls", p_xls), ("ppt", p_ppt)):
        paths[key] = p
    return paths


def build_corrupt() -> dict:
    """损坏 / 伪装 / 空文件 / 不支持格式 样例。"""
    fresh_dir(CORRUPT)
    paths = {}
    p = CORRUPT / "损坏文档.docx"
    p.write_text("这其实是一段纯文本，不是 docx。", encoding="utf-8")
    paths["corrupt_docx"] = p
    p = CORRUPT / "损坏表格.xlsx"
    p.write_bytes(b"PK\x03\x04" + b"not a real zip at all" * 20)
    paths["corrupt_xlsx"] = p
    p = CORRUPT / "损坏演示.pptx"
    p.write_bytes(b"\x00\x01\x02garbage" * 40)
    paths["corrupt_pptx"] = p
    p = CORRUPT / "伪装文档.doc"
    p.write_text("纯文本伪装成 .doc", encoding="utf-8")
    paths["fake_doc"] = p
    p = CORRUPT / "空文件.docx"
    p.write_bytes(b"")
    paths["empty_docx"] = p
    p = CORRUPT / "说明文档.txt"
    p.write_text("不支持的纯文本格式", encoding="utf-8")
    paths["txt"] = p
    p = CORRUPT / "正常表格.xlsx"
    from openpyxl import Workbook
    wb = Workbook()
    wb.active["A1"] = "损坏样例目录里唯一正常的文件"
    wb.save(p)
    paths["good_xlsx"] = p
    return paths


def merged_block_check(checks: Checks, merged, single_infos: dict, toc_titles_order):
    """校验合集：书签标题/顺序/起始页，以及每份内容的逐页文本与单份一致。"""
    toc = merged["toc"]
    checks.eq("合集书签数 = 源文件数", len(toc), len(toc_titles_order), f"toc={toc}")
    checks.eq("合集书签级别均为 1", {row[0] for row in toc}, {1})
    checks.eq("合集书签标题 = 输出文件名 stem（按序）", [row[1] for row in toc], list(toc_titles_order))
    start_pages = [row[2] for row in toc]
    checks.eq("合集书签起始页从 1 开始且递增", start_pages[0] if start_pages else None, 1)
    checks.check("合集书签起始页严格递增", all(start_pages[i] < start_pages[i + 1] for i in range(len(start_pages) - 1)), str(start_pages))
    total = sum(len(single_infos[t]["pinfo"]) for t in toc_titles_order)
    checks.eq("合集页数 = 各单份页数之和", merged["pages"], total)
    ok_start = True
    ok_text = True
    detail = ""
    for i, (level, title, start) in enumerate(toc):
        single = single_infos[title]
        if start != (1 if i == 0 else start_pages[i - 1] + len(single_infos[toc_titles_order[i - 1]]["pinfo"])):
            ok_start = False
            detail += f"{title}: start={start}; "
        end = (start_pages[i + 1] - 1) if i + 1 < len(toc) else merged["pages"]
        block = merged["pinfo"][start - 1:end]
        if [norm_text(p["text"]) for p in block] != [norm_text(p["text"]) for p in single["pinfo"]]:
            ok_text = False
            detail += f"{title}: 文本不一致; "
        if [p["imgs"] for p in block] != [p["imgs"] for p in single["pinfo"]]:
            ok_text = False
            detail += f"{title}: 图片数不一致; "
    checks.check("合集书签起始页与各单份页数累计一致", ok_start, detail)
    checks.check("合集每份内容与对应单份逐页一致（文本+图片数）", ok_text, detail)
    checks.eq("合集图片总数 = 各单份图片数之和", merged["imgs"], sum(single_infos[t]["imgs"] for t in toc_titles_order))


def main() -> int:
    fresh_dir(WORKDIR)
    SRC.mkdir(parents=True, exist_ok=True)
    NEST.mkdir(parents=True, exist_ok=True)
    c = Checks("test_samples 样例全量测试")

    print("== 生成样例 ==", flush=True)
    paths = build_samples()
    corrupt = build_corrupt()
    for k, p in sorted(paths.items()):
        print(f"  {k}: {p.name} ({p.stat().st_size} B)", flush=True)
    c.check("样例文件全部生成", all(p.exists() and p.stat().st_size > 0 for p in paths.values()))

    # 输入快照（验证源文件不被修改）
    all_inputs = [p for p in SRC.rglob("*") if p.is_file()]
    before = {str(p): (sha256_file(p), p.stat().st_mtime_ns) for p in all_inputs}
    expected_stems = sorted([p.stem for p in all_inputs], key=natural_key)

    # ---------------- 1) 主批次：14 个有效样例 + 递归 + 合并 + 报告 ----------------
    print("\n== [1] 主批次：14 个样例（含旧格式与图片）+ 递归 + 合并 ==", flush=True)
    t0 = time.time()
    rc, out, err = run_cli([SRC, "-o", OUT, "-r", "--overwrite", "--merge", "--merge-name", "样例 合集（全部）"])
    print(out[-2500:], flush=True)
    if err.strip():
        print("STDERR:", err[-1500:], flush=True)
    c.eq("主批次退出码", rc, 0, (out + err)[-600:])
    c.check("主批次汇总：成功 14 · 跳过 0 · 失败 0", bool(re.search(r"成功 14 · 跳过 0 · 失败 0", out)), out[-300:])

    out_pdfs = sorted(OUT.glob("*.pdf"), key=lambda p: natural_key(p.name))
    singles = [p for p in out_pdfs if p.name != "样例 合集（全部）.pdf"]
    merged_path = OUT / "样例 合集（全部）.pdf"
    c.eq("输出单份 PDF 数", len(singles), len(all_inputs))
    c.eq("输出文件名 = 源文件 stem + .pdf", sorted(p.stem for p in singles), expected_stems)
    c.check("合集 PDF 已生成", merged_path.exists(), str(merged_path))
    c.check("中文/空格/全角括号文件名正确", (OUT / "中文 样例（一） 第1套.pdf").exists() and (OUT / "旧格式 样例（Word 97-2003）.pdf").exists())

    single_infos = {}
    for p in singles:
        single_infos[p.stem] = pdf_info(p)
    # 书签：单份一律 0
    bad_single_toc = {s: i["toc"] for s, i in single_infos.items() if i["toc"]}
    c.check("单份 PDF 全部 0 书签（含带标题样式的 docx）", not bad_single_toc, str(bad_single_toc))
    # 页数
    expect_pages = {
        "多页 样例": 2,   # 多页 TIFF → 2 页
        "演示 样例（两页）": 2,  # 2 张幻灯片
        "动图 样例": 1,   # GIF 只取首帧
    }
    for stem, exp in expect_pages.items():
        c.eq(f"页数：{stem}", single_infos[stem]["pages"], exp)
    c.check("其余单份页数均 ≥ 1", all(i["pages"] >= 1 for i in single_infos.values()))
    c.check("所有单份图片数 ≥ 0 且图片样例含图片", all(i["imgs"] >= 0 for i in single_infos.values()))

    # 内容标记：确认真的转换出了对应内容（旧格式与 Excel 均被覆盖）
    text_by_stem = {s: norm_text("".join(p["text"] for p in i["pinfo"])) for s, i in single_infos.items()}
    content_expect = {
        "中文 样例（一） 第1套": ["数据结构样例测试", "栈与队列", "Word→PDF"],
        "深层 样例 文档": ["嵌套子目录中的文档", "递归扫描"],
        "旧格式 样例（Word 97-2003）": ["数据结构样例测试", "栈与队列"],
        "富文本 样例": ["数据结构样例测试", "栈与队列"],
        "表格 样例（含中文）": ["表格测试标题", "张三", "95", "第二张工作表的内容"],
        "旧格式 表格": ["表格测试标题", "张三", "95"],
        "演示 样例（两页）": ["演示文稿第一页", "演示文稿第二页"],
        "旧格式 演示": ["演示文稿第一页", "演示文稿第二页"],
    }
    for stem, marks in content_expect.items():
        joined = text_by_stem[stem]
        missing = [m for m in marks if norm_text(m) not in joined]
        c.check(f"内容标记：{stem}", not missing, f"缺少 {missing}; 实际={joined[:120]!r}")

    # 图片样例：输出中应各含图片；多页 tif 每页 1 张
    for stem in ("图片 样例（透明）", "照片 样例", "位图 样例", "网络 样例", "动图 样例"):
        c.check(f"图片样例包含图片：{stem}", single_infos[stem]["imgs"] >= 1, str(single_infos[stem]["imgs"]))
    c.check("多页 TIFF 每页各含 1 张图片", [p["imgs"] for p in single_infos["多页 样例"]["pinfo"]] == [1, 1],
            str([p["imgs"] for p in single_infos["多页 样例"]["pinfo"]]))
    # 图片页面尺寸：A4 竖版/横版（595x842 或 842x595）
    w, h = single_infos["照片 样例"]["pinfo"][0]["w"], single_infos["照片 样例"]["pinfo"][0]["h"]
    c.check("图片 PDF 为 A4 尺寸（595×842 或 842×595）", (round(w), round(h)) in ((595, 842), (842, 595)), f"{w}x{h}")

    # 合集
    if merged_path.exists():
        merged = pdf_info(merged_path)
        order = [row[1] for row in merged["toc"]]
        c.check("合集书签顺序与输入顺序一致（文件夹扫描=自然排序）", order == sorted(order, key=natural_key), str(order))
        merged_block_check(c, merged, single_infos, order)
    else:
        c.check("合集 PDF 已生成", False)

    # 报告
    reports = sorted(OUT.glob("转换报告*.txt"))
    c.check("转换报告已生成", len(reports) >= 1, str([p.name for p in reports]))
    if reports:
        rtxt = reports[-1].read_text(encoding="utf-8-sig")
        c.check("报告含成功/跳过/失败统计与成功 14", "汇总：成功 14 · 跳过 0 · 失败 0" in rtxt, rtxt[:400])
        c.check("报告列出全部 14 个成功文件", all(s in rtxt for s in expected_stems), "缺少部分文件名")
        c.check("报告含合集信息（书签 14 个）", "书签数量：14 个" in rtxt and "合集" in rtxt)
        m_time = re.search(r"总耗时：([\d.]+) 秒", rtxt)
        m_cli = re.search(r"用时 ([\d.]+) 秒", out)
        c.check("报告总耗时非 0 且与 CLI 用时一致（±1s）",
                bool(m_time and m_cli and float(m_time.group(1)) > 0.5 and abs(float(m_time.group(1)) - float(m_cli.group(1))) <= 1.0),
                f"report={m_time.group(1) if m_time else None} cli={m_cli.group(1) if m_cli else None}")
    # 源文件未被修改
    after = {str(p): (sha256_file(p), p.stat().st_mtime_ns) for p in all_inputs}
    c.check("源文件内容与修改时间均未被改动", before == after, "有输入文件被改动")

    # ---------------- 2) 跳过 / 覆盖 ----------------
    print("\n== [2] 跳过与覆盖：再次运行（不覆盖）→ 全部跳过；--overwrite → 全部重转 ==", flush=True)
    snap = {str(p): (sha256_file(p), p.stat().st_mtime_ns) for p in OUT.glob("*.pdf")}
    rc2, out2, err2 = run_cli([SRC, "-o", OUT, "-r", "--merge", "--merge-name", "样例 合集（全部）"])
    print(out2[-900:], flush=True)
    c.eq("二次运行退出码（全部跳过仍为 0）", rc2, 0, (out2 + err2)[-400:])
    c.check("二次运行汇总：成功 0 · 跳过 14 · 失败 0", bool(re.search(r"成功 0 · 跳过 14 · 失败 0", out2)), out2[-300:])
    c.check("二次运行提示合集已存在未覆盖", "已存在，未覆盖" in out2, out2[-300:])
    snap2 = {str(p): (sha256_file(p), p.stat().st_mtime_ns) for p in OUT.glob("*.pdf")}
    c.check("跳过时已有 PDF（含合集）字节与修改时间未变", snap == snap2, "有文件被重写")
    rc3, out3, err3 = run_cli([SRC, "-o", OUT, "-r", "--overwrite", "--merge", "--merge-name", "样例 合集（全部）"])
    print(out3[-900:], flush=True)
    c.eq("--overwrite 重转退出码", rc3, 0, (out3 + err3)[-400:])
    c.check("--overwrite 汇总：成功 14 · 跳过 0 · 失败 0", bool(re.search(r"成功 14 · 跳过 0 · 失败 0", out3)), out3[-300:])

    # ---------------- 3) 同批重名 → 自动后缀 + 合集书签 ----------------
    print("\n== [3] 同批重名：两个「重复 名称.docx」→ 重复 名称.pdf / 重复 名称_2.pdf ==", flush=True)
    dup_out = WORKDIR / "重名 输出"
    rc4, out4, err4 = run_cli([DUP / "子目录一" / "重复 名称.docx", DUP / "子目录二" / "重复 名称.docx",
                               "-o", dup_out, "--overwrite", "--merge", "--merge-name", "重名合集"])
    print(out4[-1200:], flush=True)
    c.eq("重名批次退出码", rc4, 0, (out4 + err4)[-400:])
    p1, p2 = dup_out / "重复 名称.pdf", dup_out / "重复 名称_2.pdf"
    c.check("自动后缀：重复 名称.pdf 存在", p1.exists())
    c.check("自动后缀：重复 名称_2.pdf 存在", p2.exists())
    if p1.exists() and p2.exists():
        i1, i2 = pdf_info(p1), pdf_info(p2)
        c.check("重名文件 1 内容来自子目录一", "来自子目录一的内容" in norm_text("".join(x["text"] for x in i1["pinfo"])))
        c.check("重名文件 2 内容来自子目录二", "来自子目录二的内容" in norm_text("".join(x["text"] for x in i2["pinfo"])))
        mp = dup_out / "重名合集.pdf"
        c.check("重名批次合集已生成", mp.exists())
        if mp.exists():
            mm = pdf_info(mp)
            c.eq("重名合集书签标题（重复名带 _2）", [r[1] for r in mm["toc"]], ["重复 名称", "重复 名称_2"])
            c.eq("重名合集书签起始页", [r[2] for r in mm["toc"]], [1, 1 + len(i1["pinfo"])])

    # ---------------- 4) --formats 过滤 ----------------
    print("\n== [4] --formats：只转换 docx 与图片（应 8 个） ==", flush=True)
    fmt_out = WORKDIR / "格式过滤 输出"
    rc5, out5, err5 = run_cli([SRC, "-o", fmt_out, "-r", "--overwrite", "--formats", "docx,image", "--no-report"])
    print(out5[-900:], flush=True)
    c.eq("--formats docx,image 退出码", rc5, 0, (out5 + err5)[-400:])
    c.check("--formats 汇总：成功 8 · 跳过 0 · 失败 0", bool(re.search(r"成功 8 · 跳过 0 · 失败 0", out5)), out5[-300:])
    got = sorted(p.stem for p in fmt_out.glob("*.pdf"))
    want = sorted(["中文 样例（一） 第1套", "深层 样例 文档", "图片 样例（透明）", "照片 样例", "位图 样例", "多页 样例", "网络 样例", "动图 样例"], key=natural_key)
    c.eq("--formats 仅输出指定格式", got, want)
    rc6, out6, err6 = run_cli([SRC, "-o", WORKDIR / "badfmt", "--formats", "xyz", "--plan"])
    c.check("--formats 未知格式报错且退出码非 0", rc6 != 0 and "无法识别的格式" in (out6 + err6), f"rc={rc6} out={out6!r} err={err6!r}")

    # ---------------- 5) 损坏/伪装/空文件/不支持/缺失路径 ----------------
    print("\n== [5] 损坏与非法输入：预检拒绝 + 合集只合并成功件 + 退出码 1 ==", flush=True)
    bad_out = WORKDIR / "损坏 输出"
    bad_inputs = [corrupt["corrupt_docx"], corrupt["corrupt_xlsx"], corrupt["corrupt_pptx"],
                  corrupt["fake_doc"], corrupt["empty_docx"], corrupt["txt"],
                  CORRUPT / "不存在的文件.docx", corrupt["good_xlsx"]]
    rc7, out7, err7 = run_cli(bad_inputs + ["-o", bad_out, "--overwrite", "--merge", "--merge-name", "损坏样例合集"])
    print(out7[-3000:], flush=True)
    c.eq("含损坏文件批次退出码 = 1", rc7, 1, (out7 + err7)[-500:])
    c.check("汇总：成功 1 · 跳过 0 · 失败 7", bool(re.search(r"成功 1 · 跳过 0 · 失败 7", out7)), out7[-400:])
    c.check("损坏 docx 被预检拒绝（非有效 Word）", "不是有效的 Word 文档" in out7, out7[-800:])
    c.check("损坏 xlsx 被预检拒绝（非有效 Excel）", "不是有效的 Excel 表格" in out7, out7[-800:])
    c.check("损坏 pptx 被预检拒绝（非有效 PowerPoint）", "不是有效的 PowerPoint 演示文稿" in out7, out7[-800:])
    c.check("伪装 .doc 被预检拒绝", "不是有效的 Word 文档" in out7, out7[-800:])
    c.check("空文件报错清晰", "文件为空" in out7, out7[-800:])
    c.check("不支持格式与缺失路径均被报告", "不支持的文件格式" in out7 and "路径不存在" in out7, out7[-800:])
    bad_stems = ["损坏文档", "损坏表格", "损坏演示", "伪装文档", "空文件", "说明文档", "不存在的文件"]
    leaked = [s for s in bad_stems if (bad_out / (s + ".pdf")).exists()]
    c.check("损坏文件未产生 PDF", not leaked, f"意外产生：{leaked}")
    good_pdf = bad_out / "正常表格.pdf"
    c.check("正常文件仍成功转换出 PDF", good_pdf.exists())
    if good_pdf.exists():
        gi = pdf_info(good_pdf)
        c.check("正常文件内容正确", "损坏样例目录里唯一正常的文件" in norm_text("".join(p["text"] for p in gi["pinfo"])))
        c.eq("正常文件单份 0 书签", gi["toc"], [])
        mp = bad_out / "损坏样例合集.pdf"
        c.check("合集只合并成功件（存在）", mp.exists())
        if mp.exists():
            mi = pdf_info(mp)
            c.eq("合集只含 1 个书签（成功件）", [r[1] for r in mi["toc"]], ["正常表格"])
            c.eq("合集页数 = 成功件页数", mi["pages"], gi["pages"])
    reports2 = sorted(bad_out.glob("转换报告*.txt"))
    c.check("失败批次仍生成报告", len(reports2) >= 1)
    if reports2:
        rt2 = reports2[-1].read_text(encoding="utf-8-sig")
        c.check("报告含失败明细与失败原因", "失败" in rt2 and "损坏文档.docx" in rt2 and "不是有效的 Word 文档" in rt2, rt2[:600])

    # ---------------- 6) --plan / --engines / --help / 无输入 / --version ----------------
    print("\n== [6] CLI 辅助命令：--plan / --engines / --help / 无输入 / --version ==", flush=True)
    plan_out = WORKDIR / "计划 输出"
    rc8, out8, err8 = run_cli([SRC, "-o", plan_out, "-r", "--plan"])
    c.eq("--plan 退出码", rc8, 0, err8[-300:])
    c.check("--plan 输出转换计划且不创建输出目录", "转换计划" in out8 and "→" in out8 and not plan_out.exists(), out8[:300])
    rc9, out9, err9 = run_cli(["--engines"])
    c.check("--engines 退出码 0 并报告引擎状态", rc9 == 0 and "Word=可用" in out9 and "Excel=可用" in out9 and "PowerPoint=可用" in out9, out9 + err9)
    rc10, out10, err10 = run_cli(["--help"])
    c.check("--help 退出码 0 且含主要参数", rc10 == 0 and "--merge-name" in out10 and "--keep-bookmarks" in out10 and "--formats" in out10)
    rc11, out11, err11 = run_cli([])
    c.check("无输入退出码 2 且给出提示", rc11 == 2 and "请至少提供一个文件或文件夹" in (out11 + err11), f"rc={rc11}")
    rc12, out12, err12 = run_cli(["--version"])
    c.check("--version 输出名称与版本号", rc12 == 0 and "批量格式转换器" in out12 and re.search(r"1\.0\.0", out12) is not None, out12)

    result = c.summary()
    (WORKDIR / "test_samples_result.json").write_text(
        json.dumps({"result": result, "paths": {k: str(v) for k, v in paths.items()},
                    "corrupt": {k: str(v) for k, v in corrupt.items()},
                    "duration_note": f"main batch {time.time() - t0:.1f}s"},
                   ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return 0 if result["failed"] == 0 else 1


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        import traceback
        traceback.print_exc()
        sys.exit(1)
