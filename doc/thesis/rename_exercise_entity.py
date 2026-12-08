# -*- coding: utf-8 -*-
"""把正文里的“动作视频”改称“动作库”，只改文字，不动任何格式。

run 被拆成 '动作' + '视频' 这种形式，所以按跨 run 的方式替换；
段落属性、题注书签、交叉引用域一律不碰。
"""
from docx import Document
from docx.oxml.ns import qn

DOCX = "个性化健身管理系统的设计与实现_论文初稿.docx"

REPLACEMENTS = [
    ("动作视频实体属性图", "动作库实体属性图"),
    ("动作视频表", "动作库表"),
    ("动作视频", "动作库"),
    ("禁忌标签与视频地址", "禁忌标签与预留的视频地址"),
]


def replace_in_paragraph(p, old, new):
    runs = list(p.runs)
    if not runs:
        return 0
    texts = [r.text or "" for r in runs]
    full = "".join(texts)
    pos = full.find(old)
    if pos < 0:
        return 0
    start, end = pos, pos + len(old)
    offsets, acc = [], 0
    for t in texts:
        offsets.append(acc)
        acc += len(t)
    out = []
    for i, t in enumerate(texts):
        s, e = offsets[i], offsets[i] + len(t)
        if e <= start or s >= end:
            out.append(t)
        elif s <= start < e:
            out.append(t[: start - s] + new + (t[end - s:] if end <= e else ""))
        elif s < end <= e:
            out.append(t[end - s:])
        else:
            out.append("")
    for r, t in zip(runs, out):
        if (r.text or "") != t:
            r.text = t
    return 1


def main():
    doc = Document(DOCX)
    changed = []
    for p in doc.paragraphs:
        for old, new in REPLACEMENTS:
            while replace_in_paragraph(p, old, new):
                changed.append((old, new, p.text.strip()[:44]))

    # 表格里若出现（当前没有），同样只改文字
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for old, new in REPLACEMENTS:
                        while replace_in_paragraph(p, old, new):
                            changed.append((old, new, "表格: " + p.text.strip()[:30]))

    doc.save(DOCX)
    print("替换次数:", len(changed))
    for old, new, ctx in changed:
        print(f"  {old} -> {new} | {ctx}")

    d2 = Document(DOCX)
    left = [p.text.strip()[:40] for p in d2.paragraphs if "动作视频" in p.text]
    print("仍含“动作视频”的段落:", left if left else "无")
    tbl_left = [c.text for t in d2.tables for r in t.rows for c in r.cells if "动作视频" in c.text]
    print("仍含“动作视频”的单元格:", tbl_left if tbl_left else "无")


if __name__ == "__main__":
    main()