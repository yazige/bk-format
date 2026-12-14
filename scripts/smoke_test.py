"""Run a local end-to-end check using synthetic text only."""
from tempfile import TemporaryDirectory
from pathlib import Path

from bk import Document, build, check, digest

def smoke(folder):
    source = folder / "sample.docx"
    doc = Document()
    for line in ("第一章 总则", "第一条 范围", "（一）借阅", "本流程适用于图书借阅。",
                 "第二章 归还", "第二条 期限", "按第一条执行。"):
        doc.add_paragraph(line)
    table = doc.add_table(rows=2, cols=2)
    for cell, value in zip(table._cells, ["事项", "期限", "归还", "7 天"]):
        cell.text = value
    doc.save(source)
    plan = {
        "sha256": digest(source), "title": "图书借阅流程", "start": 0,
        "cover": {"版本": "V1.0", "文件编号": "AD-01-01"},
        "blocks": {str(i): {"role": role} for i, role in
                   enumerate(["h1", "h2", "h3", "p", "h1", "h2", "p"])}
    }
    plan["blocks"]["6"]["refs"] = {"第一条": 1}
    plan["blocks"]["7"] = {"caption": "表 1　借阅期限", "widths": [9, 9]}
    result = build(source, plan, folder / "out", 1)
    check(source, plan, result)
    assert "按第 1.1 条执行。" in [p.text for p in Document(result).paragraphs]
    assert digest(source) == plan["sha256"]
    return result

if __name__ == "__main__":
    with TemporaryDirectory() as tmp:
        smoke(Path(tmp))
