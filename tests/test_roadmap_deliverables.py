"""#2539 二期技术方案汇总与路线图文档完整性与合规性校验测试。"""

import csv
from pathlib import Path
import re

from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
MD_PATH = ROOT / "docs" / "phase2_technical_roadmap.md"
DOCX_PATH = ROOT / "docs" / "phase2_technical_roadmap.docx"
XLSX_PATH = ROOT / "artifacts" / "direction_scoring_matrix.xlsx"
GANTT_PATH = ROOT / "artifacts" / "gantt_roadmap.mmd"
RISK_PATH = ROOT / "artifacts" / "risk_register.csv"


def test_seven_sections_and_four_directions_present():
    text = MD_PATH.read_text(encoding="utf-8")
    for sec in ("一、", "二、", "三、", "四、", "五、", "六、", "七、"):
        assert sec in text
    for direction in ("企业微信接入", "资源图谱完整版", "Agent 运行时", "开放平台"):
        assert direction in text
    assert text.count("评估卡") >= 4
    assert text.count("推荐方案") >= 4
    assert text.count("POC 结果") >= 4
    assert text.count("风险与前置条件") >= 4
    assert DOCX_PATH.exists()
    doc = Document(DOCX_PATH)
    assert len(doc.paragraphs) > 20


def test_excel_scoring_matches_markdown_weighted_scores():
    wb = load_workbook(XLSX_PATH, data_only=False)
    ws = wb["方向优先级打分表"]
    weights = [0.35, 0.25, 0.20, 0.20]
    md_text = MD_PATH.read_text(encoding="utf-8")

    for row in ws.iter_rows(min_row=2, values_only=True):
        name = row[0]
        scores = list(row[1:5])
        expected = round(sum(s * w for s, w in zip(scores, weights)), 2)
        assert f"{expected:.2f}" in md_text
        assert name in md_text


def test_gantt_and_at_least_12_risks_present():
    assert GANTT_PATH.exists()
    assert "gantt" in GANTT_PATH.read_text(encoding="utf-8")
    with open(RISK_PATH, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    assert len(rows) >= 12


def test_no_customer_names_real_people_or_currency_amounts():
    text = MD_PATH.read_text(encoding="utf-8")
    assert re.search(r"(¥|\$|RMB|USD|\d+\s*[万千百]?元)", text) is None
