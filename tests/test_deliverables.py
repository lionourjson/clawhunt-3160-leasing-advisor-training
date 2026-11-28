from pathlib import Path
import re
from pptx import Presentation
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
DECK = ROOT / 'deliverables' / 'advisor-training-deck.pptx'
PDF = ROOT / 'deliverables' / 'advisor-training-deck.pdf'
SVG = ROOT / 'deliverables' / 'wireframe.svg'


def slide_text(slide):
    return '\n'.join(shape.text for shape in slide.shapes if shape.has_text_frame)


def all_text():
    prs = Presentation(DECK)
    return '\n'.join(slide_text(s) for s in prs.slides)


def test_page_count_and_native_notes():
    prs = Presentation(DECK)
    assert 28 <= len(prs.slides) <= 32
    assert all(s.notes_slide.notes_text_frame.text.strip() for s in prs.slides)


def test_required_lead_states_and_sources_are_listed():
    text = all_text()
    states = ['新线索', '已联系', '已预约参观', '已到访', '方案中', '谈判中', '已签约', '已流失']
    sources = ['官网入会申请', '官网参观预约', '活动', '转介绍', '伙伴推荐', '主动拓展']
    assert all(x in text for x in states)
    assert all(x in text for x in sources)


def test_business_rules_and_eight_chapters_are_present():
    text = all_text()
    for phrase in ['业务员工作台', '线索', '漏斗', '报价合同', '房态', '业绩',
                   '意向明确且 3 个月内入驻', '1 个工作日内', '折扣超出本人权限',
                   '主管审批', '电子签', '最长 7 天', '复核队列',
                   '不得让 AI 直接对外发送', 'AI 不计算金额', '报价金额只能来自报价单']:
        assert phrase in text
    for chapter in ['招商流程', '线索分级', '官网线索', '参观', '合同', '房态', '业绩', 'Agent']:
        assert chapter in text


def test_pdf_matches_deck_page_count_and_contains_key_content():
    reader = PdfReader(str(PDF))
    assert len(reader.pages) == len(Presentation(DECK).slides)
    text = '\n'.join(page.extract_text() or '' for page in reader.pages)
    for phrase in ['折扣超出本人权限', '主管审批', '已预约参观', '主动拓展', '维修中']:
        assert phrase in text


def test_no_numeric_price_examples_are_unlabeled():
    text = all_text()
    monetary_lines = [line for line in text.splitlines()
                      if re.search(r'(?:¥|￥|人民币|\$)\s*\d|\d[\d,]*(?:\.\d+)?\s*(?:元|万元|人民币)', line)]
    assert all('虚构' in line or '示意' in line for line in monetary_lines)


def test_wireframe_is_editable_svg_and_uses_fictional_ui_labels():
    text = SVG.read_text(encoding='utf-8')
    for label in ['业务员工作台', '线索', '漏斗', '报价合同', '房态', '业绩', '线框不连接真实系统']:
        assert label in text
    assert text.lstrip().startswith('<svg')
