from __future__ import annotations

import os
from pathlib import Path

from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
DECK = ROOT / "deck" / "cdd_deck.pptx"
EXPECTED_TITLES = [
    "Invest with conditions: a growing market, but no premium for the improvement plan",
    "The market is worth USD 7.4bn and should keep growing, more slowly",
    "Bakery and dairy hold the largest gross-profit pools",
    "Demand is steady; labelling rules are the change to plan for",
    "Peer growth ran from flat to 19% a year, and dairy earns the best margins",
    "TargetCo is in the right categories but losing share in them",
    "Promotions at 30% off or deeper almost never pay back",
    "The improvement plan adds USD 0.5m a year, too little to pay for",
    "Cost inflation and lost share matter far more than the plan",
    "How this was built, and what it cannot tell you",
]


def texts(slide):
    out=[]
    for sh in slide.shapes:
        if sh.has_text_frame:
            out.append(sh.text_frame.text)
        if sh.has_table:
            out.extend(cell.text for row in sh.table.rows for cell in row.cells)
    return "\n".join(out)


def fmt(value, decimals=1):
    return f"{value:.{decimals}f}"


def test_deck_matches_workbook_and_layout():
    workbook_path=Path(os.environ.get("CDD_WORKBOOK",ROOT / "model" / "cdd_model.xlsx"))
    assert workbook_path.is_file(), f"workbook not found: {workbook_path}"
    assert DECK.is_file()
    wb=load_workbook(workbook_path,read_only=True,data_only=True)
    prs=Presentation(DECK)
    assert len(prs.slides)==12
    every=list(prs.slides); cover,question,content=every[0],every[1],every[2:]
    assert "Should an investor buy TargetCo?" in texts(cover) and "COMMERCIAL DUE DILIGENCE" in texts(cover)
    assert "simulated company" in texts(cover) and "Not investment advice." in texts(cover)
    assert "The question: is TargetCo worth buying, and at what price?" in texts(question)
    assert all(word in texts(question) for word in ("The situation","The problem","Three questions","synthetic"))
    for number,slide in enumerate(every[1:],2):
        labels=[sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
        assert str(number) in labels, f"page number {number} missing"

    target=list(wb["Target"].iter_rows(values_only=True))
    top=list(wb["Sizing_TopDown"].iter_rows(values_only=True))
    seg=list(wb["Segments"].iter_rows(values_only=True))
    promo=list(wb["Promo_Summary"].iter_rows(values_only=True))[1:7]
    bridge=list(wb["Value_Bridge"].iter_rows(values_only=True))
    peer_rows=list(wb["Peers"].iter_rows(values_only=True))[1:]
    byname={r[0]:r for r in bridge if r and r[0]}

    market=sum(r[7] for r in top[1:] if r[1]==2025)
    uplift=byname["Net uplift"][2]
    entry=byname["Entry EBITDA 2025"][2]
    expected=[t.replace("USD 7.4bn",f"USD {market/1000:.1f}bn").replace("USD 0.5m",f"USD {uplift:.1f}m") for t in EXPECTED_TITLES]
    for i,(slide,title) in enumerate(zip(content,expected),1):
        alltext=texts(slide)
        assert title in alltext, f"slide {i} title missing or mismatched"
        assert "Illustrative CDD." in alltext, f"slide {i} footer missing"
        for sh in slide.shapes:
            assert sh.left >= 0 and sh.top >= 0, f"slide {i} shape starts outside canvas"
            assert sh.left+sh.width <= prs.slide_width+1000, f"slide {i} shape exceeds right edge"
            assert sh.top+sh.height <= prs.slide_height+1000, f"slide {i} shape exceeds bottom edge"
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    size=para.font.size.pt if para.font.size else None
                    if size is not None:
                        footer=sh.top >= prs.slide_height-Inches(0.55)
                        chart_label=(i in (2,3,6,7,8,9) and 11.5 <= size < 14 and sh.top < Inches(6.5))
                        section_label=(sh.top < Inches(0.25) and size >= 12)
                        assert size >= 14 or (footer and size >= 10) or chart_label or section_label, f"slide {i} body text under 14 pt"
            if sh.has_table:
                minimum=12 if i==5 else 14
                for row in sh.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            size=para.font.size.pt if para.font.size else None
                            assert size is None or size >= minimum, f"slide {i} table text under {minimum} pt"
            if sh.has_chart:
                chart=sh.chart
                for axis in (chart.category_axis,chart.value_axis):
                    assert axis.tick_labels.font.size is None or axis.tick_labels.font.size.pt >= 12, f"slide {i} chart labels under 12 pt"
        if i in (1,4,6,7,8,9): assert "synthetic" in alltext.lower(), f"slide {i} lacks synthetic label"

    slide1=texts(content[0]); slide2=texts(content[1]); slide3=texts(content[2])
    assert f"USD {market/1000:.1f}bn" in slide1
    assert f"USD {entry:.1f}m" in slide1
    assert f"USD {uplift:.1f}m" in slide1
    chart3=next(sh.chart for sh in content[2].shapes if sh.has_chart)
    expected_mid=[sum(r[3] for r in seg[1:] if r[1]==cat) for cat in ("bakery_breakfast","dairy","noodles_convenience","snacks_confectionery","sauces_condiments")]
    assert all(abs(a-b)<0.01 for a,b in zip(chart3.series[1].values,expected_mid))
    assert chart3.series[1].data_labels.font.size.pt >= 12
    chart2=next(sh.chart for sh in content[1].shapes if sh.has_chart)
    for j,c in enumerate(("MY","SG")):
        fx=next(r[6] for r in top[1:] if r[0]==c and r[1]==2025)
        actual=sum(r[5] for r in top[1:] if r[0]==c and r[1]==2025)/fx
        assert abs(chart2.series[j].values[-1]-actual)<0.01
    chart6=next(sh.chart for sh in content[5].shapes if sh.has_chart)
    expected_target=[next(r[4] for r in target if r[0]==cat and r[1]=='MY' and r[2]==2025) for cat in ('dairy','snacks_confectionery','noodles_convenience','sauces_condiments','bakery_breakfast')]
    expected_market=[next(r[5] for r in target if r[0]==cat and r[1]=='MY' and r[2]==2025) for cat in ('dairy','snacks_confectionery','noodles_convenience','sauces_condiments','bakery_breakfast')]
    assert list(chart6.series[0].values)==expected_target
    assert list(chart6.series[1].values)==expected_market
    assert f"{uplift:.2f}" in texts(content[7])
    total_events=sum(r[1] for r in promo); total_losses=sum(r[1]*r[2] for r in promo)
    assert f"{total_losses/total_events:.1%}" in texts(content[6])
    chart7=next(sh.chart for sh in content[6].shapes if sh.has_chart)
    assert chart7.value_axis.maximum_scale == 1
    assert all(r[0] in texts(content[6]) for r in promo if r[0] in ("30%","33%"))
    assert "New ingredient, origin and allergen details" in texts(content[3])
    assert "Operating margin / FY" in texts(content[4]) and "EBITDA margin / FY" in texts(content[4])
    chart8=next(sh.chart for sh in content[7].shapes if sh.has_chart)
    assert chart8.chart_type == 57 or chart8.value_axis.minimum_scale == 24
    assert chart8.value_axis.minimum_scale == 24 and chart8.value_axis.maximum_scale == 26.5
    assert "yearly ebitda at risk" in texts(content[8]).lower()
    assert "cdd_model.xlsx, all tabs; docs\\method.md" in texts(content[9]).lower()
    assert [round(chart2.series[j].values[k]) for j in (0,1) for k in (0,4)] == [4338,5463,1583,1918]
    chart9=next(sh.chart for sh in content[8].shapes if sh.has_chart)
    for series,column in zip(chart9.series,(1,2,3)):
        assert abs(series.values[3]-byname["Net uplift"][column])<1e-9, "slide 9 must keep the sign of the plan"
        assert all(value<0 for value in series.values[:3]), "slide 9 risks are losses"
    for number,slide in enumerate(content,1):
        for shape in slide.shapes:
            if shape.has_chart and "STACKED" in shape.chart.chart_type.name:
                positions=[el.get("val") for el in shape.chart._chartSpace.iter() if el.tag.endswith("}dLblPos")]
                assert "outEnd" not in positions, f"slide {number}: outside-end labels are not valid on stacked charts"
    one=Presentation(ROOT/"deck"/"cdd_one_pager.pptx")
    assert len(one.slides)==1
    for sh in one.slides[0].shapes:
        if sh.has_text_frame:
            for para in sh.text_frame.paragraphs:
                size=para.font.size.pt if para.font.size else None
                if size is not None:
                    assert size >= 10 or sh.top >= one.slide_height-Inches(0.55), "one-pager text under 10 pt"

