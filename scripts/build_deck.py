"""Build the deck and one-page summary from a workbook supplied at build time."""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
from pathlib import Path

from openpyxl import load_workbook
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_DATA_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

NAVY = "17365D"
BLUE = "2F75B5"
TEAL = "00A6A6"
ORANGE = "E59A2F"
RED = "C65353"
GREY = "687789"
LIGHT = "E9EEF3"
PALE = "F4F7FA"
WHITE = "FFFFFF"
FOOTER = "Illustrative CDD. Public data, simulated target, synthetic sales data. Not investment advice."
SOURCE_LINE = "Source: workbook; USD at 2025 average rates unless stated."
TITLES = [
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

QUESTION_TITLE = "The question: is TargetCo worth buying, and at what price?"
# Section label shown above each title, in slide order after the cover.
SECTIONS = ["The question", "The answer", "Market", "Market", "Market", "Market", "TargetCo", "TargetCo", "Value and risk", "Value and risk", "Method and limits"]

class Deck:
    def __init__(self, wb, out):
        self.wb = wb
        self.out = Path(out)
        self.out.mkdir(parents=True, exist_ok=True)
        self.prs = Presentation()
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        self.blank = self.prs.slide_layouts[6]

    @staticmethod
    def describe(prs, title):
        c=prs.core_properties; c.author=c.last_modified_by='Kakali Bandyopadhyay'; c.title=title; c.comments=FOOTER

    def rows(self, sheet):
        return list(self.wb[sheet].iter_rows(values_only=True))

    def slide(self, title, _order, source=SOURCE_LINE, notes=""):
        s = self.prs.slides.add_slide(self.blank)
        n = len(self.prs.slides)  # page number follows slide order; the cover is page 1
        self.text(s, .55, .1, 6, .24, SECTIONS[n-2], 12, TEAL, True, margin=0)
        box = s.shapes.add_textbox(Inches(.52), Inches(.28), Inches(12.25), Inches(.8))
        tf = box.text_frame; tf.clear(); tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = title; p.font.name = "Calibri"; p.font.size = Pt(27); p.font.bold = True; p.font.color.rgb = RGBColor.from_string(NAVY)
        self.text(s, .55, 7.04, 8.4, .2, source, 10, GREY)
        self.text(s, 5.15, 7.04, 7.45, .2, FOOTER, 10, GREY, align=PP_ALIGN.RIGHT)
        self.text(s, 12.8, 7.02, .3, .22, str(n), 10, NAVY, align=PP_ALIGN.RIGHT)
        if notes:
            try: s.notes_slide.notes_text_frame.text = notes
            except Exception: pass
        return s

    def text(self, s, x, y, w, h, value, size=16, color=NAVY, bold=False, align=PP_ALIGN.LEFT, fill=None, margin=.05):
        sh = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if fill:
            sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(fill); sh.line.fill.background()
        tf = sh.text_frame; tf.clear(); tf.word_wrap = True
        tf.margin_left = Inches(margin); tf.margin_right = Inches(margin); tf.margin_top = Inches(margin); tf.margin_bottom = Inches(margin)
        p = tf.paragraphs[0]; p.text = str(value); p.alignment = align; p.font.name = "Calibri"; p.font.size = Pt(size); p.font.bold = bold; p.font.color.rgb = RGBColor.from_string(color)
        return sh

    def bullet(self, s, x, y, w, h, items, size=16, accent=TEAL):
        for i, item in enumerate(items):
            self.text(s, x, y+i*h, .22, h, "•", size+1, accent, True)
            self.text(s, x+.28, y+i*h, w-.28, h, item, size, NAVY)

    def chart(self, s, x, y, w, h, cats, series, typ=XL_CHART_TYPE.COLUMN_CLUSTERED, percent=False, legend=True, colors=None, data_labels=True, gridlines=False, label_format=None, label_colors=None):
        d=CategoryChartData(); d.categories=cats
        for name, vals in series: d.add_series(name, vals)
        ch=s.shapes.add_chart(typ,Inches(x),Inches(y),Inches(w),Inches(h),d).chart
        ch.has_legend=legend
        if legend:
            ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False; ch.legend.font.name="Calibri"; ch.legend.font.size=Pt(12)
        ch.has_title=False
        ch.value_axis.has_major_gridlines=gridlines
        if gridlines: ch.value_axis.major_gridlines.format.line.color.rgb=RGBColor.from_string(LIGHT)
        ch.value_axis.tick_labels.font.name="Calibri"; ch.value_axis.tick_labels.font.size=Pt(12)
        ch.category_axis.tick_labels.font.name="Calibri"; ch.category_axis.tick_labels.font.size=Pt(12)
        if percent: ch.value_axis.tick_labels.number_format='0%'
        else: ch.value_axis.tick_labels.number_format='#,##0'
        for i, ser in enumerate(ch.series):
            ser.format.fill.solid(); ser.format.fill.fore_color.rgb=RGBColor.from_string((colors or [BLUE,TEAL,ORANGE,RED])[i % len(colors or [BLUE,TEAL,ORANGE,RED])])
            ser.format.line.fill.background()
            if data_labels:
                stacked=typ==XL_CHART_TYPE.COLUMN_STACKED
                color=(label_colors or [NAVY]*len(ch.series))[i]
                self.label_series(ser, label_format or ('0.0%' if percent else '#,##0.0'), color,
                                  XL_DATA_LABEL_POSITION.CENTER if stacked else XL_DATA_LABEL_POSITION.OUTSIDE_END)
        return ch

    @staticmethod
    def label_series(ser, number_format, color=NAVY, position=XL_DATA_LABEL_POSITION.OUTSIDE_END):
        """Native chart labels. Outside-end is not valid on stacked charts, so callers pass the position."""
        dl=ser.data_labels
        dl.show_value=True; dl.number_format=number_format; dl.number_format_is_linked=False; dl.position=position
        dl.font.name="Calibri"; dl.font.size=Pt(12); dl.font.bold=True; dl.font.color.rgb=RGBColor.from_string(color)

    def table(self, s, x, y, w, h, data, widths=None, font=13, header=True):
        rows=len(data); cols=max(map(len,data)); shp=s.shapes.add_table(rows,cols,Inches(x),Inches(y),Inches(w),Inches(h)); t=shp.table
        if widths:
            for i,fr in enumerate(widths): t.columns[i].width=Inches(w*fr)
        for ri,row in enumerate(data):
            for ci in range(cols):
                cell=t.cell(ri,ci); cell.text=str(row[ci] if ci<len(row) else "")
                cell.margin_left=Inches(.06);cell.margin_right=Inches(.04);cell.margin_top=Inches(.025);cell.margin_bottom=Inches(.025)
                cell.fill.solid(); cell.fill.fore_color.rgb=RGBColor.from_string(NAVY if header and ri==0 else (WHITE if ri%2 else PALE))
                cell.vertical_anchor=MSO_ANCHOR.MIDDLE
                for p in cell.text_frame.paragraphs:
                    p.font.name="Calibri";p.font.size=Pt(font);p.font.color.rgb=RGBColor.from_string(WHITE if header and ri==0 else NAVY);p.font.bold=bool(header and ri==0)
        return shp

    def build(self):
        self.cover();self.question();self.s1();self.s2();self.s3();self.s4();self.s5();self.s6();self.s7();self.s8();self.s9();self.s10()
        self.describe(self.prs,'Commercial due diligence: Singapore and Malaysia packaged food')
        self.prs.save(self.out/'cdd_deck.pptx')
        self.one_pager()

    def cover(self):
        s=self.prs.slides.add_slide(self.blank)
        s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor.from_string(NAVY)
        self.text(s,.9,1.0,11.5,.45,"COMMERCIAL DUE DILIGENCE",16,"9FD8D8",True)
        self.text(s,.9,1.75,11.5,1.9,"Should an investor buy TargetCo?",44,WHITE,True)
        self.text(s,.9,2.95,11.5,1.0,"A packaged-food company selling in Singapore and Malaysia: market, competitive position, improvement plan and risks",22,WHITE)
        self.text(s,.9,4.75,11.5,.7,"Kakali Bandyopadhyay\nDecember 2026",18,WHITE,True)
        self.text(s,.9,6.2,11.5,.7,"Illustrative case study. The market data is public; TargetCo is a simulated company and its sales data is synthetic. No primary interviews were conducted. Not investment advice.",14,"C9D6E2")
        s.notes_slide.notes_text_frame.text="Cover. This is an illustrative commercial due diligence. The market figures come from public sources. TargetCo does not exist: its accounts, products and promotions are simulated so that the method can be shown end to end."

    def question(self):
        top=self.rows('Target'); revenue=next(r[6] for r in top if r[0]=='USD total' and r[2]==2025)
        s=self.slide(QUESTION_TITLE,0,"Source: Target. TargetCo figures synthetic.","Problem statement. An investor must decide whether to buy TargetCo and what to pay. Sales are growing, but that alone does not show whether the company is winning. The three questions set the order of the deck. Source tab: Target.")
        self.text(s,.65,1.2,5.9,.4,"The situation",18,NAVY,True)
        self.text(s,.65,1.62,5.8,1.75,f"An investor is considering TargetCo, a packaged-food company with USD {revenue:.0f}m of sales (synthetic) in Singapore and Malaysia. It sells dairy, snacks, noodles, sauces and bakery products through shops and online.",15)
        self.text(s,.65,3.4,5.9,.4,"The problem",18,NAVY,True)
        self.text(s,.65,3.82,5.8,1.75,"Sales are rising, but so is the market. The seller will expect to be paid for growth and for an improvement plan. The investor needs to know whether TargetCo is winning, and how much of that plan is real.",15)
        self.text(s,6.95,1.2,5.8,.4,"Three questions, and where they are answered",18,NAVY,True)
        rows=[["Question","Slides"],["The answer in one page","3"],["1. Is the market attractive?","4 to 7"],["2. Is TargetCo winning in it?","8 to 9"],["3. What is the improvement plan worth, and what could go wrong?","10 to 11"],["How it was built, and its limits","12"]]
        self.table(s,6.95,1.7,5.75,3.6,rows,[.78,.22],15)
        self.text(s,.65,5.75,12.05,1.0,"Terms used: MY Malaysia, SG Singapore. EBITDA: yearly profit before interest, tax, depreciation and amortisation. Implied share: TargetCo sales as a share of the estimated market. Nutri-Grade: Singapore's nutrition label.",14,GREY,fill=PALE)

    def s1(self):
        regulatory=next(r for r in self.rows('Sources_Other') if r[0]=='REG-008'); deadline=f"mid-{str(regulatory[5])[:4]}"
        s=self.slide(TITLES[0],1,"Source: workbook. TargetCo figures synthetic.","The market is sizeable and growing, while TargetCo has lost share. The value plan adds only a small amount to EBITDA. The plan relies on public market inputs and synthetic TargetCo data, so verify share and trade-spend access before price. Source tabs: Sizing_TopDown, Forecast, Target, Value_Bridge.")
        top=self.rows('Sizing_TopDown'); market=sum(r[7] for r in top[1:] if r[1]==2025)
        hist={(c,yr):sum(r[5] for r in top[1:] if r[0]==c and r[1]==yr) for c in ('MY','SG') for yr in (2021,2025)}
        growth={c:(hist[c,2025]/hist[c,2021])**.25-1 for c in ('MY','SG')}
        target=self.rows('Target'); sh={c:[next(r[3] for r in target if r[0]=='total' and r[1]==c and r[2]==yr) for yr in (2021,2025)] for c in ('MY','SG')}
        vb=self.rows('Value_Bridge'); uplift=next(r[2] for r in vb if r[0]=='Net uplift'); ebitda=next(r[2] for r in vb if r[0]=='Entry EBITDA 2025')
        self.text(s,.65,1.4,3.8,1.05,f"USD {market/1000:.1f}bn",28,NAVY,True);self.text(s,.65,2.32,3.8,.58,f"2025 market; MY {growth['MY']:.1%} and SG {growth['SG']:.1%} annual local-currency growth",15)
        self.text(s,4.7,1.4,3.8,1.05,"Share is falling",25,TEAL,True);self.text(s,4.7,2.32,3.8,.58,f"Synthetic TargetCo · MY {sh['MY'][0]:.2%} → {sh['MY'][1]:.2%} · SG {sh['SG'][0]:.2%} → {sh['SG'][1]:.2%}",15)
        self.text(s,8.8,1.4,3.8,1.05,f"USD {uplift:.1f}m",28,TEAL,True);self.text(s,8.8,2.32,3.8,.58,f"Synthetic TargetCo · annual uplift vs USD {ebitda:.1f}m EBITDA",15)
        self.text(s,.65,3.05,12,.35,"Proceed with four conditions",18,NAVY,True)
        panel=next(r for r in vb if r[0]=='Addressable spend USD m')
        target_spend={c:next(r[8] for r in target if r[0]==c and r[1]==2025) for c in ('MY','SG')}
        hidden={c:1-panel[1 if c=='MY' else 2]/target_spend[c] for c in ('MY','SG')}
        self.bullet(s,.72,3.48,11.8,.48,["Price: no premium for the improvement plan.","Share: management explains the loss by customer and product, with proof it can be stopped.",f"Labelling: tested, costed Singapore noodles and sauces plan before {deadline}.",f"Trade spend: full ledger access; {hidden['MY']:.1%} of Malaysian and {hidden['SG']:.1%} of Singapore trade spend is unexplained by observed promotions."],14)
        self.text(s,.72,5.62,11.8,.7,"Walk away if share loss cannot be explained, or the seller will not open the trade-spend ledger.",15,RED,True,fill="FBEFEE")

    def s2(self):
        rows=self.rows('Sizing_TopDown')[1:]; years=list(range(2021,2026)); vals={c:[] for c in ['MY','SG']}
        for yr in years:
            for c in vals:
                local=sum(r[5] for r in rows if r[0]==c and r[1]==yr)
                fx=next(r[6] for r in rows if r[0]==c and r[1]==2025)
                vals[c].append(local/fx)
        market=sum(vals[c][-1] for c in vals)
        recon=self.rows('Reconciliation'); coverage=next(r[3] for r in recon if r[0]=='total')
        s=self.slide(TITLES[1].replace('USD 7.4bn',f'USD {market/1000:.1f}bn'),2,"Source: Sizing_TopDown, Forecast. USD at 2025 average rates.","Market history is a household-spend estimate in USD, stacked by country. The forecast decelerates from historical growth. There is no independent second public market size. The peer coverage test is a plausibility check, and the MY peer coverage figure is on the slide. Source tabs: Sizing_TopDown, Forecast, Reconciliation.")
        self.text(s,.7,1.08,7.2,.25,"USD m · converted at each country's 2025 average FX rate",14,GREY,True)
        self.chart(s,.55,1.35,7.4,4.75,years,[(c,vals[c]) for c in ['MY','SG']],XL_CHART_TYPE.COLUMN_STACKED,colors=[NAVY,'AAB5C1'],label_format='#,##0',label_colors=[WHITE,NAVY])
        fr=self.rows('Forecast')[1:]; base={c:next(r[4] for r in fr if r[0]==c and r[1]=='Base') for c in ['MY','SG']}
        future=[sum(next(r[6] for r in fr if r[0]==c and r[1]==sc and r[5]==2030)/next(r[6] for r in fr if r[0]==c and r[1]==sc and r[5]==2025)*vals[c][-1] for c in vals) for sc in ['Low','Base','High']]
        self.table(s,8.25,1.5,4.5,1.8,[['2030 case','USD bn'],*[[a,f'{v/1000:.1f}'] for a,v in zip(['Low','Base','High'],future)]],[.65,.35],15)
        histgrowth={c:(vals[c][-1]/vals[c][0])**.25-1 for c in vals}
        self.text(s,8.25,3.55,4.5,1.2,f"2021–25 growth\nMY {histgrowth['MY']:.1%} · SG {histgrowth['SG']:.1%}\n2030 base growth\nMY {base['MY']:.1%} · SG {base['SG']:.1%}",15,NAVY,True)
        self.text(s,8.25,5.0,4.5,.85,f"No second public market size. Peer sales cover {coverage:.1%} of the MY estimate.",14,GREY)

    def s3(self):
        s=self.slide(TITLES[2],3,"Source: Segments. Public data and assumed margins; no TargetCo figures.","Profit pools combine country-level category market sales with midpoint gross margins. Bakery and dairy are the largest pools. Only dairy and snacks have category peers, and there is no public market split by channel. Source tab: Segments.")
        rows=self.rows('Segments')[1:]; cats=['bakery_breakfast','dairy','noodles_convenience','snacks_confectionery','sauces_condiments']; labels=['Bakery','Dairy','Noodles','Snacks','Sauces']; mid=[]; lows=[]; highs=[]
        for c in cats:
            rr=[r for r in rows if r[1]==c]
            mid.append(sum(r[3] for r in rr));lows.append(sum(r[2] for r in rr));highs.append(sum(r[4] for r in rr))
        self.chart(s,.55,1.28,12.15,4.95,labels,[('Low',lows),('Mid',mid),('High',highs)],colors=["D3DAE1",NAVY,"8796A5"],data_labels=False)
        ch=next(sh.chart for sh in s.shapes if sh.has_chart); self.label_series(ch.series[1],'#,##0.0')
        self.text(s,.75,6.25,11.8,.42,"Gross profit, USD m, 2025; mid case labelled. Noodles, sauces and bakery have no category peer; no market split by channel.",14,GREY,True,fill=PALE)

    def s4(self):
        s=self.slide(TITLES[3],4,"Source: Sources_Other, Target. TargetCo figures synthetic.","Household formation and food-price changes support demand without resolving category winners. The identified regulatory change is the Singapore mid-2027 Nutri-Grade extension. Exposure is based on synthetic sales. Source tabs: Sources_Other, Target.")
        other=self.rows('Sources_Other'); regs=[r for r in other if len(r)>5 and isinstance(r[0],str) and r[0] in ('REG-003','REG-007','REG-008')]
        target=self.rows('Target'); exposure=next(r[3] for r in target if r[0]=='REG-008 exposure')
        self.text(s,.65,1.35,5.3,.4,"Demand context",18,NAVY,True)
        top=self.rows('Sizing_TopDown'); source=self.rows('Sources')
        demand=[['Country','Households, growth a year','Food prices, growth a year']]
        for country in ('MY','SG'):
            household={year:next(r[4] for r in top[1:] if r[0]==country and r[1]==year) for year in (2021,2025)}
            cpi={year:next(r[4] for r in source[1:] if r[1]=='food_cpi' and r[2]==country and r[3]==year) for year in (2021,2025)}
            demand.append([country,f'{(household[2025]/household[2021])**.25-1:.1%}',f'{(cpi[2025]/cpi[2021])**.25-1:.1%}'])
        self.table(s,.68,1.95,5.3,1.55,demand,[.24,.38,.38],14)
        self.text(s,.72,3.55,5.25,.8,"SG category growth is survey-scaled, so category differences are not meaningful.",14,GREY)
        self.text(s,6.35,1.35,6.2,.4,"Regulatory milestones",18,NAVY,True)
        table=[['When','Rule','What changes'],
          ['Jan 2025, Malaysia','Sugar duty (REG-003)','RM0.90 a litre; can reach sweetened milk drinks'],
          ['Jan 2026, Singapore','Food label rules (REG-007)','New ingredient, origin and allergen details'],
          ['Mid-2027, Singapore','Nutri-Grade extension (REG-008)','Labels and advertising limits reach sauces and instant noodles']]
        self.table(s,6.3,1.85,6.35,3.2,table,[.27,.29,.44],14)
        self.text(s,.7,5.35,11.8,.9,f"{exposure:.1%} of TargetCo Singapore revenue (synthetic) falls under the mid-2027 extension.",19,TEAL,True,fill=PALE)

    def s5(self):
        rows=self.rows('Peers')[1:]
        s=self.slide(TITLES[4],5,"Source: Peers. Years shown in each metric column.","The peer set spans categories and fiscal-year ends, so growth and margin are directional benchmarks. Missing disclosures remain visible as not disclosed. Operating margin and EBITDA margin are separate measures. Source tab: Peers.")
        data=[['Peer','Growth / FY','Gross margin / FY','Operating margin / FY','EBITDA margin / FY']]
        for r in rows:
            if not r[0]: continue
            growth='Not disclosed' if not isinstance(r[6],(float,int)) else f"{r[6]:.1%} · {r[2]}–{r[3]}"
            gm='Not disclosed' if not isinstance(r[7],(float,int)) else f"{r[7]:.1%} · {r[8]}"
            op=f"{r[9]:.1%} · {r[10]}" if isinstance(r[9],(float,int)) else 'Not disclosed'
            ebitda=f"{r[11]:.1%} · {r[12]}" if isinstance(r[11],(float,int)) else 'Not disclosed'
            data.append([r[0],growth,gm,op,ebitda])
        table=self.table(s,.6,1.65,12.1,4.65,data,[.19,.2,.2,.205,.205],12)
        for ri,row in enumerate(data[1:],1):
            if row[0] in ('Dutch Lady','Farm Fresh'):
                for cell in table.table.rows[ri].cells:
                    cell.fill.solid();cell.fill.fore_color.rgb=RGBColor.from_string('E5F2F0')
                    for para in cell.text_frame.paragraphs:
                        for run in para.runs: run.font.bold=True
        self.text(s,.65,6.42,12,.35,"Different year-ends and reporting bases limit direct comparison.",14,GREY)

    def s6(self):
        s=self.slide(TITLES[5],6,"Source: Target, RightToWin. TargetCo values synthetic.","TargetCo growth trails the Malaysian market in three of the five categories. Implied total share falls in both countries. The right-to-win scorecard is mostly neutral, with no consumer brand data. Singapore sauce share is likely overstated because market size is understated. Source tabs: Target, RightToWin.")
        rows=self.rows('Target'); cats=['dairy','snacks_confectionery','noodles_convenience','sauces_condiments','bakery_breakfast']; names=['Dairy','Snacks','Noodles','Sauces','Bakery']; tg=[];mg=[]
        for c in cats:
            r=next(r for r in rows if r[0]==c and r[1]=='MY' and r[2]==2025);tg.append(r[4]);mg.append(r[5])
        self.text(s,.62,1.08,7,.25,"Malaysia, growth a year 2021–25; TargetCo is synthetic",14,GREY,True)
        losing=[name for name,t,m in zip(names,tg,mg) if t<m]
        self.chart(s,.55,1.35,7.0,4.8,names,[('TargetCo',tg),('Market',mg)],percent=True,colors=[TEAL,'AAB5C1'])
        sh={c:[next(r[3] for r in rows if r[0]=='total' and r[1]==c and r[2]==yr) for yr in (2021,2025)] for c in ('MY','SG')}
        share_text='Implied share\n'+' · '.join(f'{c} {sh[c][0]:.2%} → {sh[c][1]:.2%}' for c in ('MY','SG'))
        rt=self.rows('RightToWin'); score=[r for r in rt if r[0] in ['Brand strength','Share momentum','Channel spread','Cost position','Halal cover','E-commerce','Portfolio fit']]
        self.table(s,7.9,1.3,4.8,3.65,[['Right-to-win','Score'],*[[r[0],r[1]] for r in score]],[.67,.33],14)
        self.text(s,7.92,5.25,4.7,.85,share_text+f"\nLosing share in MY: {', '.join(losing)}",14,NAVY,True,fill=PALE)

    def s7(self):
        rows=self.rows('Promo_Summary')[1:7]; bands=[r[0] for r in rows]; loss=[r[2] for r in rows]
        deep_bands=[r[0] for r in rows if int(r[0].rstrip('%'))>=30]; depth_start=deep_bands[0]
        title=TITLES[6].replace('30%',depth_start)
        s=self.slide(title,7,"Source: Promo_Summary, Sources_Promo. Synthetic pattern by construction.","Loss-making share climbs sharply at the deeper promotion depths. These bands account for a substantial share of promotion spend. The pattern is rule-built into synthetic sales data. Source tabs: Promo_Summary, Sources_Promo.")
        self.chart(s,.55,1.35,7.2,4.8,bands,[('Loss-making share',loss)],percent=True,legend=False,colors=[RED],label_format='0%')
        self.text(s,.62,1.08,7,.25,"Share of promotions losing money, by discount depth; synthetic",14,GREY,True)
        ch=next(sh.chart for sh in s.shapes if sh.has_chart); ch.value_axis.minimum_scale=0; ch.value_axis.maximum_scale=1
        spend=sum(r[7] for r in rows); deep=sum(r[7] for r in rows if r[0] in deep_bands)
        events=sum(r[1] for r in rows); losses=sum(r[1]*r[2] for r in rows); loss_share=losses/events
        self.text(s,8.15,1.65,4.3,.85,f"{loss_share:.1%}",30,RED,True);self.text(s,8.15,2.45,4.3,.55,"of promotions lose money",16,NAVY)
        self.text(s,8.15,3.45,4.3,.65,f"{' and '.join(deep_bands)} depth bands\nUSD {deep:.2f}m of {spend:.2f}m spend · {deep/spend:.1%}",15,NAVY,True)
        self.text(s,8.15,4.6,4.3,.8,"The pattern is built into the synthetic data.",14,GREY,fill=PALE)

    def s8(self):
        vb=self.rows('Value_Bridge');
        net=next(r for r in vb if r[0]=='Net uplift')
        s=self.slide(TITLES[7].replace('USD 0.5m',f'USD {net[2]:.1f}m'),8,"Source: Value_Bridge, Target. TargetCo figures synthetic.","The base case starts with entry EBITDA and applies promotion reallocation, price-pack improvement, and running cost to reach the run-rate. The plan estimate is much smaller than the cost of an extra EBITDA multiple turn. The value plan is illustrative and haircut for coverage and realisation. Source tabs: Value_Bridge, Target.")
        entry=next(r for r in vb if r[0]=='Entry EBITDA 2025')
        gain=next(r for r in vb if r[0]=='Gain')
        price=next(r for r in vb if r[0]=='Price-pack gain')
        cost=next(r for r in vb if r[0]=='Running cost')
        net=next(r for r in vb if r[0]=='Net uplift')
        runrate=next(r for r in vb if r[0]=='Run-rate EBITDA')
        value=next(r for r in vb if r[0]=='Value added')
        base_ebitda=entry[2]; base_uplift=net[2]; base_value=value[2]
        self.text(s,.62,1.2,5.95,.3,"Base case, USD m · axis starts at 24",14,GREY,True)
        current=entry[2]
        bases=[24,entry[2],entry[2]+gain[2],entry[2]+gain[2]+price[2]+cost[2],24]
        bars=[entry[2]-24,gain[2],price[2],abs(cost[2]),runrate[2]-24]
        wc=CategoryChartData(); wc.categories=['Entry EBITDA','Promotion spend','Price-pack','Running cost','Run-rate']
        wc.add_series('Invisible base',bases); wc.add_series('Bridge value',[max(0,v) for v in bars]); wc.add_series('Label space',[0,.3,.3,.3,0])
        chart=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED,Inches(.55),Inches(1.52),Inches(6.15),Inches(3.22),wc).chart
        chart.has_legend=False; chart.has_title=False
        chart.value_axis.minimum_scale=24; chart.value_axis.maximum_scale=26.5
        chart.value_axis.has_major_gridlines=False
        chart.value_axis.tick_labels.font.name='Calibri'; chart.value_axis.tick_labels.font.size=Pt(12); chart.value_axis.tick_labels.number_format='0.0'
        chart.category_axis.tick_labels.font.name='Calibri'; chart.category_axis.tick_labels.font.size=Pt(12)
        chart.series[0].format.fill.background(); chart.series[0].format.line.fill.background()
        chart.series[2].format.fill.background(); chart.series[2].format.line.fill.background()
        chart.series[1].format.fill.solid(); chart.series[1].format.fill.fore_color.rgb=RGBColor.from_string(TEAL); chart.series[1].format.line.fill.background()
        # Labels show the true value, not the drawn height, so each is set as text on its own bar.
        for i,(v,color) in enumerate(zip([entry[2],gain[2],price[2],cost[2],runrate[2]],[NAVY,TEAL,TEAL,RED,NAVY])):
            point=chart.series[1].points[i]
            point.format.fill.solid(); point.format.fill.fore_color.rgb=RGBColor.from_string(color)
            tall=i in (0,4)
            holder=point if tall else chart.series[2].points[i]
            tf=holder.data_label.text_frame; tf.text=f'{v:.2f}'; run=tf.paragraphs[0].runs[0]
            run.font.name='Calibri'; run.font.size=Pt(12); run.font.bold=True
            run.font.color.rgb=RGBColor.from_string(WHITE if tall else NAVY)
            holder.data_label.position=XL_DATA_LABEL_POSITION.CENTER if tall else XL_DATA_LABEL_POSITION.INSIDE_BASE
        range_rows=[['Bridge item','Low','Base','High'],
          ['Promotion spend',f'{gain[1]:.2f}',f'{gain[2]:.2f}',f'{gain[3]:.2f}'],
          ['Price-pack',f'{price[1]:.2f}',f'{price[2]:.2f}',f'{price[3]:.2f}'],
          ['Running cost',f'{cost[1]:.2f}',f'{cost[2]:.2f}',f'{cost[3]:.2f}'],
          ['Net uplift',f'{net[1]:.2f}',f'{net[2]:.2f}',f'{net[3]:.2f}'],
          ['Value added',f'{value[1]:.2f}',f'{value[2]:.2f}',f'{value[3]:.2f}']]
        self.table(s,.62,4.82,12.05,1.95,range_rows,[.46,.18,.18,.18],14)
        self.text(s,7.15,1.55,5.35,.62,f"Entry EBITDA  USD {base_ebitda:.1f}m",17,NAVY,True)
        self.text(s,7.15,2.35,5.35,.62,f"Base uplift  USD {base_uplift:.1f}m a year",19,TEAL,True)
        self.text(s,7.15,3.15,5.35,1.1,f"One extra EBITDA turn costs USD {base_ebitda:.1f}m.\nBase plan value: USD {base_value:.1f}m.",16,RED,True,fill=PALE)

    def s9(self):
        s=self.slide(TITLES[8],9,"Source: Risks, Value_Bridge. TargetCo values synthetic.","In the low case the plan loses money after its running cost. The three quantified mid-case risks each exceed the base plan uplift, with input costs the largest. The register identifies diligence needed on share, regulation, input costs, trade spend outside the panel, and modern-trade dependence. Estimates are sensitivities, not probability-weighted forecasts. Source tabs: Risks, Value_Bridge, Target.")
        risk=self.rows('Risks'); quant=[r for r in risk[1:] if isinstance(r[0],str) and r[0] not in ('Risk register',) and isinstance(r[1],(int,float))][:3]
        vb=self.rows('Value_Bridge'); upl=next(r for r in vb if r[0]=='Net uplift')
        names=['Nutri-Grade','Input costs','Share loss','Plan']
        # Signed effect on EBITDA: risks are losses, the plan is negative in its low case.
        mild,mid,severe=[[r[k] for r in quant]+[upl[k]] for k in (1,2,3)]
        self.text(s,.62,1.12,6.3,.32,"Yearly EBITDA at risk (risks) and gained (plan), USD m",14,GREY,True)
        self.chart(s,.55,1.5,6.5,4.95,names,[('Mild / low',mild),('Mid / base',mid),('Severe / high',severe)],colors=["AAB5C1",TEAL,NAVY],label_format='0.0')
        chart9=next(sh.chart for sh in s.shapes if sh.has_chart); chart9.value_axis.minimum_scale=-5; chart9.value_axis.maximum_scale=2
        chart9.value_axis.tick_labels.number_format='0'; chart9.value_axis.tick_labels.number_format_is_linked=False
        chart9.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
        regs=[]; inreg=False
        for r in risk:
            if r[0]=='Risk register': inreg=True; continue
            if inreg and r[0]: regs.append(r)
        def score(v): return {'High':3,'Medium':2,'Low':1}.get(v,0)
        ranked=sorted(regs,key=lambda r:-(score(r[3])*score(r[4])))[:5]
        data=[['Risk (scored likelihood × impact, 1 to 3)','Score','What to ask for']]+[[str(r[0]),f"{score(r[3])}×{score(r[4])}",str(r[5])] for r in ranked]
        self.table(s,7.2,1.28,5.55,5.35,data,[.42,.12,.46],14)

    def s10(self):
        s=self.slide(TITLES[9],10,"Source: cdd_model.xlsx, all tabs; docs\\METHOD.md","The analysis uses public data and synthetic TargetCo sales. It does not include interviews, customer work, or validated shares. Proxy shares are used for Malaysia, Singapore sauces and Malaysian dairy are likely understated, and peer market shares are unavailable. Judgement settings drive the forecast and value plan. Rounded figures may not add up. Source tabs: all tabs in cdd_model.xlsx; docs\\METHOD.md.")
        left=["Public market and household inputs were mapped to categories.","Historical size uses household spend, household counts and FX.","Forecasts apply low, base and high volume and price settings.","Profit pools pair segment sales with gross-margin ranges.","TargetCo and promotion records are synthetic; assumptions are judgemental."]
        self.text(s,.65,1.35,5.8,.4,"Method",18,NAVY,True);self.bullet(s,.68,1.9,5.9,.72,left,14)
        self.text(s,6.7,1.35,5.9,.4,"Limits",18,NAVY,True)
        self.bullet(s,6.73,1.9,5.9,.72,["No primary interviews.","TargetCo data are simulated; rule-built promotion patterns.","Malaysia category shares are proxies; SG sauces and MY dairy likely understated.","No peer market shares; judgement settings remain material."],14,TEAL)
        self.text(s,.68,5.92,11.8,.65,"Rounded figures may not add up. USD at 2025 average rates unless stated.",14,GREY,True,fill=PALE)

    def one_pager(self):
        p=Presentation();p.slide_width=Inches(8.27);p.slide_height=Inches(11.69);s=p.slides.add_slide(p.slide_layouts[6])
        top=self.rows('Sizing_TopDown'); forecast=self.rows('Forecast'); segments=self.rows('Segments'); bridge=self.rows('Value_Bridge'); target=self.rows('Target'); risks=self.rows('Risks')
        market=sum(r[7] for r in top[1:] if r[1]==2025)
        entry=next(r[2] for r in bridge if r[0]=='Entry EBITDA 2025'); uplift=next(r[2] for r in bridge if r[0]=='Net uplift')
        country_2025={c:sum(r[7] for r in top[1:] if r[0]==c and r[1]==2025) for c in ('MY','SG')}
        cases={sc:sum(next(r[6] for r in forecast[1:] if r[0]==c and r[1]==sc and r[5]==2030)/next(r[6] for r in forecast[1:] if r[0]==c and r[1]==sc and r[5]==2025)*country_2025[c] for c in ('MY','SG'))/1000 for sc in ('Low','Base','High')}
        basegrowth={c:next(r[4] for r in forecast[1:] if r[0]==c and r[1]=='Base') for c in ('MY','SG')}
        pools={cat:sum(r[3] for r in segments[1:] if r[1]==cat) for cat in ('bakery_breakfast','dairy')}
        riskrows=risks[1:4]
        spend=next(r for r in bridge if r[0]=='Addressable spend USD m')
        totalspend={c:next(r[8] for r in target if r[0]==c and r[1]==2025) for c in ('MY','SG')}
        hidden={c:1-spend[1 if c=='MY' else 2]/totalspend[c] for c in ('MY','SG')}
        def t(x,y,w,h,txt,size=11,color=NAVY,bold=False,fill=None):
            sh=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h));
            if fill: sh.fill.solid();sh.fill.fore_color.rgb=RGBColor.from_string(fill)
            tf=sh.text_frame;tf.clear();tf.word_wrap=True;tf.margin_left=Inches(.08);tf.margin_right=Inches(.06);tf.margin_top=Inches(.04)
            q=tf.paragraphs[0];q.text=txt;q.font.name='Calibri';q.font.size=Pt(size);q.font.bold=bold;q.font.color.rgb=RGBColor.from_string(color)
        t(.4,.32,7.45,.75,"Should we invest in TargetCo?",25,NAVY,True)
        t(.4,1.12,7.45,.85,"Invest with conditions, at no premium. A growing market is offset by share loss and limited plan value.",15,TEAL,True,PALE)
        t(.4,2.08,7.4,.28,"Four conditions",14,NAVY,True)
        reg008=next(r for r in self.rows('Sources_Other') if r[0]=='REG-008'); deadline=f"mid-{str(reg008[5])[:4]}"
        t(.43,2.42,7.35,1.0,f"Price: no premium for the improvement plan.\nShare: explain losses by customer and product, with proof they can stop.\nLabelling: tested, costed SG noodles and sauces plan before {deadline}.\nTrade spend: full ledger access; {hidden['MY']:.1%} of Malaysian and {hidden['SG']:.1%} of Singapore trade spend is unexplained.",11,NAVY)
        t(.43,3.45,7.35,.25,"Walk away if share loss cannot be explained, or ledger access is refused.",10.5,RED,True)
        t(.42,3.8,2.35,.75,f"USD {market/1000:.1f}bn\nMarket",14,NAVY,True,PALE)
        t(2.95,3.8,2.35,.75,f"USD {entry:.1f}m\nSynthetic EBITDA",14,NAVY,True,PALE)
        t(5.48,3.8,2.35,.75,f"USD {uplift:.1f}m\nSynthetic annual plan uplift",14,NAVY,True,PALE)
        t(.42,4.68,7.4,.32,"Market and risk snapshot",14,NAVY,True)
        t(.42,5.0,3.55,.25,"Market, USD bn at 2025 exchange rates",10.5,NAVY,True)
        years=sorted({r[1] for r in top[1:] if isinstance(r[1],int)})
        historical={c:[sum(r[5] for r in top[1:] if r[0]==c and r[1]==yr)/next(r[6] for r in top[1:] if r[0]==c and r[1]==2025) for yr in years] for c in ('MY','SG')}
        self.chart(s,.42,5.3,3.55,1.5,years,[(c,[v/1000 for v in historical[c]]) for c in ('MY','SG')],XL_CHART_TYPE.COLUMN_STACKED,colors=[NAVY,'AAB5C1'],label_format='0.0',label_colors=[WHITE,NAVY])
        one=next(sh.chart for sh in s.shapes if sh.has_chart); one.value_axis.visible=False
        rdata=[['Mid-case risk','USD m']]+[[label,f'{r[2]:.1f}'] for label,r in zip(('Nutri-Grade','Input costs','Share loss'),riskrows)]
        self.table(s,4.15,5.0,3.65,1.8,rdata,[.72,.28],10.5)
        t(.42,6.88,7.4,.32,"Top diligence questions",14,NAVY,True)
        t(.42,7.24,7.4,1.25,"• Customer and SKU share history, channel and competitor wins/losses\n• Singapore nutrition tests, package labels, reformulation and timing\n• Commodity exposure, contracts and pass-through history\n• Retailer concentration and terms; full trade-spend ledger",11,NAVY)
        t(.42,8.68,7.4,.3,"Method and limits",14,NAVY,True)
        t(.42,9.03,7.4,1.45,"Public market and household inputs; synthetic TargetCo and promotion data; illustrative assumptions. No interviews. Malaysia category shares are proxies. Singapore sauces and Malaysian dairy are likely understated. No peer market shares. USD at 2025 average rates unless stated.",10.7,GREY)
        t(.42,10.78,7.4,.55,"Illustrative CDD. Public data, simulated target, synthetic sales data. Not investment advice.",10,GREY)
        self.describe(p,'Commercial due diligence: one-page summary')
        p.save(self.out/'cdd_one_pager.pptx')
        # PDF exported by LibreOffice, preserving the authored slide.
        exe=os.environ.get('LIBREOFFICE') or shutil.which('soffice') or str(Path('C:/Program Files/LibreOffice/program/soffice.exe'))
        subprocess.run([exe,'--headless','--convert-to','pdf','--outdir',str(self.out),str(self.out/'cdd_one_pager.pptx')],check=True,capture_output=True)

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--workbook',required=True);ap.add_argument('--out',default='deck');a=ap.parse_args()
    wb=load_workbook(a.workbook,read_only=True,data_only=True)
    Deck(wb,a.out).build()
if __name__=='__main__': main()
