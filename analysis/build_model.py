"""Build the P2 top-down sizing, peer plausibility check, and forecast workbook."""
from __future__ import annotations

from pathlib import Path
import math

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    from .load_data import load_macro_food_fx, load_listed_peers
except ImportError:  # direct script execution
    from load_data import load_macro_food_fx, load_listed_peers

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "model" / "cdd_model.xlsx"
CATEGORIES = ["dairy", "snacks_confectionery", "noodles_convenience", "sauces_condiments", "bakery_breakfast"]
YEARS = list(range(2021, 2026))
CHECKS = {
    ("MY",2021):(18584.4,4485.4),("MY",2022):(20154.1,4579.4),("MY",2023):(21200.9,4648.7),("MY",2024):(22377.8,4889.8),("MY",2025):(23407.5,5463.4),
    ("SG",2021):(2070.3,1541.0),("SG",2022):(2193.4,1590.9),("SG",2023):(2348.0,1748.6),("SG",2024):(2440.6,1826.5),("SG",2025):(2507.4,1917.8),
}
FORECAST_CHECKS = {"MY":(26182.7,29265.8,32452.3),"SG":(2743.8,2878.8,3253.5)}

def build_model(output_path: Path | str | None = None) -> Path:
    output_path = Path(output_path) if output_path is not None else OUT
    peers = load_listed_peers()
    wb = Workbook()
    readme = wb.active; readme.title = "README"
    sources = wb.create_sheet("Sources"); peer_sources = wb.create_sheet("Sources_Peers"); ass = wb.create_sheet("Assumptions")
    sizing = wb.create_sheet("Sizing_TopDown"); rec = wb.create_sheet("Reconciliation")
    forecast = wb.create_sheet("Forecast"); checks = wb.create_sheet("Checks")
    readme.append(["Illustrative CDD on public data and a simulated target, synthetic sales data, illustrative assumptions. No primary interviews were conducted. Not investment advice."])
    readme.append(["P2 market sizing and forecast. Rebuild with python analysis/build_model.py. Blue values are judgement inputs, green cells link to Sources, black cells are formulas."])
    readme.append(["MY household counts use the survey base for spend. Mid-year household estimates are used only for growth rates. SG includes resident households only."])
    readme.append(["MY 2019 published subgroups can sum to one more than the total due to rounding. MY n.e.c. split is the weakest proxy and drives noodles and sauces."])
    readme.append(["SG and MY CPI bases differ. Only within-country CPI ratios are used. SG 2025 CPI is published to one decimal."])
    readme.append(["Nestlé revenue includes beverages. Delfi Regional Markets include the Philippines. Peer fiscal years differ. Peer figures are a plausibility test, not a second market size."])
    sources.append(["id","metric","country","year","value","unit","currency","source_name","url","publication_year","page_or_table"])
    source_row = {}
    source_columns = ["id","metric","country","year","value","unit","currency","source_name","url","publication_year","page_or_table"]
    for _, row in load_macro_food_fx().iterrows():
        vals = [row[c] for c in source_columns]
        sources.append(vals); source_row[str(row["id"])] = sources.max_row
    peer_columns = list(peers.columns)
    peer_sources.append(peer_columns)
    peer_source_row = {}
    for _, row in peers.iterrows():
        peer_sources.append([row[c] for c in peer_columns])
        geography = "" if "geography" not in row or __import__("pandas").isna(row.get("geography")) else str(row.get("geography"))
        peer_source_row[(str(row["id"]), str(row["metric"]), int(row["fiscal_year"]), geography)] = peer_sources.max_row
    assumptions = [
        ("MY dairy share",f"=(Sources!E{source_row['sg_hes_d_milk_other_dairy_products_and_eggs_2023']}-Sources!E{source_row['sg_hes_d_eggs_2023']})/Sources!E{source_row['sg_hes_d_milk_other_dairy_products_and_eggs_2023']}","share","SG detailed item mix proxy for MY milk, cheese & eggs"),
        ("MY bakery share",f"=(Sources!E{source_row['sg_hes_d_bread_2023']}+Sources!E{source_row['sg_hes_d_cakes_and_pastries_2023']}+Sources!E{source_row['sg_hes_d_breakfast_cereals_2023']})/(Sources!E{source_row['sg_hes_d_rice_and_cereal_products_2023']}-Sources!E{source_row['sg_hes_d_rice_2023']})","share","SG detailed item mix proxy for MY bread & other cereals"),
        ("MY noodles share in bread & cereals",f"=Sources!E{source_row['sg_hes_d_macaroni_noodles_and_similar_pasta_products_2023']}/(Sources!E{source_row['sg_hes_d_rice_and_cereal_products_2023']}-Sources!E{source_row['sg_hes_d_rice_2023']})","share","SG detailed item mix proxy for MY bread & other cereals"),
        ("MY snacks share in bread & cereals",f"=Sources!E{source_row['sg_hes_d_biscuits_and_cookies_2023']}/(Sources!E{source_row['sg_hes_d_rice_and_cereal_products_2023']}-Sources!E{source_row['sg_hes_d_rice_2023']})","share","SG detailed item mix proxy for MY bread & other cereals"),
        ("MY snacks share in sugar group",f"=(Sources!E{source_row['sg_hes_d_chocolate_cocoa_and_cocoa_based_food_products_2023']}+Sources!E{source_row['sg_hes_d_ice_ice_cream_and_sorbet_2023']}+Sources!E{source_row['sg_hes_d_sugar_confectionery_and_desserts_n_e_c_2023']})/Sources!E{source_row['sg_hes_d_sugar_confectionery_and_desserts_2023']}","share","SG detailed item mix proxy for MY sugar, chocolate & confectionery"),
        ("MY noodles share in food products n.e.c.",f"=Sources!E{source_row['sg_hes_d_ready_made_food_2023']}/Sources!E{source_row['sg_hes_d_ready_made_food_and_other_food_products_n_e_c_2023']}","share","Weakest proxy. Drives MY noodles and sauces."),
        ("MY sauces share in food products n.e.c.",f"=Sources!E{source_row['sg_hes_d_salt_condiments_and_sauces_2023']}/Sources!E{source_row['sg_hes_d_ready_made_food_and_other_food_products_n_e_c_2023']}","share","Weakest proxy. Drives MY noodles and sauces."),
        ("MY proxy sensitivity",0.25,None,None,"share","Sensitivity around each SG-derived MY in-scope share","judgement"),
        ("Trade margin",0.25,0.20,0.30,"share","Judgement used to convert peer revenue to shelf price", "judgement"),
        ("Nestle in-scope share",0.40,0.30,0.50,"share","Judgement; group revenue includes beverages", "judgement"),
        ("Apollo local market share",0.7416,None,None,"share","FY2024 local market share disclosed by company", "derived from source"),
        ("Peer coverage boundary",0.50,0.50,1.00,"share","Flag category coverage above 50%; fail above 100%", "judgement"),
        ("Months per year",12,None,None,"months","Calendar conversion for monthly household spend", "derived from source"),
        ("Local currency per million",1000000,None,None,"LCU m","Scale local currency amounts to millions", "derived from source"),
        ("Check tolerance",0.001,None,None,"relative","Section 4 check figure tolerance of 0.1%", "judgement"),
        ("Volume low divisor",2,None,None,"multiple","Judgement: low volume growth is half of base", "judgement"),
        ("Volume high increment",0.005,None,None,"share","Judgement: add 0.5 percentage points to base", "judgement"),
        ("Share momentum strong threshold",0.01,None,None,"share","Judgement threshold", "judgement"),
        ("Share momentum weak threshold",-0.01,None,None,"share","Judgement threshold", "judgement"),
        ("Portfolio fit strong threshold",0.50,None,None,"share","Judgement threshold", "judgement"),
        ("Portfolio fit neutral threshold",0.30,None,None,"share","Judgement threshold", "judgement"),
    ]
    ass.append(["id","value","low","high","unit","rationale","type"])
    arow={}
    for x in assumptions:
        if x[0].startswith("MY ") and "share" in x[0]:
            # Live source-derived proxy with a visible ±25% sensitivity band.
            identifier, value_formula, unit, rationale = x
            low_formula=f"=B{ass.max_row+1}*(1-$B$9)"
            high_formula=f"=B{ass.max_row+1}*(1+$B$9)"
            ass.append([identifier,value_formula,low_formula,high_formula,unit,rationale,"judgement"])
        elif len(x)==4:
            identifier,value,unit,rationale=x
            ass.append([identifier,value,f"=B{ass.max_row+1}*(1-$B$9)",f"=B{ass.max_row+1}*(1+$B$9)",unit,rationale,"judgement"])
        else:
            ass.append(x)
        arow[x[0]]=ass.max_row
    # Live forecast rates flow from Sources through these visible Assumptions cells.
    rate_rows={}
    for country, volume_id, cpi_id, low_year, base_year, high_year in (
        ("MY","my_households_midyear_2024","my_cpi_food_beverages",2021,2023,2025),
        ("SG","sg_resident_households_2025","sg_cpi_food_excl_services",2021,2023,2025),
    ):
        if country=="MY":
            volume_formula=f"=Sources!E{source_row['my_households_midyear_2024']}/Sources!E{source_row['my_households_midyear_2023']}-1"
        else:
            volume_formula=f"=Sources!E{source_row['sg_resident_households_2025']}/Sources!E{source_row['sg_resident_households_2024']}-1"
        base_volume_row=ass.max_row+1
        for suffix, formula, rationale in (
            ("volume base",volume_formula,"Latest household growth from Sources"),
            ("volume low",f"=B{base_volume_row}/B{arow['Volume low divisor']}","Half of base volume growth using Assumptions"),
            ("volume high",f"=B{base_volume_row}+B{arow['Volume high increment']}","Base plus 0.5 percentage points using Assumptions"),
            ("price low",None,"Judgement assumption of 1.0%"),
            ("price base",f"=(Sources!E{source_row[f'{cpi_id}_2025']}/Sources!E{source_row[f'{cpi_id}_2023']})^(1/2)-1","Food CPI growth a year, 2023–25"),
            ("price high",f"=(Sources!E{source_row[f'{cpi_id}_2025']}/Sources!E{source_row[f'{cpi_id}_2021']})^(1/4)-1","Food CPI growth a year, 2021–25"),
        ):
            r=ass.max_row+1
            value=0.01 if formula is None else formula
            ass.append([f"{country} {suffix}",value,None,None,"share",rationale,"judgement" if formula is None else "derived from source"])
            rate_rows[country,suffix]=r
    arow.update({f"{country} {suffix}":r for (country,suffix),r in rate_rows.items()})
    # Explicit source-linked inputs, including each macro observation.
    sizing.append(["Country","Year","Category","Monthly spend per household (LCU)","Households","Market (LCU m)","FX (LCU/USD)","Market (USD m)","Spend source IDs","Household source ID"])
    def ref(i, col="E"):
        return f"='Sources'!{col}{source_row[i]}"
    def spend_formula(country, year, category):
        if country == "SG":
            items={"dairy":[("sg_hes_d_milk_other_dairy_products_and_eggs_2023",1),("sg_hes_d_eggs_2023",-1)],
                "snacks_confectionery":[("sg_hes_d_biscuits_and_cookies_2023",1),("sg_hes_d_chocolate_cocoa_and_cocoa_based_food_products_2023",1),("sg_hes_d_ice_ice_cream_and_sorbet_2023",1),("sg_hes_d_sugar_confectionery_and_desserts_n_e_c_2023",1)],
                "noodles_convenience":[("sg_hes_d_macaroni_noodles_and_similar_pasta_products_2023",1),("sg_hes_d_ready_made_food_2023",1)],
                "sauces_condiments":[("sg_hes_d_salt_condiments_and_sauces_2023",1)],
                "bakery_breakfast":[("sg_hes_d_bread_2023",1),("sg_hes_d_cakes_and_pastries_2023",1),("sg_hes_d_breakfast_cereals_2023",1)]}[category]
            anchor="+".join(("" if sign==1 else "-")+f"Sources!E{source_row[i]}" for i,sign in items)
            cpi=lambda y: f"Sources!E{source_row[f'sg_cpi_food_excl_services_{y}']}"
            return f"=({anchor})*{cpi(year)}/{cpi(2023)}"
        # MY proxy mapping uses the live SG item mix assumptions.
        base_year=2022 if year in (2021,2022) else 2024
        base_terms={
            "dairy":[(f"my_hes_milk_cheese_and_eggs_{base_year}",f"Assumptions!B{arow['MY dairy share']}")],
            "snacks_confectionery":[(f"my_hes_sugar_jam_honey_chocolate_confectionery_{base_year}",f"Assumptions!B{arow['MY snacks share in sugar group']}"),(f"my_hes_bread_and_other_cereals_{base_year}",f"Assumptions!B{arow['MY snacks share in bread & cereals']}")],
            "noodles_convenience":[(f"my_hes_food_products_nec_{base_year}",f"Assumptions!B{arow['MY noodles share in food products n.e.c.']}"),(f"my_hes_bread_and_other_cereals_{base_year}",f"Assumptions!B{arow['MY noodles share in bread & cereals']}")],
            "sauces_condiments":[(f"my_hes_food_products_nec_{base_year}",f"Assumptions!B{arow['MY sauces share in food products n.e.c.']}")],
            "bakery_breakfast":[(f"my_hes_bread_and_other_cereals_{base_year}",f"Assumptions!B{arow['MY bakery share']}")]}
        def my_category_terms(target_year):
            out=[]
            for source_id, share in base_terms[category]:
                prefix=source_id.rsplit("_",1)[0]
                actual_id=f"{prefix}_{target_year}"
                out.append(f"Sources!E{source_row[actual_id]}*{share}")
            return "+".join(out)
        cpi=lambda y:f"Sources!E{source_row[f'my_cpi_food_beverages_{y}']}"
        if year==2023:
            # Build both terms from source ids before converting them into cell references.
            p22=my_category_terms(2022)
            p24=my_category_terms(2024)
            return f"=SQRT(({p22})*({p24}))"
        # 2021 CPI-backcast from 2022. 2025 CPI-forward from 2024.
        calc=my_category_terms(base_year)
        if year==2021: return f"=({calc})*{cpi(2021)}/{cpi(2022)}"
        if year==2025:
            p24=my_category_terms(2024)
            return f"=({p24})*{cpi(2025)}/{cpi(2024)}"
        return f"={calc}"
    def household_formula(country, year):
        if country=="SG": return ref(f"sg_resident_households_{year}")
        if year==2021: return f"=Sources!E{source_row['my_hes_households_2022']}*Sources!E{source_row['my_households_midyear_2021']}/Sources!E{source_row['my_households_midyear_2022']}"
        if year==2022: return ref("my_hes_households_2022")
        if year==2023: return f"=SQRT(Sources!E{source_row['my_hes_households_2022']}*Sources!E{source_row['my_hes_households_2024']})"
        if year==2024: return ref("my_hes_households_2024")
        return f"=Sources!E{source_row['my_hes_households_2024']}*Sources!E{source_row['my_households_midyear_2024']}/Sources!E{source_row['my_households_midyear_2023']}"
    for country in ("MY","SG"):
        for year in YEARS:
            for category in CATEGORIES:
                sizing.append([country,year,category,spend_formula(country,year,category),household_formula(country,year),f"=D{sizing.max_row+1}*E{sizing.max_row+1}*Assumptions!B{arow['Months per year']}/Assumptions!B{arow['Local currency per million']}",ref(f"wb_{'MY' if country=='MY' else 'SG'}_pa.nus.fcrf_{year}"),f"=F{sizing.max_row+1}/G{sizing.max_row+1}","linked; see category formula","linked; see formula"])
    
    # Peer reconciliation. Peer numbers are linked to a full source tab and each selected peer appears once.
    rec.append(["A ±15% top-down/bottom-up gate cannot be tested honestly because independent peer market shares are not public. This tab is a public-data plausibility test, not a second market size."])
    rec.append(["Peer","Fiscal period / basis","Category","MYR m basis","Domestic revenue","In-scope share","In-scope peer revenue","Shelf-price implied MYR m","Source row"])
    peer_records = [
        ("Dutch Lady", "PEER-002", "revenue", 2024, "", "dairy", 1.0, "FY2024 total; domestic share not disclosed"),
        ("Farm Fresh", "PEER-008", "revenue", 2025, "", "dairy", 1.0, "FY to Mar 2025 total; includes Australia and other markets"),
        ("Hup Seng", "PEER-003", "revenue", 2024, "", "snacks_confectionery", 1.0, "FY2024 total; domestic share not disclosed"),
        ("Oriental Food", "PEER-006", "geographic_revenue", 2025, "MY", "snacks_confectionery", 1.0, "FY to Mar 2025 Malaysia sales"),
        ("Apollo", "PEER-007", "revenue", 2024, "", "snacks_confectionery", .7416, "FY to Apr 2024; local market portion"),
        ("Kawan", "PEER-004", "geographic_revenue", 2025, "MY", "noodles_convenience", 1.0, "FY2025 domestic; no 2024 domestic figure on file"),
        ("Nestlé", "PEER-001", "geographic_revenue", 2024, "MY", "total", .40, "FY2024 domestic; 40% in-scope share"),
    ]
    for name, pid, metric, fy, geography, category, share, note in peer_records:
        source_key=(pid,metric,fy,geography)
        sr=peer_source_row[source_key]
        unit_col=peer_columns.index("unit")+1
        value_col=peer_columns.index("value")+1
        unit_ref=f"'Sources_Peers'!{get_column_letter(unit_col)}{sr}"
        value_ref=f"'Sources_Peers'!{get_column_letter(value_col)}{sr}"
        r=rec.max_row+1
        share_ref=(f"Assumptions!B{arow['Apollo local market share']}" if name=="Apollo" else f"Assumptions!B{arow['Nestle in-scope share']}" if name=="Nestlé" else "1")
        domestic_label="not disclosed; total used" if name=="Farm Fresh" else "not disclosed" if name in {"Dutch Lady","Hup Seng"} else geography or "MY"
        rec.append([name,note,category,f"=IF(ISNUMBER(SEARCH(\"'000\",{unit_ref})),{value_ref}/1000,{value_ref})",domestic_label,f"={share_ref}",f"=D{r}*F{r}",f"=G{r}/(1-Assumptions!B{arow['Trade margin']})",f"Sources_Peers row {sr}"])
    rec.append(["Delfi","Excluded","—",None,None,None,None,None,"Regional Markets include the Philippines"])
    rec.append(["Coverage by category","Top-down MYR m","Shelf-price implied peer MYR m","Coverage","Status"])
    for category in ("dairy","snacks_confectionery","noodles_convenience","total"):
        r=rec.max_row+1
        if category=="total":
            top="=SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"MY\",'Sizing_TopDown'!B:B,2024)"
            peer="=SUM(H3:H9)"
        else:
            top=f'=SUMIFS(\'Sizing_TopDown\'!F:F,\'Sizing_TopDown\'!A:A,"MY",\'Sizing_TopDown\'!B:B,2024,\'Sizing_TopDown\'!C:C,A{r})'
            peer=f'=SUMIFS($H$3:$H$9,$C$3:$C$9,A{r})'
        rec.append([category,top,peer,f"=C{r}/B{r}",f'=IF(D{r}>Assumptions!D{arow["Peer coverage boundary"]},"FAIL >100%",IF(D{r}>Assumptions!B{arow["Peer coverage boundary"]},"FLAG >50%","PASS"))'])
    rec.append(["sauces_condiments", "no peer with a disclosed figure"])
    rec.append(["bakery_breakfast", "no peer with a disclosed figure"])
    rec.append(["Dairy interpretation", "Two companies already imply about two-thirds of the estimate, before any other brand. Farm Fresh's figure includes exports, schools and restaurants. Read the dairy market size as possibly understated."])
    # Forecast assumptions and base/low/high formulas.
    forecast.append(["Country","Scenario","Volume growth","Price growth","Annual market growth","Year","Market (LCU m)"])
    forecast_rows={}
    for country in ("MY","SG"):
        for scenario, vkey, pkey in (("Low","volume low","price low"),("Base","volume base","price base"),("High","volume high","price high")):
            v=f"=Assumptions!B{rate_rows[country,vkey]}"
            p=f"=Assumptions!B{rate_rows[country,pkey]}"
            r=forecast.max_row+1
            forecast.append([country,scenario,v,p,f"=(1+C{r})*(1+D{r})-1",2025,f"=SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,A{r},'Sizing_TopDown'!B:B,F{r})"])
            forecast_rows[country,scenario]=r
            for yr in range(2026,2031):
                pr=forecast.max_row+1
                forecast.append([country,scenario,v,p,f"=E{r}",yr,f"=G{pr-1}*(1+E{pr})"])
    # P3 source tabs retain the complete source rows used by the added analyses.
    def add_csv_source(sheet_name, relative_path, first_line=None):
        ws = wb.create_sheet(sheet_name)
        if first_line:
            ws.append([first_line])
        df = pd.read_csv(ROOT / relative_path, keep_default_na=False)
        ws.append(list(df.columns))
        for values in df.itertuples(index=False, name=None):
            ws.append(list(values))
        return ws
    src_target = add_csv_source("Sources_Target", "data/synthetic/target_financials.csv", "SYNTHETIC – simulated target")
    src_pnl = add_csv_source("Sources_Target_PnL", "data/synthetic/target_pnl.csv", "SYNTHETIC – simulated target")
    target_fin_max = src_target.max_row
    src_target.append(["target_pnl.csv rows below"])
    pnl_df = pd.read_csv(ROOT / "data/synthetic/target_pnl.csv", keep_default_na=False)
    src_target.append(list(pnl_df.columns))
    for values in pnl_df.itertuples(index=False, name=None): src_target.append(list(values))
    src_sku = add_csv_source("Sources_SKU", "data/synthetic/sku_master.csv", "SYNTHETIC – simulated target")
    src_other = wb.create_sheet("Sources_Other")
    src_other.append(["Source rows below include public retail and regulation inputs"])
    retail_df = pd.read_csv(ROOT / "data/public/retail_ecommerce.csv", keep_default_na=False)
    regulation_df = pd.read_csv(ROOT / "data/public/regulation.csv", keep_default_na=False)
    src_other.append(["retail_ecommerce.csv"]); src_other.append(list(retail_df.columns))
    for values in retail_df.itertuples(index=False, name=None): src_other.append(list(values))
    src_other.append(["regulation.csv"]); src_other.append(list(regulation_df.columns))
    for values in regulation_df.itertuples(index=False, name=None): src_other.append(list(values))

    # P3 peer summary. SECONDARY observations are excluded at source selection.
    peer_tab = wb.create_sheet("Peers")
    peer_tab.append(["Company", "Year-end", "First FY", "Last FY", "Currency", "Latest revenue", "Revenue growth a year", "Gross margin", "Gross margin year", "Operating margin", "Operating margin year", "Reported EBITDA margin", "EBITDA margin year", "Domestic share", "Domestic share year", "Notes"])
    pidx = {c:i+1 for i,c in enumerate(peer_columns)}
    peer_company_specs = [
        ("Nestlé Malaysia", "PEER-001", 2021, 2025), ("Dutch Lady", "PEER-002", 2022, 2025),
        ("Hup Seng", "PEER-003", 2024, 2025), ("Kawan", "PEER-004", 2021, 2025),
        ("Delfi", "PEER-005", 2021, 2025), ("Oriental Food", "PEER-006", 2022, 2026),
        ("Apollo", "PEER-007", 2021, 2024), ("Farm Fresh", "PEER-008", 2021, 2025)]
    peer_data = peers.copy()
    peer_data = peer_data[~peer_data["notes"].astype(str).str.startswith("SECONDARY")]
    def peer_measure(pid, metric, year):
        q=peer_data[(peer_data.id==pid)&(peer_data.metric==metric)&(peer_data.fiscal_year==year)]
        if q.empty: return None
        return int(q.index[0])+2
    for name,pid,first,last in peer_company_specs:
        r=peer_tab.max_row+1
        rev_first=peer_measure(pid,"revenue",first); rev_last=peer_measure(pid,"revenue",last)
        revenue_formula=f"=IF(ISNUMBER(SEARCH(\"'000\",'Sources_Peers'!{get_column_letter(pidx['unit'])}{rev_last})),'Sources_Peers'!{get_column_letter(pidx['value'])}{rev_last}/1000,'Sources_Peers'!{get_column_letter(pidx['value'])}{rev_last})" if rev_last else None
        growth_formula=f"=(IF(ISNUMBER(SEARCH(\"'000\",'Sources_Peers'!{get_column_letter(pidx['unit'])}{rev_last})),'Sources_Peers'!{get_column_letter(pidx['value'])}{rev_last}/1000,'Sources_Peers'!{get_column_letter(pidx['value'])}{rev_last})/IF(ISNUMBER(SEARCH(\"'000\",'Sources_Peers'!{get_column_letter(pidx['unit'])}{rev_first})),'Sources_Peers'!{get_column_letter(pidx['value'])}{rev_first}/1000,'Sources_Peers'!{get_column_letter(pidx['value'])}{rev_first}))^(1/{last-first})-1" if rev_first and last>first else None
        gm_year={"Dutch Lady":2023,"Delfi":2025,"Oriental Food":2026,"Farm Fresh":2025}.get(name)
        gm=peer_measure(pid,"gross_profit",gm_year) if gm_year else None
        gm_rev=peer_measure(pid,"revenue",gm_year) if gm_year else None
        gm_formula=f"='Sources_Peers'!{get_column_letter(pidx['value'])}{gm}/'Sources_Peers'!{get_column_letter(pidx['value'])}{gm_rev}" if gm and gm_rev else None
        op_year=2025 if name=="Dutch Lady" else None
        op=peer_measure(pid,"operating_profit",op_year) if op_year else None
        oprev=peer_measure(pid,"revenue",op_year) if op_year else None
        op_formula=f"='Sources_Peers'!{get_column_letter(pidx['value'])}{op}/'Sources_Peers'!{get_column_letter(pidx['value'])}{oprev}" if op and oprev else None
        ebitda_year={"Delfi":2025,"Oriental Food":2026,"Farm Fresh":2025}.get(name)
        eb=peer_measure(pid,"ebitda_reported",ebitda_year) if ebitda_year else None
        ebrev=peer_measure(pid,"revenue",ebitda_year) if ebitda_year else None
        eb_formula=f"='Sources_Peers'!{get_column_letter(pidx['value'])}{eb}/'Sources_Peers'!{get_column_letter(pidx['value'])}{ebrev}" if eb and ebrev else None
        yearend={"PEER-006":"31-Mar","PEER-007":"30-Apr","PEER-008":"31-Mar"}.get(pid,"31-Dec")
        currency=str(peer_data.loc[peer_data.id==pid,"currency"].iloc[0])
        domestic="not disclosed"; domestic_year="not disclosed"
        dom_year={"Nestlé Malaysia":2024,"Kawan":2025,"Oriental Food":2026}.get(name)
        if dom_year:
            dom=peer_measure(pid,"geographic_revenue",dom_year)
            dom_total=peer_measure(pid,"revenue",dom_year)
            domunit=f"'Sources_Peers'!{get_column_letter(pidx['unit'])}{dom}"
            domvalue=f"'Sources_Peers'!{get_column_letter(pidx['value'])}{dom}"
            totalunit=f"'Sources_Peers'!{get_column_letter(pidx['unit'])}{dom_total}"
            totalvalue=f"'Sources_Peers'!{get_column_letter(pidx['value'])}{dom_total}"
            domestic=f"=IF(ISNUMBER(SEARCH(\"'000\",{domunit})),{domvalue}/1000,{domvalue})/IF(ISNUMBER(SEARCH(\"'000\",{totalunit})),{totalvalue}/1000,{totalvalue})"
            domestic_year=dom_year
        elif name=="Apollo":
            domestic=f"=Assumptions!B{arow['Apollo local market share']}"; domestic_year=2024
        elif name=="Delfi":
            domestic="Malaysia, Singapore and Philippines reported together"
        gm_year_label=gm_year if gm_formula else "not disclosed"
        op_year_label=op_year if op_formula else "not disclosed"
        eb_year_label={"Delfi":2025,"Oriental Food":2026,"Farm Fresh":2025}.get(name,"not disclosed") if eb_formula else "not disclosed"
        note="Hup Seng has one year of growth only" if name=="Hup Seng" else ""
        peer_tab.append([name,yearend,first,last,currency,revenue_formula or "not disclosed",growth_formula or "not disclosed",gm_formula or "not disclosed",gm_year_label,op_formula or "not disclosed",op_year_label,eb_formula or "not disclosed",eb_year_label,domestic,{"Nestlé Malaysia":"2024","Kawan":"2025","Oriental Food":"year to Mar 2026","Apollo":"year to Apr 2024"}.get(name,domestic_year),note])

    # Segment gross-profit pools, manufacturer-level using market × (1-trade) × peer margin.
    segments=wb.create_sheet("Segments")
    segments.append(["Country", "Category", "Low USD m", "Mid USD m", "High USD m", "Low gross margin", "Mid gross margin", "High gross margin", "Margin basis"])
    cat_margins={"dairy":["MIN(Peers!H3,Peers!H9)","AVERAGE(Peers!H3,Peers!H9)","MAX(Peers!H3,Peers!H9)"],"snacks_confectionery":["MIN(Peers!H6,Peers!H7)","AVERAGE(Peers!H6,Peers!H7)","MAX(Peers!H6,Peers!H7)"]}
    for cat in CATEGORIES:
        margins=cat_margins.get(cat,["MIN(Peers!H3,Peers!H6,Peers!H7,Peers!H9)","AVERAGE(Peers!H3,Peers!H6,Peers!H7,Peers!H9)","MAX(Peers!H3,Peers!H6,Peers!H7,Peers!H9)"])
        for country in ("MY","SG"):
            for ix in range(3):
                pass
            r=segments.max_row+1
            size_rows=[]
            for year in [2025]:
                for rr in range(2,sizing.max_row+1):
                    if sizing.cell(rr,1).value==country and sizing.cell(rr,2).value==year and sizing.cell(rr,3).value==cat: size_rows.append(rr)
            market_row=size_rows[0]
            note="no category peer; range across all four" if cat not in cat_margins else "category peer gross margins"
            segments.append([country,cat,
                f"='Sizing_TopDown'!H{market_row}*(1-Assumptions!B{arow['Trade margin']})*{margins[0]}",
                f"='Sizing_TopDown'!H{market_row}*(1-Assumptions!B{arow['Trade margin']})*{margins[1]}",
                f"='Sizing_TopDown'!H{market_row}*(1-Assumptions!B{arow['Trade margin']})*{margins[2]}", *[f"={margins[i]}" for i in range(3)], note])
    segment_totals={}
    for country in ("MY","SG"):
        members=[r for r in range(2,segments.max_row+1) if segments.cell(r,1).value==country]
        total_row=segments.max_row+1; segment_totals[country]=total_row
        segments.append([country,"total",*["="+"+".join(f"{col}{r}" for r in members) for col in "CDE"],None,None,None,"sum of categories"])
    segments.append(["Both","total",*[f"=SUM({col}{segment_totals['MY']},{col}{segment_totals['SG']})" for col in "CDE"],None,None,None,"sum of countries"])
    segments.append(["All", "Channel split", "No public Malaysian market split by channel; using TargetCo mix would be circular."])
    segments.append(["TargetCo channel 2025", "synthetic", "Revenue and gross profit by channel are shown in Target tab"])

    # TargetCo P&L and share analysis.
    target=wb.create_sheet("Target")
    target.append(["Country", "Year", "Net revenue (local m)", "Gross margin", "Trade spend ÷ gross sales", "EBITDA margin", "Net revenue (USD m)", "EBITDA (USD m)", "Trade spend (USD m)"])
    pnl_cols={c:i+1 for i,c in enumerate(pd.read_csv(ROOT/"data/synthetic/target_pnl.csv").columns)}
    pnl_start=3
    def pnl_row(country,year): return next(r for r in range(pnl_start,src_pnl.max_row+1) if src_pnl.cell(r,pnl_cols["country"]).value==country and src_pnl.cell(r,pnl_cols["year"]).value==year)
    fx_col=source_columns.index("value")+1
    fxrow={str(row["id"]):source_row[str(row["id"])] for _,row in load_macro_food_fx().iterrows()}
    for year in YEARS:
        for country in ("MY","SG"):
            pr=pnl_row(country,year); r=target.max_row+1
            curr="MYR" if country=="MY" else "SGD"
            fxid=f"wb_{country}_pa.nus.fcrf_{year}"
            target.append([country,year,f"='Sources_Target_PnL'!F{pr}",f"='Sources_Target_PnL'!H{pr}/'Sources_Target_PnL'!F{pr}",f"='Sources_Target_PnL'!E{pr}/('Sources_Target_PnL'!F{pr}+'Sources_Target_PnL'!E{pr})",f"='Sources_Target_PnL'!K{pr}/'Sources_Target_PnL'!F{pr}",f"=C{r}/Sources!E{fxrow[fxid]}",f"='Sources_Target_PnL'!K{pr}/Sources!E{fxrow[fxid]}",f"='Sources_Target_PnL'!E{pr}/Sources!E{fxrow[fxid]}"])
    target.append(["Channel", "Country", "Revenue 2025 (local m)", "Gross profit 2025 (local m)", "Label", "Share of country revenue"])
    fin_cols={c:i+1 for i,c in enumerate(pd.read_csv(ROOT/"data/synthetic/target_financials.csv").columns)}
    fin_start=3
    def fin_rows(country,year,channel=None):
        rows=[]
        for rr in range(fin_start,target_fin_max+1):
            if src_target.cell(rr,fin_cols["country"]).value==country and src_target.cell(rr,fin_cols["year"]).value==year and (channel is None or src_target.cell(rr,fin_cols["channel"]).value==channel): rows.append(rr)
        return rows
    for country in ("MY","SG"):
        for channel in sorted(set(pd.read_csv(ROOT/"data/synthetic/target_financials.csv").query("country==@country and year==2025").channel)):
            rows=fin_rows(country,2025,channel); r=target.max_row+1
            target.append([channel,country,"="+"+".join(f"'Sources_Target'!E{x}" for x in rows),"="+"+".join(f"'Sources_Target'!E{x}*'Sources_Target'!G{x}/100" for x in rows),"synthetic",f"=C{target.max_row+1}/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"{country}\",'Sources_Target_PnL'!A:A,2025)"])
    target.append(["Category share", "Country", "Year", "Implied share", "TargetCo annual growth", "Market annual growth"])
    for country in ("MY","SG"):
        for cat in CATEGORIES:
            for year in (2021,2025):
                frows=fin_rows(country,year)
                category_rows=[rr for rr in frows if src_target.cell(rr,fin_cols["category"]).value==cat]
                pyear=pnl_row(country,year)
                size_row=next(rr for rr in range(2,sizing.max_row+1) if sizing.cell(rr,1).value==country and sizing.cell(rr,2).value==year and sizing.cell(rr,3).value==cat)
                fxid=f"wb_{country}_pa.nus.fcrf_{year}"
                r=target.max_row+1
                revenue_local="+".join(f"'Sources_Target'!E{x}" for x in category_rows)
                growth_2021=next(rr for rr in range(2,sizing.max_row+1) if sizing.cell(rr,1).value==country and sizing.cell(rr,2).value==2021 and sizing.cell(rr,3).value==cat)
                finance_2021=fin_rows(country,2021)
                category_2021=[rr for rr in finance_2021 if src_target.cell(rr,fin_cols["category"]).value==cat]
                rev_21="+".join(f"'Sources_Target'!E{x}" for x in category_2021)
                fx_21=f"Sources!E{fxrow[f'wb_{country}_pa.nus.fcrf_2021']}"
                size_21=next(rr for rr in range(2,sizing.max_row+1) if sizing.cell(rr,1).value==country and sizing.cell(rr,2).value==2021 and sizing.cell(rr,3).value==cat)
                target_growth=f"=(({revenue_local})/({rev_21}))^(1/4)-1"
                market_growth=f"=('Sizing_TopDown'!F{size_row}/'Sizing_TopDown'!F{size_21})^(1/4)-1"
                target.append([cat,country,year,f"=({revenue_local})/(1-Assumptions!B{arow['Trade margin']})/'Sizing_TopDown'!F{size_row}",None if year==2021 else target_growth,None if year==2021 else market_growth])
    target.append(["Total implied share", "Country", "Year", "Implied share", "TargetCo annual growth", "Market annual growth"])
    for country in ("MY","SG"):
        for year in (2021,2025):
            pr=pnl_row(country,year)
            market_rows=[rr for rr in range(2,sizing.max_row+1) if sizing.cell(rr,1).value==country and sizing.cell(rr,2).value==year]
            market_sum="+".join(f"'Sizing_TopDown'!F{rr}" for rr in market_rows)
            tg="(SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"%s\",'Sources_Target_PnL'!A:A,2025)/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"%s\",'Sources_Target_PnL'!A:A,2021))^(1/4)-1"%(country,country)
            mg="(SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"%s\",'Sizing_TopDown'!B:B,2025)/SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"%s\",'Sizing_TopDown'!B:B,2021))^(1/4)-1"%(country,country)
            target.append(["total",country,year,f"='Sources_Target_PnL'!F{pr}/(1-Assumptions!B{arow['Trade margin']})/({market_sum})",None if year==2021 else f"={tg}",None if year==2021 else f"={mg}"])
    for year in YEARS:
        target.append(["USD total","Both",year,None,None,None,f"=SUMIFS(G2:G11,A2:A11,\"MY\",B2:B11,{year})+SUMIFS(G2:G11,A2:A11,\"SG\",B2:B11,{year})",f"=SUMIFS(H2:H11,A2:A11,\"MY\",B2:B11,{year})+SUMIFS(H2:H11,A2:A11,\"SG\",B2:B11,{year})",f"=SUMIFS(I2:I11,A2:A11,\"MY\",B2:B11,{year})+SUMIFS(I2:I11,A2:A11,\"SG\",B2:B11,{year})"])
    target.append(["Notes", "SG category growth is identical across categories because a single survey is scaled by households and food prices. Do not compare SG categories on growth."])
    target.append(["Notes", "SG sauces at about 25% is not believable as a real share. Resident-household survey coverage and low recorded sauce spend likely understate the market. Do not present TargetCo as a sauce leader."])
    target.append(["REG-008 exposure", "SG", 2025, "=(SUM(SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"SG\",'Sources_Target'!C:C,\"noodles_convenience\"),SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"SG\",'Sources_Target'!C:C,\"sauces_condiments\")))/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!A:A,2025,'Sources_Target_PnL'!B:B,\"SG\")", "synthetic"])

    right=wb.create_sheet("RightToWin")
    right.append(["Criterion", "Score", "Rule", "Evidence MY (value)", "Evidence SG (value)", "Source type", "Evidence details and peer ranges"])
    my_growth="(SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"MY\",'Sources_Target_PnL'!A:A,2025)/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"MY\",'Sources_Target_PnL'!A:A,2021))^(1/4)-1"
    sg_growth="(SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"SG\",'Sources_Target_PnL'!A:A,2025)/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!B:B,\"SG\",'Sources_Target_PnL'!A:A,2021))^(1/4)-1"
    my_mkt="(SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"MY\",'Sizing_TopDown'!B:B,2025)/SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"MY\",'Sizing_TopDown'!B:B,2021))^(1/4)-1"
    sg_mkt="(SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"SG\",'Sizing_TopDown'!B:B,2025)/SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"SG\",'Sizing_TopDown'!B:B,2021))^(1/4)-1"
    # Find source-linked channel revenue rows for max channel share.
    channel_end=next(rr for rr in range(13,target.max_row+1) if target.cell(rr,1).value=="Category share")-1
    chmy=[rr for rr in range(13,channel_end+1) if target.cell(rr,2).value=="MY" and target.cell(rr,5).value=="synthetic"]
    chsg=[rr for rr in range(13,channel_end+1) if target.cell(rr,2).value=="SG" and target.cell(rr,5).value=="synthetic"]
    my_sku_rows=[rr for rr in range(3,src_sku.max_row+1) if src_sku.cell(rr,4).value=="MY"]
    sg_sku_rows=[rr for rr in range(3,src_sku.max_row+1) if src_sku.cell(rr,4).value=="SG"]
    my_cert=sum(str(src_sku.cell(rr,11).value).upper()=="TRUE" for rr in my_sku_rows)/len(my_sku_rows)
    sg_cert=sum(str(src_sku.cell(rr,11).value).upper()=="TRUE" for rr in sg_sku_rows)/len(sg_sku_rows)
    retail_rows=[rr for rr in range(4,src_other.max_row+1) if "online" in str(src_other.cell(rr,3).value).lower() and src_other.cell(rr,4).value=="SG" and src_other.cell(rr,5).value==2025]
    public_online=next((rr for rr in retail_rows if str(src_other.cell(rr,6).value).strip() not in {"", "nan"} and abs(float(src_other.cell(rr,6).value)-11.8)<.01),None)
    right.append(["Brand strength","Not scored","No consumer data","No consumer data",None,"public"])
    right.append(["Share momentum",f'=IF(AND(D3>=Assumptions!B{arow["Share momentum strong threshold"]}*100,E3>=Assumptions!B{arow["Share momentum strong threshold"]}*100),"Strong",IF(AND(D3<=Assumptions!B{arow["Share momentum weak threshold"]}*100,E3<=Assumptions!B{arow["Share momentum weak threshold"]}*100),"Weak","Neutral"))',"TargetCo growth minus market growth; Strong ≥ +1 pp both; Weak ≤ −1 pp both",f"=(({my_growth})-({my_mkt}))*100",f"=(({sg_growth})-({sg_mkt}))*100","synthetic + public"])
    right.append(["Channel spread",'=IF(AND(D4<0.5,E4<0.5),"Strong",IF(AND(D4>=0.5,E4>=0.5),"Weak","Neutral"))',"Largest channel under 50% of revenue. Both Strong; one Neutral; none Weak",f"=MAX('Target'!C{chmy[0]}:'Target'!C{chmy[-1]})/SUM('Target'!C{chmy[0]}:'Target'!C{chmy[-1]})",f"=MAX('Target'!C{chsg[0]}:'Target'!C{chsg[-1]})/SUM('Target'!C{chsg[0]}:'Target'!C{chsg[-1]})","synthetic"])
    gm_dairy="=SUMPRODUCT(('Sources_Target'!A3:A177=2025)*('Sources_Target'!B3:B177=\"MY\")*('Sources_Target'!C3:C177=\"dairy\")*'Sources_Target'!E3:E177*'Sources_Target'!G3:G177)/SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"MY\",'Sources_Target'!C:C,\"dairy\")/100"
    gm_snacks="=SUMPRODUCT(('Sources_Target'!A3:A177=2025)*('Sources_Target'!B3:B177=\"MY\")*('Sources_Target'!C3:C177=\"snacks_confectionery\")*'Sources_Target'!E3:E177*'Sources_Target'!G3:G177)/SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"MY\",'Sources_Target'!C:C,\"snacks_confectionery\")/100"
    right.append(["Cost position",'=IF(AND(D5>MAX(Peers!H3,Peers!H9),E5>MAX(Peers!H6,Peers!H7)),"Strong",IF(AND(D5<MIN(Peers!H3,Peers!H9),E5<MIN(Peers!H6,Peers!H7)),"Weak","Neutral"))',"MY category gross margins, each compared with its peer range", gm_dairy, gm_snacks, "synthetic + public",'=\"Dairy target \"&TEXT(D5,"0.0%")&"; peers "&TEXT(MIN(Peers!H3,Peers!H9),"0.0%")&" to "&TEXT(MAX(Peers!H3,Peers!H9),"0.0%")&"; snacks target "&TEXT(E5,"0.0%")&"; peers "&TEXT(MIN(Peers!H6,Peers!H7),"0.0%")&" to "&TEXT(MAX(Peers!H6,Peers!H7),"0.0%")'])
    right.append(["Halal cover",f'=IF(AND(D6=1,E6=1),"Strong",IF(AND(D6=1,E6<1),"Neutral","Weak"))',"All SKUs in both countries Strong; all MY only Neutral; else Weak",f'=COUNTIFS(\'Sources_SKU\'!D:D,"MY",\'Sources_SKU\'!K:K,"TRUE")/COUNTIF(\'Sources_SKU\'!D:D,"MY")',f'=COUNTIFS(\'Sources_SKU\'!D:D,"SG",\'Sources_SKU\'!K:K,"TRUE")/COUNTIF(\'Sources_SKU\'!D:D,"SG")',"synthetic",'=COUNTIFS(\'Sources_SKU\'!D:D,"MY",\'Sources_SKU\'!K:K,"TRUE")&" of "&COUNTIF(\'Sources_SKU\'!D:D,"MY")&" MY SKUs; "&COUNTIFS(\'Sources_SKU\'!D:D,"SG",\'Sources_SKU\'!K:K,"TRUE")&" of "&COUNTIF(\'Sources_SKU\'!D:D,"SG")&" SG SKUs"'])
    online_rows=fin_rows('SG',2025,'ecommerce')
    online_formula="=("+"+".join(f"'Sources_Target'!E{rr}" for rr in online_rows)+")/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!A:A,2025,'Sources_Target_PnL'!B:B,\"SG\")"
    right.append(["E-commerce",f'=IF(D7-E7>0.02,"Strong",IF(E7-D7>0.02,"Weak","Neutral"))',"SG online share vs public figure. Above by >2 pp Strong; below by >2 pp Weak; otherwise Neutral",online_formula,f"='Sources_Other'!F{public_online}/100" if public_online else 0,"synthetic + public"])
    right.append(["Portfolio fit",f'=IF(D8>=Assumptions!B{arow["Portfolio fit strong threshold"]},"Strong",IF(D8>=Assumptions!B{arow["Portfolio fit neutral threshold"]},"Neutral","Weak"))',"MY revenue share in faster-growing categories", "=(SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"MY\",'Sources_Target'!C:C,\"noodles_convenience\")+SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"MY\",'Sources_Target'!C:C,\"sauces_condiments\")+SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"MY\",'Sources_Target'!C:C,\"bakery_breakfast\"))/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!A:A,2025,'Sources_Target_PnL'!B:B,\"MY\")", None, "synthetic + public"])
    right["G3"]='="MY "&TEXT(D3,"0.0")&" pp; SG "&TEXT(E3,"0.0")&" pp"'
    right["G4"]='="MY largest channel "&TEXT(D4,"0.0%")&"; SG largest channel "&TEXT(E4,"0.0%")'
    right["G7"]='="SG online share "&TEXT(D7,"0.0%")&"; public figure "&TEXT(E7,"0.0%")'
    right["G8"]='="MY revenue in faster-growing categories "&TEXT(D8,"0.0%")'
    right.append(["Score counts", "Strong", '=COUNTIF(B2:B8,"Strong")'])
    right.append(["Score counts", "Neutral", '=COUNTIF(B2:B8,"Neutral")'])
    right.append(["Score counts", "Weak", '=COUNTIF(B2:B8,"Weak")'])
    right.append(["Score counts", "Not scored", '=COUNTIF(B2:B8,"Not scored")'])
    right.append(["TargetCo is in the faster-growing Malaysian categories but is losing share in all three."])

    # P5 promotion reallocation and price-pack bridge.
    import csv
    promo_summary = pd.read_csv(ROOT / "outputs" / "promo_summary.csv")
    promo_source = add_csv_source("Sources_Promo", "outputs/promo_events.csv", "SYNTHETIC – simulated target")
    promo_source.cell(2, 20, "year")
    promo_source.cell(2, 21, "USD trade spend")
    promo_source.cell(2, 22, "USD net gain")
    promo_event_rows = {}
    for rr in range(3, promo_source.max_row + 1):
        year_formula = f"=VALUE(LEFT(G{rr},4))"
        promo_source.cell(rr, 20, year_formula)
        country_ref = f"B{rr}"
        promo_source.cell(rr, 21, f"=P{rr}/INDEX(Sources!$E:$E,MATCH(\"wb_\"&{country_ref}&\"_pa.nus.fcrf_\"&T{rr},Sources!$A:$A,0))")
        promo_source.cell(rr, 22, f"=(M{rr}-N{rr}-O{rr})/INDEX(Sources!$E:$E,MATCH(\"wb_\"&{country_ref}&\"_pa.nus.fcrf_\"&T{rr},Sources!$A:$A,0))")
        promo_event_rows[str(promo_source.cell(rr, 1).value)] = rr
    promo_summary_tab = wb.create_sheet("Promo_Summary")
    promo_summary_tab.append(["Depth band", "Events", "Loss-making share", "Median ROI", "Incremental GP USD m", "Dip GP USD m", "Cannibalised GP USD m", "Trade spend USD m", "Keep", "Fix", "Stop"])
    for _, item in promo_summary[promo_summary.dimension.eq("depth")].iterrows():
        promo_summary_tab.append([item["value"], int(item["events"]), float(item["loss_making_share"]), float(item["median_roi"]), float(item["incremental_gp_usd"])/1e6, float(item["dip_gp_usd"])/1e6, float(item["cannibalised_gp_usd"])/1e6, float(item["trade_spend_local_usd"])/1e6, int(item["keep"]), int(item["fix"]), int(item["stop"])])
    promo_summary_tab.append(["Category", "Depth", "2024 spend USD m", "2024 net gain USD m", "2024 spend-weighted ROI", "2025 spend USD m", "2025 net gain USD m", "2025 spend-weighted ROI", "2024 ascending rank", "Donor", "2024 descending rank", "Receiver"])
    cell_start = promo_summary_tab.max_row + 1
    categories = ["dairy", "bakery_breakfast", "noodles_convenience", "sauces_condiments", "snacks_confectionery"]
    depths = [10, 15, 20, 25, 30, 33]
    for category in categories:
        for depth in depths:
            r = promo_summary_tab.max_row + 1
            promo_summary_tab.append([category, depth, None, None, None, None, None, None, None, None, None, None])
            for col, year, metric in ((3,2024,"spend"),(4,2024,"gain"),(6,2025,"spend"),(7,2025,"gain")):
                src_col = "U" if metric == "spend" else "V"
                promo_summary_tab.cell(r,col, f'=SUMIFS(Sources_Promo!${src_col}:${src_col},Sources_Promo!$C:$C,$A{r},Sources_Promo!$I:$I,$B{r},Sources_Promo!$T:$T,{year})/1000000')
            promo_summary_tab.cell(r,5,f"=D{r}/C{r}-1")
            promo_summary_tab.cell(r,8,f"=G{r}/F{r}-1")
            promo_summary_tab.cell(r,9,f"=RANK(E{r},$E${cell_start}:$E${cell_start+29},1)+COUNTIF($E${cell_start}:E{r},E{r})-1")
            promo_summary_tab.cell(r,10,f'=IF(SUMIFS($C${cell_start}:$C${cell_start+29},$I${cell_start}:$I${cell_start+29},"<"&I{r})<25%*SUM($C${cell_start}:$C${cell_start+29}),"Donor","No")')
            promo_summary_tab.cell(r,11,f"=RANK(E{r},$E${cell_start}:$E${cell_start+29},0)+COUNTIF($E${cell_start}:E{r},E{r})-1")
            promo_summary_tab.cell(r,12,f'=IF(SUMIFS($C${cell_start}:$C${cell_start+29},$K${cell_start}:$K${cell_start+29},"<"&K{r})<25%*SUM($C${cell_start}:$C${cell_start+29}),"Receiver","No")')
    # Panel totals retain the observed 2025 source rows by country, category, SKU and promotion flag.
    weekly = pd.read_csv(ROOT / "data" / "synthetic" / "promo_weekly.csv")
    sku_master = pd.read_csv(ROOT / "data" / "synthetic" / "sku_master.csv")
    panel_2025 = weekly[weekly.week_start.str[:4].eq("2025")].copy()
    panel_2025["gross_sales_local"] = panel_2025.units * panel_2025.base_price
    panel_2025 = panel_2025.merge(sku_master[["sku_id", "category"]], on="sku_id", how="left")
    panel_groups = panel_2025.groupby(["country", "category", "sku_id", "promo_flag"], as_index=False).agg(
        units=("units", "sum"), gross_sales_local=("gross_sales_local", "sum"), trade_spend_local=("trade_spend_local", "sum"))
    panel = wb.create_sheet("Sources_Panel")
    panel.append(["SYNTHETIC – simulated target"])
    panel.append(["Country", "Category", "SKU", "Promotion flag", "2025 units", "2025 gross sales local", "2025 trade spend local"])
    for record in panel_groups.itertuples(index=False):
        panel.append([record.country, record.category, record.sku_id, int(record.promo_flag), int(record.units), float(record.gross_sales_local), float(record.trade_spend_local)])

    value = wb.create_sheet("Value_Bridge")
    value.append(["Panel inputs · USD m bridge"])
    value.append(["Panel input", "Value", "Source"])
    ass.append(["Share of donor spend moved",.40,.60,.80,"share","Some deep promotions are retailer commitments that cannot be dropped in a year","judgement"])
    ass.append(["Response kept on moved spend",.70,.80,.90,"share","Extra spend on the best promotions earns less than the first dollar","judgement"])
    ass.append(["Realisation, both levers",.50,.65,.80,"share","Execution losses: retailer pushback, timing, compliance","judgement"])
    ass.append(["Large-pack price rise",.03,.04,.05,"share","Closes part of the per-100 g gap; stays below the small pack","judgement"])
    ass.append(["Price elasticity",-2.0,-1.6,-1.2,"multiple","Assumed range for branded packaged food; not measured on this panel","judgement"])
    ass.append(["Yearly running cost, USD m",.4,.3,.3,"USD m","One analyst and a pricing tool, shared across two countries","judgement"])
    ass.append(["One-off cost, USD m",.8,.6,.6,"USD m","Set-up, data work and retailer renegotiation","judgement"])
    ass.append(["EBITDA multiple (illustration, no source)",8,9,10,"multiple","Illustration only; no market source","judgement"])
    p5_ass = {ass.cell(r,1).value:r for r in range(2,ass.max_row+1)}
    # Panel coverage is linked to Target channel mix; panel spend ratios are live from Sources_Panel.
    value.append(["MY share of sales covered by panel", "=1-SUMIFS(Target!F:F,Target!A:A,\"traditional_trade\",Target!B:B,\"MY\")", "Target channel mix"])
    value.append(["MY panel promo spend ÷ panel gross sales", "=SUMIFS(Sources_Panel!G:G,Sources_Panel!A:A,\"MY\")/SUMIFS(Sources_Panel!F:F,Sources_Panel!A:A,\"MY\")", "Sources_Panel"])
    value.append(["SG share of sales covered by panel", "=SUMIFS(Target!F:F,Target!B:B,\"SG\",Target!E:E,\"synthetic\")", "Target channel mix"])
    value.append(["SG panel promo spend ÷ panel gross sales", "=SUMIFS(Sources_Panel!G:G,Sources_Panel!A:A,\"SG\")/SUMIFS(Sources_Panel!F:F,Sources_Panel!A:A,\"SG\")", "Sources_Panel"])
    value.append(["Trade spend is assumed spread evenly across channels."])
    value.append(["2025 unit cost ÷ list price, MY large pack", "=INDEX(Sources_SKU!I:I,MATCH(\"SKU-MY-05\",Sources_SKU!A:A,0))/INDEX(Sources_SKU!G:G,MATCH(\"SKU-MY-05\",Sources_SKU!A:A,0))", "Sources_SKU"])
    my_cost_ratio_row=value.max_row
    value.append(["2025 unit cost ÷ list price, SG large pack", "=INDEX(Sources_SKU!I:I,MATCH(\"SKU-SG-08\",Sources_SKU!A:A,0))/INDEX(Sources_SKU!G:G,MATCH(\"SKU-SG-08\",Sources_SKU!A:A,0))", "Sources_SKU"])
    sg_cost_ratio_row=value.max_row
    value.append(["MY non-promoted share of panel category", "=SUMIFS(Sources_Panel!F:F,Sources_Panel!A:A,\"MY\",Sources_Panel!B:B,\"snacks_confectionery\",Sources_Panel!C:C,\"SKU-MY-05\",Sources_Panel!D:D,0)/SUMIFS(Sources_Panel!F:F,Sources_Panel!A:A,\"MY\",Sources_Panel!B:B,\"snacks_confectionery\")", "Sources_Panel"])
    my_nonpromo_row=value.max_row
    value.append(["SG non-promoted share of panel category", "=SUMIFS(Sources_Panel!F:F,Sources_Panel!A:A,\"SG\",Sources_Panel!B:B,\"sauces_condiments\",Sources_Panel!C:C,\"SKU-SG-08\",Sources_Panel!D:D,0)/SUMIFS(Sources_Panel!F:F,Sources_Panel!A:A,\"SG\",Sources_Panel!B:B,\"sauces_condiments\")", "Sources_Panel"])
    sg_nonpromo_row=value.max_row
    # Scenario model follows the panel-input block with its own headers.
    value.append(["Value plan scenarios · USD m", "Low", "Base", "High"])
    pnl_target_rows = {c: next(r for r in range(2,target.max_row+1) if target.cell(r,1).value==c and target.cell(r,2).value==2025) for c in ("MY","SG")}
    value.append(["Addressable promotion spend", "MY", "SG", "Total"])
    addr_row = value.max_row
    value.append(["2025 gross sales USD m"])
    for col,country in zip((2,3),("MY","SG")):
        rr=pnl_target_rows[country]
        fxid=f"wb_{country}_pa.nus.fcrf_2025"
        value.cell(value.max_row,col,f"='Sources_Target_PnL'!D{pnl_row(country,2025)}/Sources!E{source_row[fxid]}")
    value.cell(value.max_row,4,f"=SUM(B{value.max_row}:C{value.max_row})")
    gross_usd_row=value.max_row
    value.append(["Addressable spend USD m"])
    value.cell(value.max_row,2,f"=B{gross_usd_row}*$B$3*$B$4")
    value.cell(value.max_row,3,f"=C{gross_usd_row}*$B$5*$B$6")
    value.cell(value.max_row,4,f"=SUM(B{value.max_row}:C{value.max_row})")
    addressable_row=value.max_row
    value.append(["Donor spend share of 2025 spend",f'=SUMIFS(Promo_Summary!$F${cell_start}:$F${cell_start+29},Promo_Summary!$J${cell_start}:$J${cell_start+29},"Donor")/SUM(Promo_Summary!$F${cell_start}:$F${cell_start+29})'])
    value.append(["Donor spend USD m",f"=D{addressable_row}*B{value.max_row}"])
    donor_spend_row=value.max_row
    value.append(["Receiver ROI 2025",None,"live from Promo_Summary"])
    value.cell(value.max_row,2,f'=SUMIFS(Promo_Summary!$G${cell_start}:$G${cell_start+29},Promo_Summary!$L${cell_start}:$L${cell_start+29},"Receiver")/SUMIFS(Promo_Summary!$F${cell_start}:$F${cell_start+29},Promo_Summary!$L${cell_start}:$L${cell_start+29},"Receiver")-1')
    receiver_roi_row=value.max_row
    value.append(["Donor ROI 2025",None,"live from Promo_Summary"])
    value.cell(value.max_row,2,f'=SUMIFS(Promo_Summary!$G${cell_start}:$G${cell_start+29},Promo_Summary!$J${cell_start}:$J${cell_start+29},"Donor")/SUMIFS(Promo_Summary!$F${cell_start}:$F${cell_start+29},Promo_Summary!$J${cell_start}:$J${cell_start+29},"Donor")-1')
    donor_roi_row=value.max_row
    value.append(["Lever 1 · spend reallocation"])
    lever1_row=value.max_row+1
    value.append(["Gain",None,None,None])
    for col,scenario in zip((2,3,4),("Low","Base","High")):
        ac=p5_ass["Share of donor spend moved"]
        rc=p5_ass["Response kept on moved spend"]
        real=p5_ass["Realisation, both levers"]
        value.cell(lever1_row,col,f"=$B${donor_spend_row}*Assumptions!{get_column_letter(col)}{ac}*(Assumptions!{get_column_letter(col)}{rc}*(1+$B${receiver_roi_row})-(1+$B${donor_roi_row}))*Assumptions!{get_column_letter(col)}{real}")
    value.append(["Ceiling with no haircuts",f"=$B${donor_spend_row}*((1+$B${receiver_roi_row})-(1+$B${donor_roi_row}))"])
    value.append(["Lever 2 · price-pack"])
    price_row=value.max_row+1
    value.append(["MY snacks base · USD m", f"=SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"MY\",'Sources_Target'!C:C,\"snacks_confectionery\")/Sources!E{source_row['wb_MY_pa.nus.fcrf_2025']}/(1-Target!E10)*B{my_nonpromo_row}"])
    my_price_base_row=value.max_row
    value.append(["SG sauces base · USD m", f"=SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"SG\",'Sources_Target'!C:C,\"sauces_condiments\")/Sources!E{source_row['wb_SG_pa.nus.fcrf_2025']}/(1-Target!E11)*B{sg_nonpromo_row}"])
    sg_price_base_row=value.max_row
    value.append(["MY unit cost ÷ list price",f"=B{my_cost_ratio_row}","Sources_SKU"])
    my_cost_link_row=value.max_row
    value.append(["SG unit cost ÷ list price",f"=B{sg_cost_ratio_row}","Sources_SKU"])
    sg_cost_link_row=value.max_row
    value.append(["Price-pack gain",None,None,None])
    price_gain_row=value.max_row
    for col in (2,3,4):
        scenario_col=get_column_letter(col)
        p_ass=p5_ass["Large-pack price rise"]
        e_ass=p5_ass["Price elasticity"]
        realization=p5_ass["Realisation, both levers"]
        value.cell(price_gain_row,col,f"=(B{my_price_base_row}*((1+Assumptions!{scenario_col}{p_ass}-B{my_cost_link_row})*(1+Assumptions!{scenario_col}{e_ass}*Assumptions!{scenario_col}{p_ass})-(1-B{my_cost_link_row}))+B{sg_price_base_row}*((1+Assumptions!{scenario_col}{p_ass}-B{sg_cost_link_row})*(1+Assumptions!{scenario_col}{e_ass}*Assumptions!{scenario_col}{p_ass})-(1-B{sg_cost_link_row})))*Assumptions!{scenario_col}{realization}")
    value.append(["Small packs gaining volume is ignored, which understates the lever."])
    value.append(["Entry EBITDA 2025", "=SUM(Target!H10:H11)", "=SUM(Target!H10:H11)", "=SUM(Target!H10:H11)"])
    entry_row=value.max_row
    value.append(["Running cost",*[f"=-Assumptions!{get_column_letter(c)}{p5_ass['Yearly running cost, USD m']}" for c in (2,3,4)]])
    running_row=value.max_row
    value.append(["Net uplift",*[f"={get_column_letter(c)}{lever1_row}+{get_column_letter(c)}{price_gain_row}+{get_column_letter(c)}{running_row}" for c in (2,3,4)]])
    uplift_row=value.max_row
    value.append(["Run-rate EBITDA",*[f"={get_column_letter(c)}{entry_row}+{get_column_letter(c)}{uplift_row}" for c in (2,3,4)]])
    runrate_row=value.max_row
    value.append(["Uplift, % of entry EBITDA",*[f"={get_column_letter(c)}{uplift_row}/{get_column_letter(c)}{entry_row}" for c in (2,3,4)]])
    uplift_pct_row=value.max_row
    value.append(["Value at entry multiple",*[f"={get_column_letter(c)}{entry_row}*Assumptions!{get_column_letter(c)}{p5_ass['EBITDA multiple (illustration, no source)']}" for c in (2,3,4)]])
    value_row=value.max_row
    value.append(["Value added",*[f"={get_column_letter(c)}{uplift_row}*Assumptions!{get_column_letter(c)}{p5_ass['EBITDA multiple (illustration, no source)']}-Assumptions!{get_column_letter(c)}{p5_ass['One-off cost, USD m']}" for c in (2,3,4)]])
    value.append(["The plan is small. In the low case it does not cover its own cost. It does not support paying a premium."])

    risks = wb.create_sheet("Risks")
    ass.append(["Gross margin percentage scale",100,None,None,"scale","Source gross margin values are stored as percentage points","derived from source"])
    margin_scale_row=ass.max_row
    risks.append(["Quantified annual risk", "Mild", "Mid", "Severe", "Mid USD m", "Mid % of entry EBITDA"])
    # Inputs are visible and labelled judgement on Assumptions.
    risk_inputs=[]
    for label,low,mid,high,reason in (("Nutri-Grade volume loss",.05,.10,.15,"No public estimate for food; shown as a range"),("Input cost rise",.01,.02,.03,"Simple stress test"),("Share loss continues",.01,.02,.03,"About one to two years of the recent gap to the market")):
        ass.append([label,low,mid,high,"share",reason,"judgement"]); risk_inputs.append(ass.max_row)
    nutri_gp_formula='=SUMPRODUCT((Sources_Target!$A$3:$A$177=2025)*(Sources_Target!$B$3:$B$177="SG")*((Sources_Target!$C$3:$C$177="noodles_convenience")+(Sources_Target!$C$3:$C$177="sauces_condiments"))*Sources_Target!$E$3:$E$177*Sources_Target!$G$3:$G$177)/Assumptions!$B$' + str(margin_scale_row) + '/Sources!$E$' + str(source_row['wb_SG_pa.nus.fcrf_2025'])
    input_cost_formula='=(SUMIFS(Sources_Target_PnL!$G:$G,Sources_Target_PnL!$A:$A,2025,Sources_Target_PnL!$B:$B,"MY")/Sources!$E$' + str(source_row['wb_MY_pa.nus.fcrf_2025']) + '+SUMIFS(Sources_Target_PnL!$G:$G,Sources_Target_PnL!$A:$A,2025,Sources_Target_PnL!$B:$B,"SG")/Sources!$E$' + str(source_row['wb_SG_pa.nus.fcrf_2025']) + ')'
    share_gp_formula='=(SUMIFS(Sources_Target_PnL!$H:$H,Sources_Target_PnL!$A:$A,2025,Sources_Target_PnL!$B:$B,"MY")/Sources!$E$' + str(source_row['wb_MY_pa.nus.fcrf_2025']) + '+SUMIFS(Sources_Target_PnL!$H:$H,Sources_Target_PnL!$A:$A,2025,Sources_Target_PnL!$B:$B,"SG")/Sources!$E$' + str(source_row['wb_SG_pa.nus.fcrf_2025']) + ')'
    risk_bases = [nutri_gp_formula, input_cost_formula, share_gp_formula]
    risks.append(["Nutri-Grade extension, mid-2027: volume lost in SG noodles and sauces",*[f"=-({risk_bases[0][1:]})*Assumptions!{get_column_letter(c)}{risk_inputs[0]}" for c in (2,3,4)],"=C2",f"=E2/Value_Bridge!$B${entry_row}"])
    risks.append(["Input costs rise and are not passed on",*[f"=-({risk_bases[1][1:]})*Assumptions!{get_column_letter(c)}{risk_inputs[1]}" for c in (2,3,4)],"=C3",f"=E3/Value_Bridge!$B${entry_row}"])
    risks.append(["Share loss continues: revenue lost at average gross margin",*[f"=-({risk_bases[2][1:]})*Assumptions!{get_column_letter(c)}{risk_inputs[2]}" for c in (2,3,4)],"=C4",f"=E4/Value_Bridge!$B${entry_row}"])
    risks.append(["Risk register", "Why it matters", "Evidence (live figure or source id)", "Likelihood", "Impact", "What to ask for in diligence"])
    register = [
        ("Losing share in both countries, including all three faster-growing MY categories","Growth trails market, including faster-growing categories","MY category growth versus market growth","High","High","Customer and SKU-level share history, channel and competitor wins/losses"),
        ("Nutri-Grade extension (REG-008)","May affect SG noodles and sauces demand","REG-008 exposure in Target","High","Medium","SKU nutrition tests, package labels, reformulation and timing plan"),
        ("Input costs, thin EBITDA margin","Cost inflation directly reduces a thin margin","Cost of goods USD m and EBITDA USD m","Medium","High","Commodity exposure, contracts, hedging, pass-through history"),
        ("Dependence on modern trade", "Concentrated retailer access and bargaining power",'= "Modern trade MY "&TEXT(SUMIFS(Target!F:F,Target!A:A,"modern_trade",Target!B:B,"MY"),"0%")&"; SG "&TEXT(SUMIFS(Target!F:F,Target!A:A,"modern_trade",Target!B:B,"SG"),"0%")',"Medium","Medium","Retailer concentration, terms, listing fees, rebate and renewal schedule"),
        ("Two SG SKUs not halal certified","May limit access to some customers",'= "SG uncertified SKUs "&(COUNTIFS(Sources_SKU!D:D,"SG",Sources_SKU!K:K,"FALSE"))',"Low","Low","SKU certification status, expiry and application status"),
        ("Sweetened milk drinks and the MY sugar duty (REG-003): sugar content of the chocolate milk is not on file","Exposure cannot be confirmed from current product data","REG-003; SKU-MY-02 sugar content not on file","Medium","Low","Product-specific sugar content and duty treatment"),
        ("MY dairy market probably understated","Sizing estimate may be too low","Dairy peer market coverage percentage","Medium","Medium","Independent category market data and retailer sell-through"),
        ("SG sauces market probably understated","Sizing estimate may be too low","SG sauces implied share percentage","High","Low","Independent category market data and household coverage"),
        ("Trade spend outside the panel","Panel promotion spend covers only part of total trade spend","Unexplained share of trade spend in MY and SG","High","Medium","Listing fees, rebates, off-invoice, display and other trade-spend ledger"),
    ]
    for idx,row in enumerate(register):
        risks.append(row)
        rr=risks.max_row
        if idx==0:
            target_growth_row=next(r for r in range(2,target.max_row+1) if target.cell(r,1).value=="total" and target.cell(r,2).value=="MY" and target.cell(r,3).value==2025)
            risks.cell(rr,3,f'= "MY growth "&TEXT(Target!E{target_growth_row},"0.0%")&" vs market "&TEXT(Target!F{target_growth_row},"0.0%")')
        elif idx==1:
            risks.cell(rr,3,'= "SG revenue exposed "&TEXT(Target!D53,"0.0%")')
        elif idx==2:
            risks.cell(rr,3,f'= "Cost of goods USD m "&TEXT({risk_bases[1][1:]},"0.0")&"; EBITDA USD m "&TEXT(Value_Bridge!B{entry_row},"0.0")')
        elif idx==3:
            risks.cell(rr,3,'= "Modern trade MY "&TEXT(SUMIFS(Target!F:F,Target!A:A,"modern_trade",Target!B:B,"MY"),"0%")&"; SG "&TEXT(SUMIFS(Target!F:F,Target!A:A,"modern_trade",Target!B:B,"SG"),"0%")')
        elif idx==4:
            risks.cell(rr,3,'= "SG uncertified SKUs "&COUNTIFS(Sources_SKU!D:D,"SG",Sources_SKU!K:K,"FALSE")')
        elif idx==6:
            coverage_table_header=next(r for r in range(1,rec.max_row+1) if rec.cell(r,1).value=="Coverage by category")
            peer_cov_row=next(r for r in range(coverage_table_header+1,rec.max_row+1) if rec.cell(r,1).value=="dairy")
            risks.cell(rr,3,f'= "Dairy peer coverage "&TEXT(Reconciliation!D{peer_cov_row},"0.0%")')
        elif idx==7:
            sg_sauces_row=next(r for r in range(2,target.max_row+1) if target.cell(r,1).value=="sauces_condiments" and target.cell(r,2).value=="SG" and target.cell(r,3).value==2025)
            risks.cell(rr,3,f'= "SG sauces implied share "&TEXT(Target!D{sg_sauces_row},"0.0%")')
        elif idx==8:
            risks.cell(rr,3,'= "Outside panel MY "&TEXT(1-Risks!B16,"0.0%")&"; SG "&TEXT(1-Risks!C16,"0.0%")')
    risks.append(["Addressable promotion spend as share of total trade spend", "MY", "SG"])
    risks.append(["Share", f"=Value_Bridge!B{addressable_row}/Target!I10", f"=Value_Bridge!C{addressable_row}/Target!I11"])
    risks.append(["Trade spend outside panel", "=1-B16", "=1-C16"])
    risks_share_row=16
    risks.append(["One year of a 2% cost rise outweighs the base-case value plan more than five times."])

    # Expected figures are entered only in Checks.
    # P3 tables and all expected values are kept as explicit, auditable check rows.
    checks.append(["Check","Calculated","Expected","Relative difference","Result"])
    for (country,year),(local,usd) in CHECKS.items():
        r=checks.max_row+1
        checks.append([f"{country} {year} local currency m",f"=SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"{country}\",'Sizing_TopDown'!B:B,{year})",local,f"=ABS(B{r}-C{r})/C{r}",f'=IF(D{r}<=Assumptions!B{arow["Check tolerance"]},"PASS","FAIL")'])
        r=checks.max_row+1
        checks.append([f"{country} {year} USD m",f"=SUMIFS('Sizing_TopDown'!H:H,'Sizing_TopDown'!A:A,\"{country}\",'Sizing_TopDown'!B:B,{year})",usd,f"=ABS(B{r}-C{r})/C{r}",f'=IF(D{r}<=Assumptions!B{arow["Check tolerance"]},"PASS","FAIL")'])
    for cat,expected in zip(CATEGORIES,[4946.1,2862.2,5677.8,2403.2,6488.6]):
        r=checks.max_row+1; checks.append([f"MY 2024 {cat} MYR m",f"=SUMIFS('Sizing_TopDown'!F:F,'Sizing_TopDown'!A:A,\"MY\",'Sizing_TopDown'!B:B,2024,'Sizing_TopDown'!C:C,\"{cat}\")",expected,f"=ABS(B{r}-C{r})/C{r}",f'=IF(D{r}<=Assumptions!B{arow["Check tolerance"]},"PASS","FAIL")'])
    # Sensitivity is a separate block on Assumptions, including the MY total.
    ass["I1"]="MY proxy sensitivity ±25%"
    ass["I2"]="Category"; ass["J2"]="Low MYR m"; ass["K2"]="Base MYR m"; ass["L2"]="High MYR m"
    for idx,cat in enumerate(CATEGORIES+["total"],start=3):
        ass.cell(idx,9,cat)
        catcrit='"'+cat+'"' if cat!="total" else '"*"'
        base=f'=SUMIFS(\'Sizing_TopDown\'!F:F,\'Sizing_TopDown\'!A:A,"MY",\'Sizing_TopDown\'!B:B,2024,\'Sizing_TopDown\'!C:C,{catcrit})'
        ass.cell(idx,10,f"={base[1:]}*(1-$B${arow['MY proxy sensitivity']})")
        ass.cell(idx,11,base)
        ass.cell(idx,12,f"={base[1:]}*(1+$B${arow['MY proxy sensitivity']})")
    for country in ("MY","SG"):
        for scen,expected in zip(("Low","Base","High"),FORECAST_CHECKS[country]):
            frow=forecast_rows[country,scen]
            source_row_2030=next(i for i in range(2,forecast.max_row+1) if forecast.cell(i,1).value==country and forecast.cell(i,2).value==scen and forecast.cell(i,6).value==2030)
            r=checks.max_row+1; checks.append([f"{country} 2030 {scen} LCU m",f"='Forecast'!G{source_row_2030}",expected,f"=ABS(B{r}-C{r})/C{r}",f'=IF(D{r}<=Assumptions!B{arow["Check tolerance"]},"PASS","FAIL")'])
    # Part B expected figures, tolerances follow the brief (0.01 point or USD 0.1m).
    def add_p3_check(label, formula, expected, tolerance="0.0001"):
        r=checks.max_row+1
        checks.append([label,formula,expected,f"=ABS(B{r}-C{r})",f'=IF(D{r}<={tolerance},"PASS","FAIL")'])
    def add_text_check(label, formula, expected):
        r=checks.max_row+1
        checks.append([label,formula,expected,f'=IF(B{r}=C{r},0,1)',f'=IF(D{r}=0,"PASS","FAIL")'])
    expected_pnl={
        "MY 2025 GM":("=Target!D10",.325), "SG 2025 GM":("=Target!D11",.3311),
        "MY 2025 trade spend share":("=Target!E10",.165), "SG 2025 trade spend share":("=Target!E11",.13),
        "MY 2025 EBITDA margin":("=Target!F10",.126), "SG 2025 EBITDA margin":("=Target!F11",.115),
        "USD total 2025 revenue":("=SUM(Target!G10:G11)",206.57),
        "USD total 2025 EBITDA":("=SUM(Target!H10:H11)",25.25),
        "USD total 2025 trade spend":("=SUM(Target!I10:I11)",37.39),
        "USD total 2021 revenue":("=SUM(Target!G2:G3)",179.51),
        "USD total 2021 EBITDA":("=SUM(Target!H2:H3)",18.77),
        "SG REG-008 exposure":("=(SUM(SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"SG\",'Sources_Target'!C:C,\"noodles_convenience\"),SUMIFS('Sources_Target'!E:E,'Sources_Target'!A:A,2025,'Sources_Target'!B:B,\"SG\",'Sources_Target'!C:C,\"sauces_condiments\")))/SUMIFS('Sources_Target_PnL'!F:F,'Sources_Target_PnL'!A:A,2025,'Sources_Target_PnL'!B:B,\"SG\")",.4011),
    }
    for label,(formula,expected) in expected_pnl.items(): add_p3_check(label,formula,expected,"0.1" if "USD" in label else "0.0001")
    displayed_usd_totals=((2021,"G",179.51),(2021,"H",18.77),(2025,"G",206.57),(2025,"H",25.25),(2025,"I",37.39))
    for year,col,expected in displayed_usd_totals:
        rr=next(r for r in range(2,target.max_row+1) if target.cell(r,1).value=="USD total" and target.cell(r,3).value==year)
        add_p3_check(f"Displayed USD total {year} {col}",f"=Target!{col}{rr}",expected,"0.1")
    add_p3_check("MY TargetCo growth a year",f"={my_growth}",.0441)
    add_p3_check("SG TargetCo growth a year",f"={sg_growth}",.0294)
    add_p3_check("MY market growth a year",f"={my_mkt}",.0594)
    add_p3_check("SG market growth a year",f"={sg_mkt}",.0491)
    growth_table={
        ("MY","dairy"):(.0400,.0136),("SG","dairy"):(.0276,.0491),
        ("MY","snacks_confectionery"):(.0456,.0375),("SG","snacks_confectionery"):(.0358,.0491),
        ("MY","noodles_convenience"):(.0434,.0880),("SG","noodles_convenience"):(.0175,.0491),
        ("MY","sauces_condiments"):(.0483,.0905),("SG","sauces_condiments"):(.0341,.0491),
        ("MY","bakery_breakfast"):(.0436,.0750),("SG","bakery_breakfast"):(.0302,.0491),
    }
    for (country,cat),(tg,mg) in growth_table.items():
        rr=next(r for r in range(2,target.max_row+1) if target.cell(r,1).value==cat and target.cell(r,2).value==country and target.cell(r,3).value==2025)
        add_p3_check(f"Growth {country} {cat} TargetCo",f"=Target!E{rr}",tg)
        add_p3_check(f"Growth {country} {cat} market",f"=Target!F{rr}",mg)
    for country,vals in (("MY",(.0350,.0330)),("SG",(.0534,.0495))):
        for year,expected in zip((2021,2025),vals):
            rr=next(r for r in range(2,target.max_row+1) if target.cell(r,1).value=="total" and target.cell(r,2).value==country and target.cell(r,3).value==year)
            add_p3_check(f"Total share {country} {year}",f"=Target!D{rr}",expected)
    pool_total_expected={"MY":(836.2,1104.1,1287.2),"SG":(298.7,388.0,450.0),"Both":(1134.9,1492.1,1737.3)}
    for country,values in pool_total_expected.items():
        rr=next(r for r in range(2,segments.max_row+1) if segments.cell(r,1).value==country and segments.cell(r,2).value=="total")
        for col,expected in zip("CDE",values): add_p3_check(f"Pool total {country} {col}",f"=Segments!{col}{rr}",expected,"0.1")
    domestic_expected={"Nestlé Malaysia":.7702,"Kawan":.5512,"Oriental Food":.4042,"Apollo":.7416}
    for rr in range(2,peer_tab.max_row+1):
        name=peer_tab.cell(rr,1).value
        if name in domestic_expected: add_p3_check(f"Domestic share {name}",f"=Peers!N{rr}",domestic_expected[name])
    # Public peer table figures and disclosed margins are formula checks against source links.
    peer_expected={"Nestlé Malaysia":(.0466,None,None,None),"Dutch Lady":(.0386,.2969,.1031,None),"Hup Seng":(-.0017,None,None,None),"Kawan":(.0011,None,None,None),"Delfi":(.0541,.2655,None,.1184),"Oriental Food":(.127,.1777,None,.0978),"Apollo":(.1027,None,None,None),"Farm Fresh":(.1893,.3213,None,.194)}
    for rr in range(2,peer_tab.max_row+1):
        name=peer_tab.cell(rr,1).value
        if name not in peer_expected: continue
        for col,expected,label in ((7,peer_expected[name][0],"growth"),(8,peer_expected[name][1],"gross margin"),(10,peer_expected[name][2],"operating margin"),(12,peer_expected[name][3],"EBITDA margin")):
            if expected is not None: add_p3_check(f"Peer {name} {label}",f"=Peers!{get_column_letter(col)}{rr}",expected)
    segment_expected={
        "MY dairy":[268.9,279.9,291.0],"SG dairy":[107.3,111.7,116.1],"MY snacks_confectionery":[93.1,116.2,139.2],"SG snacks_confectionery":[38.5,48.1,57.6],
        "MY noodles_convenience":[184.8,275.9,334.0],"SG noodles_convenience":[38.4,57.3,69.3],"MY sauces_condiments":[78.2,116.8,141.4],"SG sauces_condiments":[12.1,18.1,21.9],"MY bakery_breakfast":[211.2,315.3,381.7],"SG bakery_breakfast":[102.4,152.9,185.1]}
    for rr in range(2,segments.max_row+1):
        key=f"{segments.cell(rr,1).value} {segments.cell(rr,2).value}"
        if key in segment_expected:
            for col,exp in zip("CDE",segment_expected[key]): add_p3_check(f"Segment {key} {col}",f"=Segments!{col}{rr}",exp,"0.1")
    share_expected={
        ("MY","dairy"):(.03,.0333),("MY","snacks_confectionery"):(.0467,.0482),("MY","noodles_convenience"):(.0274,.0232),("MY","sauces_condiments"):(.0742,.0633),("MY","bakery_breakfast"):(.0265,.0235),
        ("SG","dairy"):(.0439,.0404),("SG","snacks_confectionery"):(.0608,.0578),("SG","noodles_convenience"):(.062,.0549),("SG","sauces_condiments"):(.2603,.2457),("SG","bakery_breakfast"):(.029,.0269)}
    share_rows={}
    for rr in range(2,target.max_row+1):
        if target.cell(rr,1).value in CATEGORIES and target.cell(rr,3).value in (2021,2025): share_rows[(target.cell(rr,2).value,target.cell(rr,1).value,target.cell(rr,3).value)]=rr
    for (country,cat),(v21,v25) in share_expected.items():
        for year,expected in ((2021,v21),(2025,v25)):
            add_p3_check(f"Share {country} {cat} {year}",f"=Target!D{share_rows[country,cat,year]}",expected)
    for rr in range(2,9):
        add_text_check(f"RightToWin {right.cell(rr,1).value}",f"=RightToWin!B{rr}",right.cell(rr,2).value if rr in (2,) else {3:"Weak",4:"Neutral",5:"Neutral",6:"Neutral",7:"Neutral",8:"Strong"}[rr])
    # Ten independent local-currency tie-outs for revenue and gross profit.
    for year in YEARS:
        for country in ("MY","SG"):
            pr=pnl_row(country,year); frows=fin_rows(country,year)
            for kind,col in (("net revenue",5),("gross profit",7)):
                # Sum detailed synthetic financials by source column and compare to P&L.
                fin_col="E" if kind=="net revenue" else "E"
                fin_formula="+".join(f"'Sources_Target'!{fin_col}{rr}" if kind=="net revenue" else f"'Sources_Target'!E{rr}*'Sources_Target'!G{rr}/100" for rr in frows)
                pnl_col="F" if kind=="net revenue" else "H"
                add_p3_check(f"Tie-out {country} {year} {kind}",f"=({fin_formula})-'Sources_Target_PnL'!{pnl_col}{pr}",0,"0.01")
    # One control confirms no SECONDARY peer observation entered the summary.
    add_p3_check("No SECONDARY peer row used",f'=COUNTIF(Peers!P2:P9,"*SECONDARY*")',0,"0")
    # P5 Part A and C–F checks use explicit expected figures from the brief.
    add_p3_check("RightToWin MY dairy 2025 margin", "=RightToWin!D5", .264, ".001")
    add_p3_check("RightToWin MY snacks 2025 margin", "=RightToWin!E5", .369, ".001")
    add_text_check("RightToWin cost position remains Neutral", "=RightToWin!B5", "Neutral")
    add_p3_check("SG REG-008 exposure", "=Target!D53", .4011488699, ".00000001")
    add_p3_check("Promotion source event rows", "=COUNTA(Sources_Promo!A3:A2105)", 2103, "0")
    add_p3_check("Promotion source formula year rows", "=COUNT(Sources_Promo!T3:T2105)", 2103, "0")
    add_p3_check("Promotion donor share 2025", f"=Value_Bridge!B{donor_spend_row}/Value_Bridge!D{addressable_row}", .2766, ".0001")
    add_p3_check("Promotion donor ROI 2025", f"=Value_Bridge!B{donor_roi_row}", -.385, ".001")
    add_p3_check("Promotion receiver ROI 2025", f"=Value_Bridge!B{receiver_roi_row}", .337, ".001")
    add_p3_check("Promotion donor ROI 2024", f'=SUMIFS(Promo_Summary!$D${cell_start}:$D${cell_start+29},Promo_Summary!$J${cell_start}:$J${cell_start+29},"Donor")/SUMIFS(Promo_Summary!$C${cell_start}:$C${cell_start+29},Promo_Summary!$J${cell_start}:$J${cell_start+29},"Donor")-1', -.419, ".001")
    add_p3_check("Promotion receiver ROI 2024", f'=SUMIFS(Promo_Summary!$D${cell_start}:$D${cell_start+29},Promo_Summary!$L${cell_start}:$L${cell_start+29},"Receiver")/SUMIFS(Promo_Summary!$C${cell_start}:$C${cell_start+29},Promo_Summary!$L${cell_start}:$L${cell_start+29},"Receiver")-1', .301, ".001")
    add_p3_check("Promotion donor selected cells", f'=COUNTIF(Promo_Summary!$J${cell_start}:$J${cell_start+29},"Donor")', 8, "0")
    add_p3_check("Promotion receiver selected cells", f'=COUNTIF(Promo_Summary!$L${cell_start}:$L${cell_start+29},"Receiver")', 8, "0")
    add_p3_check("Addressable promotion spend USD m", f"=Value_Bridge!D{addressable_row}", 14.439, ".005")
    add_p3_check("MY addressable promotion spend USD m", f"=Value_Bridge!B{addressable_row}", 8.357, ".005")
    add_p3_check("SG addressable promotion spend USD m", f"=Value_Bridge!C{addressable_row}", 6.083, ".005")
    add_p3_check("No-haircut promotion ceiling USD m", f"=Value_Bridge!B{lever1_row+1}", 2.886, ".005")
    expected_bridge = {
        "Entry EBITDA 2025":(entry_row,(25.245,25.245,25.245),.005),
        "Lever 1":(lever1_row,(.257,.709,1.505),.005),
        "Lever 2":(price_gain_row,(.020,.082,.200),.005),
        "Net uplift":(uplift_row,(-.123,.490,1.405),.005),
        "Run-rate EBITDA":(runrate_row,(25.122,25.736,26.650),.005),
        "Uplift percent":(uplift_pct_row,(-.005,.019,.056),.001),
        "Value at entry multiple":(value_row,(202.0,227.2,252.5),.1),
        "Value added":(value_row+1,(-1.78,3.81,13.45),.1),
    }
    for label,(rr,expected,tolerance) in expected_bridge.items():
        for col,number in zip("BCD",expected):
            add_p3_check(f"P5 {label} {col}", f"=Value_Bridge!{col}{rr}", number, str(tolerance))
    for label,expected,rr in (("Nutri-Grade mid annual USD m",-1.036,2),("Input cost mid annual USD m",-2.780,3),("Share loss mid annual USD m",-1.351,4)):
        add_p3_check(label, f"=Risks!E{rr}", expected, ".001")
        add_p3_check(label.replace("USD m","percent of entry EBITDA"),f"=Risks!F{rr}",expected/25.245,".0001")
    for row,base,label,mild,severe in ((2,10.356,"Nutri-Grade",.05,.15),(3,139.009,"Input cost",.01,.03),(4,67.566,"Share loss",.01,.03)):
        for col,rate,scenario in ((2,mild,"mild"),(4,severe,"severe")):
            add_p3_check(f"{label} {scenario} annual USD m",f"=Risks!{get_column_letter(col)}{row}",-base*rate,".001")
        add_p3_check(f"{label} mid percentage of entry EBITDA",f"=Risks!F{row}",-base*(.10 if row==2 else .02)/25.245,".0001")
    for ix,row in enumerate(range(2,8)):
        item=promo_summary[promo_summary.dimension.eq("depth")].iloc[ix]
        for col,expected,label in ((2,int(item["events"]),"events"),(3,float(item["loss_making_share"]),"loss share"),(4,float(item["median_roi"]),"median ROI"),(5,float(item["incremental_gp_usd"])/1e6,"incremental GP USD m"),(6,float(item["dip_gp_usd"])/1e6,"dip GP USD m"),(7,float(item["cannibalised_gp_usd"])/1e6,"cannibalised GP USD m"),(8,float(item["trade_spend_local_usd"])/1e6,"trade spend USD m"),(9,int(item["keep"]),"keep"),(10,int(item["fix"]),"fix"),(11,int(item["stop"]),"stop")):
            tolerance="0" if label in {"events","keep","fix","stop"} else ".0000001"
            add_p3_check(f"P4b depth {item['value']} {label}",f"=Promo_Summary!{get_column_letter(col)}{row}",expected,tolerance)
    add_p3_check("MY addressable promotion share of trade spend",f"=Risks!B16",.312,".001")
    add_p3_check("SG addressable promotion share of trade spend",f"=Risks!C16",.571,".001")
    # Comprehensive typography, number formats, widths, and readable headers.
    navy="17365D"; blue="0000FF"; green="008000"; white="FFFFFF"
    for ws in wb.worksheets:
        ws.freeze_panes="A2"; ws.sheet_view.showGridLines=False
        for row in ws.iter_rows():
            for cell in row:
                cell.font=Font(name="Calibri",size=10,color="000000")
                if cell.data_type=="f": cell.font=Font(name="Calibri",size=10,color="000000")
                if cell.value is not None and isinstance(cell.value,str) and "!" in cell.value:
                    cell.font=Font(name="Calibri",size=10,color=green)
                if ws.title in {"Sources","Sources_Peers"} and cell.row >= 2:
                    cell.font=Font(name="Calibri",size=10,color=blue)
                if ws.title.startswith("Sources_") and cell.row >= 3:
                    cell.font=Font(name="Calibri",size=10,color=blue)
        if ws.title in {"Sources","Sources_Peers","Assumptions","Sizing_TopDown","Reconciliation","Forecast","Checks","Peers","Segments","Target","RightToWin","Sources_Promo","Sources_Panel","Promo_Summary","Value_Bridge","Risks"}:
            for c in ws[1]:
                if c.value is not None:
                    c.fill=PatternFill("solid",fgColor=navy); c.font=Font(name="Calibri",bold=True,color=white)
        for col in ws.columns:
            letter=get_column_letter(col[0].column)
            maxlen=max((len(str(c.value)) if c.value is not None else 0 for c in col),default=10)
            ws.column_dimensions[letter].width=min(max(maxlen+2,12),62)
        if ws.title in ("Sources","Sources_Peers","Sources_Target","Sources_Target_PnL","Sources_SKU","Sources_Other","Sources_Promo","Sources_Panel","Assumptions","Sizing_TopDown","Reconciliation","Forecast","Checks","Peers","Segments","Target","RightToWin","Promo_Summary","Value_Bridge","Risks"):
            ws.auto_filter.ref=ws.dimensions
    # Style all table headers on the Reconciliation detail header too.
    coverage_header = next(r for r in range(1, rec.max_row + 1) if rec.cell(r, 1).value == "Coverage by category")
    for header_row in (2, coverage_header):
        for c in rec[header_row]:
            if c.value is not None: c.fill=PatternFill("solid",fgColor=navy); c.font=Font(name="Calibri",bold=True,color=white)
    for cell in ass[1][8:12]+ass[2][8:12]:
        cell.fill=PatternFill("solid",fgColor=navy); cell.font=Font(name="Calibri",bold=True,color=white)
    for row in sizing.iter_rows(min_row=2):
        for c in (row[3],row[4],row[5],row[6],row[7]): c.number_format="#,##0.0;[Red](#,##0.0);-"
    for row in checks.iter_rows(min_row=2):
        for c in row[1:4]: c.number_format="#,##0.0;[Red](#,##0.0);-"
        row[3].number_format="0.000%"
    for row in ass.iter_rows(min_row=2,max_col=7):
        for c in row[1:4]:
            c.number_format="0.0%" if row[4].value=="share" or row[4].value=="relative" else "0"
            if not (isinstance(c.value,str) and c.value.startswith("=")):
                c.font=Font(name="Calibri",size=10,color=blue)
    for row in ass.iter_rows(min_row=3,min_col=10,max_col=12):
        for c in row: c.number_format="#,##0.0;[Red](#,##0.0);-"
    for row in forecast.iter_rows(min_row=2):
        for c in row[2:5]: c.number_format="0.00%"
        row[6].number_format="#,##0.0"
    for row in rec.iter_rows(min_row=3,min_col=4,max_col=8):
        for c in row:
            c.number_format="#,##0.0;[Red](#,##0.0);-"
    for rr in range(3,10): rec.cell(rr,6).number_format="0.0%"
    for rr in range(coverage_header+1,coverage_header+5): rec.cell(rr,4).number_format="0.0%"
    # P3b table formats keep numeric values readable and distinct from General.
    for rr in range(2,peer_tab.max_row+1):
        for col in (2,3,4,9,11,13,15): peer_tab.cell(rr,col).number_format="0"
        for col in (6,): peer_tab.cell(rr,col).number_format="#,##0.0"
        for col in (7,8,10,12,14): peer_tab.cell(rr,col).number_format="0.0%"
    for rr in range(2,segments.max_row+1):
        for col in (3,4,5): segments.cell(rr,col).number_format="#,##0.0"
        for col in (6,7,8): segments.cell(rr,col).number_format="0.0%"
    for rr in range(2,target.max_row+1):
        if target.cell(rr,1).value in ("MY","SG") and isinstance(target.cell(rr,2).value,(int,float)):
            target.cell(rr,2).number_format="0"
            for col in (3,7,8,9): target.cell(rr,col).number_format="#,##0.0"
            for col in (4,5,6): target.cell(rr,col).number_format="0.00%"
        elif target.cell(rr,1).value in CATEGORIES or target.cell(rr,1).value=="total":
            if isinstance(target.cell(rr,3).value,(int,float)): target.cell(rr,3).number_format="0"
            for col in (4,5,6): target.cell(rr,col).number_format="0.0%"
        elif target.cell(rr,1).value=="REG-008 exposure":
            target.cell(rr,3).number_format="0"
            target.cell(rr,4).number_format="0.00%"
        elif target.cell(rr,5).value=="synthetic":
            for col in (3,4): target.cell(rr,col).number_format="#,##0.0"
            target.cell(rr,6).number_format="0.0%"
        elif target.cell(rr,1).value=="USD total":
            target.cell(rr,3).number_format="0"
            for col in (7,8,9): target.cell(rr,col).number_format="#,##0.0"
    for rr in range(2,9):
        right.cell(rr,4).number_format='0.0 "pp"' if rr==3 else "0.0%"
        right.cell(rr,5).number_format="0.0%"
    right["E3"].number_format='0.0 "pp"'
    for rr in range(9,13): right.cell(rr,3).number_format="0"
    # No numeric table value on the four P3b tabs is left in General.
    for ws in (peer_tab,segments,target,right):
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,(int,float)) and cell.number_format=="General":
                    cell.number_format="0.0"
    for rr in range(2,promo_summary_tab.max_row+1):
        if rr <= 7:
            for col in (2,9,10,11): promo_summary_tab.cell(rr,col).number_format="0"
            for col in (3,4): promo_summary_tab.cell(rr,col).number_format="0.0%"
            for col in range(5,9): promo_summary_tab.cell(rr,col).number_format="#,##0.000"
        elif rr > cell_start:
            promo_summary_tab.cell(rr,2).number_format="0"
            for col in (3,4,6,7): promo_summary_tab.cell(rr,col).number_format="#,##0.000"
            for col in (5,8): promo_summary_tab.cell(rr,col).number_format="0.0%"
            for col in (9,11): promo_summary_tab.cell(rr,col).number_format="0"
    for rr in range(2,promo_source.max_row+1):
        for col in (20,): promo_source.cell(rr,col).number_format="0"
        for col in (21,22): promo_source.cell(rr,col).number_format="#,##0.00"
        for col in (20,21,22):
            if promo_source.cell(rr,col).data_type=="f": promo_source.cell(rr,col).font=Font(name="Calibri",size=10,color="000000")
    for rr in (risks_share_row,):
        for col in (2,3): risks.cell(rr,col).number_format="0.0%"
    for rr in range(cell_start,cell_start+30):
        for col in (5,8): promo_summary_tab.cell(rr,col).number_format="0.0%"
    for rr in range(2,value.max_row+1):
        for col in range(2,5):
            if isinstance(value.cell(rr,col).value,(int,float)) or (isinstance(value.cell(rr,col).value,str) and value.cell(rr,col).value.startswith("=")):
                value.cell(rr,col).number_format="#,##0.000;[Red](#,##0.000);-"
    for rr in (uplift_pct_row,):
        for col in range(2,5): value.cell(rr,col).number_format="0.0%"
    for rr in range(2,risks.max_row+1):
        for col in range(2,5):
            if isinstance(risks.cell(rr,col).value,str) and risks.cell(rr,col).value.startswith("="):
                risks.cell(rr,col).number_format="#,##0.000;[Red](#,##0.000);-"
        for col in (6,): risks.cell(rr,col).number_format="0.0%;[Red](0.0%);-"
    for rr in (3,4,5,6,my_cost_ratio_row,sg_cost_ratio_row,my_nonpromo_row,sg_nonpromo_row,my_cost_link_row,sg_cost_link_row):
        value.cell(rr,2).number_format="0.0%"
    for rr in (value.cell(donor_spend_row-1,1).row,receiver_roi_row,donor_roi_row): value.cell(rr,2).number_format="0.0%"
    for header_ws, header_rows in ((promo_source,(2,)),(panel,(2,)),(promo_summary_tab,(1,8)),(value,(1,2,next(r for r in range(1,value.max_row+1) if value.cell(r,1).value=="Addressable promotion spend"))),(risks,(1,5))):
        for header_row in header_rows:
            for c in header_ws[header_row]:
                if c.value is not None:
                    c.fill=PatternFill("solid",fgColor=navy); c.font=Font(name="Calibri",bold=True,color=white)
    wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"
    output_path.parent.mkdir(parents=True,exist_ok=True); wb.save(output_path)
    return output_path

if __name__ == "__main__":
    print(build_model())
