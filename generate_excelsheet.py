import pandas as pd
import numpy as np

excel_path = "generated_excel_sheet.xlsx"

acq = pd.read_csv("sample_acquisition_assumptions.csv")
actuals = pd.read_csv("sample_actuals_12m.csv")
schedule = pd.read_csv("sample_schedule.csv", parse_dates=["contract_signed_dt","ms_due_dt","ms_received_dt","spec_last_change_dt","pub_dt"])
sales = pd.read_csv("sample_sales_weekly.csv", parse_dates=["week"])
trends = pd.read_csv("sample_category_trends.csv", parse_dates=["week"])

list_shape_by_month = (acq.groupby("pub_month")
                         .agg(titles=("title_id","nunique"),
                              forecast_units=("forecast_units_base","sum"),
                              median_rrp=("rrp","median"))
                         .reset_index()
                         .sort_values("pub_month"))

sell = (sales.groupby("title_id")
              .agg(shipped=("shipped_units","sum"),
                   returns=("returns_units","sum"),
                   sellout=("sellout_units","sum"))
              .reset_index())
sell["sellthrough_%"] = np.where(sell["shipped"]>0, (sell["sellout"]-sell["returns"])/sell["shipped"], np.nan)

recent_12w_cutoff = trends["week"].max() - pd.Timedelta(weeks=12)
trend_tab = (trends[trends["week"]>=recent_12w_cutoff]
             .groupby("category").agg(units=("sellout_units","sum")).reset_index())
trend_tab["share_%"] = trend_tab["units"] / trend_tab["units"].sum()

with pd.ExcelWriter(excel_path, engine="xlsxwriter", datetime_format="yyyy-mm-dd", date_format="yyyy-mm-dd") as xw:
    wb  = xw.book

    ws = wb.add_worksheet("Assumptions")
    ws.write("A1", "Acquisition P&L Model (Low/Base/High)")
    ws.write("A2", "Scenario")
    ws.data_validation("B2", {"validate":"list", "source": ["Low","Base","High"]})
    ws.write("B2", "Base")

    acq_cols = ["title_id","title_name","imprint","division","format","pub_month",
                "rrp","discount_pct","unit_cogs","royalty_rate","advance","mkt_cost","overhead_alloc",
                "forecast_units_low","forecast_units_base","forecast_units_high"]
    acq_subset = acq[acq_cols].copy()
    acq_subset.to_excel(xw, sheet_name="Assumptions", startrow=4, startcol=0, index=False)

    nrows = len(acq_subset)+1
    ws.add_table(f"A5:P{5+nrows-1}", {"name":"Acq","header_row":True,"columns":[{"header":c} for c in acq_cols]})

    computed_headers = ["chosen_units","net_price","net_revenue","cogs_total","royalties","contrib_margin","title_costs","profit","margin_%","breakeven_units"]
    for idx, h in enumerate(computed_headers, start=16):
        ws.write(4, idx, h)

    for r in range(5, 5+len(acq_subset)):
        ws.write_formula(r, 16, '=IF($B$2="Low", [@forecast_units_low], IF($B$2="High", [@forecast_units_high], [@forecast_units_base]))')
        ws.write_formula(r, 17, '=[@rrp]*(1-[@discount_pct])')
        ws.write_formula(r, 18, '=[@chosen_units]*[@net_price]')
        ws.write_formula(r, 19, '=[@unit_cogs]*[@chosen_units]')
        ws.write_formula(r, 20, '=[@royalty_rate]*[@net_revenue]')
        ws.write_formula(r, 21, '=[@net_revenue]-[@cogs_total]-[@royalties]')
        ws.write_formula(r, 22, '=[@advance]+[@mkt_cost]+[@overhead_alloc]')
        ws.write_formula(r, 23, '=[@contrib_margin]-[@title_costs]')
        ws.write_formula(r, 24, '=IFERROR([@profit]/[@net_revenue], "")')
        ws.write_formula(r, 25, '=IFERROR(([@advance]+[@mkt_cost]+[@overhead_alloc]) / ([@net_price]-[@unit_cogs]-([@royalty_rate]*[@net_price])), "")')

    cur_format = wb.add_format({"num_format":"£#,##0"})
    pct_format = wb.add_format({"num_format":"0.0%"})
    ws.write("R2", "Net Revenue (scenario)")
    ws.write_formula("S2", '=SUM(Acq[net_revenue])', cur_format)
    ws.write("R3", "Profit (scenario)")
    ws.write_formula("S3", '=SUM(Acq[profit])', cur_format)
    ws.write("R4", "Avg Margin %")
    ws.write_formula("S4", '=AVERAGEIF(Acq[net_revenue],">0",Acq[margin_%])', pct_format)
    ws.write("R5", "Below Breakeven (count)")
    ws.write_formula("S5", '=SUMPRODUCT(--(Acq[chosen_units]<Acq[breakeven_units]))')

    fva_ws = wb.add_worksheet("Forecast_vs_Actuals")
    fva_ws.write("A1", "Forecast vs Actuals (12 months)")
    merge_df = actuals.merge(acq[["title_id","division","format","title_name"]], on="title_id", how="left")
    merge_df.to_excel(xw, sheet_name="Forecast_vs_Actuals", startrow=3, startcol=0, index=False)
    rows = len(merge_df)
    fva_ws.add_table(f"A4:{chr(ord('A')+merge_df.shape[1]-1)}{3+rows+1}", {"name":"FVA","header_row":True})
    startcol = merge_df.shape[1]
    fva_ws.write(3, startcol, "bias_units")
    fva_ws.write(3, startcol+1, "ape_%")
    for r in range(4, 4+rows):
        fva_ws.write_formula(r, startcol+0, '=[@actual_units_12m]-[@forecast_units_base]')
        fva_ws.write_formula(r, startcol+1, '=IFERROR(ABS([@actual_units_12m]-[@forecast_units_base]) / [@forecast_units_base], "")')

    fva_ws.write("A2","KPIs")
    fva_ws.write("B2","MAPE %")
    fva_ws.write_formula("C2",'=AVERAGEIF(FVA[forecast_units_base],">0",FVA[ape_%])', pct_format)
    fva_ws.write("B3","WAPE %")
    fva_ws.write_formula("C3",'=SUMPRODUCT(ABS(FVA[actual_units_12m]-FVA[forecast_units_base]))/SUM(FVA[forecast_units_base])', pct_format)
    fva_ws.write("B4","Forecast bias (units)")
    fva_ws.write_formula("C4",'=SUM(FVA[bias_units])')

    ls_ws = wb.add_worksheet("List_Shape")
    ls_ws.write("A1","Titles by Pub Month")
    list_shape_by_month.to_excel(xw, sheet_name="List_Shape", startrow=2, startcol=0, index=False)
    ls_ws.add_table(f"A3:C{3+len(list_shape_by_month)}", {"name":"ListShape","header_row":True})

    sr_ws = wb.add_worksheet("Schedule_Risk")
    sr_ws.write("A1","Critical Path Risk Flags")
    schedule.to_excel(xw, sheet_name="Schedule_Risk", startrow=3, startcol=0, index=False)
    rows = len(schedule)
    sr_ws.add_table(f"A4:F{4+rows}", {"name":"Sched","header_row":True})
    sr_ws.write(3, 6, "ms_slip_days")
    sr_ws.write(3, 7, "is_slipped")
    sr_ws.write(3, 8, "late_spec_change")
    for r in range(4, 4+rows):
        sr_ws.write_formula(r, 6, '=[@ms_received_dt]-[@ms_due_dt]')
        sr_ws.write_formula(r, 7, '=IF([@ms_slip_days]>14,"Slipped","On time")')
        sr_ws.write_formula(r, 8, '=IF([@pub_dt]-[@spec_last_change_dt]<30,"Late change","OK")')

    sp_ws = wb.add_worksheet("Sales_Perf")
    sp_ws.write("A1","Sell-through by Title")
    sell.to_excel(xw, sheet_name="Sales_Perf", startrow=2, startcol=0, index=False)
    sp_ws.add_table(f"A3:E{3+len(sell)}", {"name":"Sell","header_row":True})
    sp_ws.write("G2","Avg Sell-through %")
    sp_ws.write_formula("H2","=AVERAGE(Sell[sellthrough_%])")

    adv_ws = wb.add_worksheet("Advances")
    adv_ws.write("A1","Advances Recoupment Tracker")
    adv_cols = ["title_id","royalty_rate","advance"]
    acq_adv = acq[adv_cols].copy()
    acq_adv.to_excel(xw, sheet_name="Advances", startrow=3, startcol=0, index=False)
    rows = len(acq_adv)
    adv_ws.add_table(f"A4:C{4+rows}", {"name":"Adv","header_row":True})
    adv_ws.write(3, 3, "net_revenue_to_date")
    adv_ws.write(3, 4, "royalties_to_date")
    adv_ws.write(3, 5, "recouped_%")
    adv_ws.write(3, 6, "fully_recouped")
    for r in range(4, 4+rows):
        adv_ws.write_formula(r, 3, '=IFERROR(XLOOKUP([@title_id],FVA[title_id],FVA[actual_net_rev]),IFERROR(VLOOKUP([@title_id],FVA[[title_id]:[actual_net_rev]],4,FALSE),""))')
        adv_ws.write_formula(r, 4, '=[@royalty_rate]*[@net_revenue_to_date]')
        adv_ws.write_formula(r, 5, '=IFERROR([@royalties_to_date]/[@advance],"")')
        adv_ws.write_formula(r, 6, '=IF([@royalties_to_date]>=[@advance],"Yes","No")')
    adv_ws.write("H2","% Fully Recouped")
    adv_ws.write_formula("I2",'=IFERROR(AVERAGE(IF(Adv[fully_recouped]="Yes",1,0)), "")')

    tr_ws = wb.add_worksheet("Trends")
    tr_ws.write("A1", f"Category Trends – Last 12 Weeks ending {trends['week'].max().date()}")
    trend_tab.to_excel(xw, sheet_name="Trends", startrow=2, startcol=0, index=False)
    tr_ws.add_table(f"A3:C{3+len(trend_tab)}", {"name":"TrendsTbl","header_row":True})

{"excel_path": str(excel_path)}
