"""P10 - Automated monthly executive report: one command turns the raw daily file into an Excel workbook, a board deck and a summary.
Usage: python run_report.py --month 2022-01   (re-run next month with a new --month; nothing else changes)"""
import sys, os, argparse, numpy as np, pandas as pd, duckdb
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import matplotlib.pyplot as plt, plotly.graph_objects as go
from kit import theme, dash, xl, readme
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
ap=argparse.ArgumentParser(); ap.add_argument('--month',default='2022-01'); ap.add_argument('--raw',default=os.path.join(os.path.dirname(os.path.abspath(__file__)),'covid.csv')); ap.add_argument('--full',action='store_true',help='also write README/dashboard/Excel pivots'); a=ap.parse_args()
HERE=os.path.dirname(os.path.abspath(__file__)); MON=a.month; SRC="Our World in Data COVID-19 daily file (98 MB, ~430k country-days); negative reporting corrections floored at zero"
Q={b.split('\n')[0].strip():b.split('\n',1)[1] for b in open(os.path.join(HERE,'queries.sql')).read().split('-- name: ')[1:]}
con=duckdb.connect(); monthly=con.sql(Q['monthly'].replace('{raw}',os.path.abspath(a.raw))).df(); con.register('monthly_t',monthly)
rep=con.sql(Q['country_report'].replace('{month}',MON)).df(); con.register('report_t',rep); trend=con.sql(Q['global_trend']).df(); cont=con.sql(Q['continent']).df()
if rep.empty: sys.exit(f"No data for {MON}")
pm=(pd.Period(MON)-1).strftime('%Y-%m'); py=(pd.Period(MON)-12).strftime('%Y-%m'); tr=trend.set_index('month')
cases,deaths=int(tr.loc[MON,'cases']),int(tr.loc[MON,'deaths']); cp=tr.cases.get(pm,np.nan); dp=tr.deaths.get(pm,np.nan); dy=tr.deaths.get(py,np.nan)
chg=lambda x,y:(x-y)/y if y and y==y else np.nan; fmtp=lambda v:'n/a' if v!=v else f"{v:+.0%}"
topd=rep.nlargest(10,'deaths_per_m'); watch=rep[(rep.cases_mom_pct>=100)&(rep.cases>=5000)].sort_values('cases_mom_pct',ascending=False).head(10)
lead=cont.iloc[0]; share=lead.deaths/deaths if deaths else 0
head=f"In {pd.Period(MON).strftime('%B %Y')}, reported COVID-19 deaths were {deaths:,} ({fmtp(chg(deaths,dp))} vs prior month) and cases {cases:,} ({fmtp(chg(cases,cp))}); {lead.continent} accounted for {share:.0%} of deaths."
print(head)
tag=MON.replace('-','_'); rep.to_csv(os.path.join(HERE,'data',f'country_report_{tag}.csv'),index=False); trend.to_csv(os.path.join(HERE,'data','global_trend.csv'),index=False)
# charts
t24=trend[trend.month<=MON].tail(24); fig,ax=plt.subplots(figsize=(10,4.6)); ax.bar(t24.month,t24.deaths,color=[theme.RED if m==MON else theme.GREY for m in t24.month]); ax.set_ylabel("Reported deaths per month"); ax.tick_params(axis='x',rotation=60)
for l in ax.get_xticklabels()[::2]: pass
ax.set_xticks(range(0,len(t24),2)); ax.set_xticklabels(t24.month.iloc[::2],rotation=45,ha='right')
theme.titled(fig,f"Global deaths {'rose' if chg(deaths,dp)>0 else 'fell'} {abs(chg(deaths,dp)):.0%} month on month to {deaths:,}" if dp==dp else f"Global deaths were {deaths:,}","Reported COVID-19 deaths, trailing 24 months (selected month in red)",SRC); theme.save(fig,os.path.join(HERE,'charts',f'{tag}_01_trend.png'))
fig,ax=plt.subplots(figsize=(10,4.6)); cc=cont.iloc[::-1]; ax.barh(cc.continent,cc.deaths,color=theme.NAVY); [ax.text(v*1.01,i,f"{v:,.0f}",va='center') for i,v in enumerate(cc.deaths)]; ax.set_xlabel("Reported deaths")
theme.titled(fig,f"{lead.continent} carries {share:.0%} of the month's deaths","Reported deaths by continent",SRC); theme.save(fig,os.path.join(HERE,'charts',f'{tag}_02_continent.png'))
fig,ax=plt.subplots(figsize=(10,4.8)); tt=topd.iloc[::-1]; ax.barh(tt.country,tt.deaths_per_m,color=theme.RED); ax.set_xlabel("Deaths per million people in the month")
theme.titled(fig,f"{topd.iloc[0].country} has the highest death rate at {topd.iloc[0].deaths_per_m:.0f} per million","Ten highest per-capita death rates",SRC); theme.save(fig,os.path.join(HERE,'charts',f'{tag}_03_top_countries.png'))
# deck
NAVY=RGBColor(5,28,44); GREY=RGBColor(110,120,130); prs=Presentation(); prs.slide_width=Inches(13.33); prs.slide_height=Inches(7.5)
def slide(title,img=None,bullets=None,table=None):
    s=prs.slides.add_slide(prs.slide_layouts[6]); tb=s.shapes.add_textbox(Inches(.6),Inches(.4),Inches(12.1),Inches(1.2)); tf=tb.text_frame; tf.word_wrap=True; tf.text=title; r=tf.paragraphs[0].runs[0]; r.font.size=Pt(26); r.font.bold=True; r.font.color.rgb=NAVY
    if img: s.shapes.add_picture(img,Inches(.6),Inches(1.7),width=Inches(8.2))
    x=Inches(9.0) if img else Inches(.8)
    if bullets:
        b=s.shapes.add_textbox(x,Inches(1.8),Inches(3.8) if img else Inches(11.5),Inches(4.8)).text_frame; b.word_wrap=True
        for i,t in enumerate(bullets):
            p=b.paragraphs[0] if i==0 else b.add_paragraph(); p.text="• "+t; p.font.size=Pt(15 if img else 18); p.space_after=Pt(10)
    f=s.shapes.add_textbox(Inches(.6),Inches(6.95),Inches(12),Inches(.4)).text_frame; f.text="Source: "+SRC; f.paragraphs[0].font.size=Pt(9); f.paragraphs[0].font.color.rgb=GREY
    return s
slide(head,bullets=[f"Deaths: {deaths:,} ({fmtp(chg(deaths,dp))} vs prior month, {fmtp(chg(deaths,dy))} vs same month last year)",f"Cases: {cases:,} ({fmtp(chg(cases,cp))} vs prior month)",f"Highest per-capita death rate: {topd.iloc[0].country} ({topd.iloc[0].deaths_per_m:.0f} per million)",f"Countries on the surge watchlist: {len(watch)}","Action: focus review on the watchlist and the highest per-capita countries (next slides)."])
slide(f"Global deaths {'rose' if chg(deaths,dp)>0 else 'fell'} {abs(chg(deaths,dp)):.0%} month on month" if dp==dp else "Global deaths",img=os.path.join(HERE,'charts',f'{tag}_01_trend.png'),bullets=[f"{deaths:,} deaths in {MON}",f"Prior month: {dp:,.0f}" if dp==dp else "No prior month",f"Same month last year: {dy:,.0f}" if dy==dy else "No prior-year data"])
slide(f"{lead.continent} carries {share:.0%} of the month's deaths",img=os.path.join(HERE,'charts',f'{tag}_02_continent.png'),bullets=[f"{r.continent}: {r.deaths:,.0f} deaths, {r.deaths_per_m:.0f} per million" for r in cont.itertuples()])
slide(f"{topd.iloc[0].country} has the highest death rate at {topd.iloc[0].deaths_per_m:.0f} per million",img=os.path.join(HERE,'charts',f'{tag}_03_top_countries.png'),bullets=[f"{r.country}: {r.deaths_per_m:.0f} per million" for r in topd.head(5).itertuples()])
slide("Surge watchlist: countries where cases at least doubled" if len(watch) else "No country shows a case surge this month",bullets=[f"{r.country}: cases {r.cases_mom_pct:+.0f}% vs prior month ({r.cases:,.0f} cases)" for r in watch.itertuples()] or ["No country with 5,000+ cases at least doubled."])
deck=os.path.join(HERE,'reports',f'Executive_Report_{MON}.pptx'); prs.save(deck); print("deck",deck)
open(os.path.join(HERE,'reports',f'Executive_Summary_{MON}.txt'),'w').write(head+"\n\nSurge watchlist:\n"+("\n".join(f"- {r.country}: cases {r.cases_mom_pct:+.0f}% ({r.cases:,.0f})" for r in watch.itertuples()) or "- none")+"\n\nTop per-capita death rates:\n"+"\n".join(f"- {r.country}: {r.deaths_per_m:.0f} per million" for r in topd.itertuples()))
if a.full:
    n=len(rep); R=rep.sort_values('deaths',ascending=False)[['continent','country','population','cases','deaths','deaths_per_m','cases_mom_pct']]
    xl.build(os.path.join(HERE,'excel',f'P10_Executive_Dashboard_{MON}.xlsx'),f"Monthly executive report {MON}","Formula-driven KPIs over the country-month report.",
     [("Countries reporting",f"=COUNTA(Data!B2:B{n+1})","0"),("Cases",f"=SUM(Data!D2:D{n+1})","#,##0"),("Deaths",f"=SUM(Data!E2:E{n+1})","#,##0"),("Deaths per million (global)",f"=SUM(Data!E2:E{n+1})/SUM(Data!C2:C{n+1})*1000000","0.0"),("Countries with 5,000+ cases",f'=COUNTIF(Data!D2:D{n+1},">=5000")',"0")],
     {"Data":R.fillna(''),"Continent":cont,"Top_ten":topd[['country','deaths_per_m']]},
     [dict(table="Continent",type="bar",cat="continent",vals=["deaths"],title="Deaths by continent",anchor="B10",w=560,h=320),dict(table="Top_ten",type="bar",cat="country",vals=["deaths_per_m"],title="Top per-capita death rates",anchor="J10",w=520,h=320)],
     ["Review the surge watchlist.","Focus on the highest per-capita countries.","Re-run monthly with --month."],SRC)
    xl.pivot_workbook(os.path.join(HERE,'excel',f'P10_Pivot_Analysis_{MON}.xlsx'),rep[['continent','country','cases','deaths','deaths_per_m']].fillna(0),[
      dict(name="Cases and deaths by continent",rows=["continent"],cols=[],data=[("cases","sum"),("deaths","sum")],row=0,col=0),
      dict(name="Average deaths per million by continent",rows=["continent"],cols=[],data=[("deaths_per_m","avg")],row=12,col=0),
      dict(name="Countries reporting by continent",rows=["continent"],cols=[],data=[("country","count")],row=22,col=0)])
    f1=go.Figure(go.Bar(x=t24.month,y=t24.deaths,marker_color=[theme.RED if m==MON else theme.GREY for m in t24.month])); f2=go.Figure(go.Bar(y=cont.continent,x=cont.deaths,orientation='h',marker_color=theme.NAVY)); f3=go.Figure(go.Bar(y=topd.country,x=topd.deaths_per_m,orientation='h',marker_color=theme.RED))
    dash.page(os.path.join(HERE,'dashboard.html'),f"Monthly Executive Report: {pd.Period(MON).strftime('%B %Y')}",head,[("Deaths",f"{deaths:,}",fmtp(chg(deaths,dp))+" vs prior month"),("Cases",f"{cases:,}",fmtp(chg(cases,cp))+" vs prior month"),("Surge watchlist",f"{len(watch)}","countries >=2x cases"),("Top death rate",f"{topd.iloc[0].deaths_per_m:.0f}/M",topd.iloc[0].country)],
      [("Deaths, trailing 24 months",f1,1),("Deaths by continent",f2,1),("Highest per-capita death rates",f3,1)],["Review the surge watchlist.","Focus on the highest per-capita countries.","Re-run next month with one command."],SRC)
    readme.write(os.path.join(HERE,'README.md'),"Automated monthly executive reporting: one command, three deliverables",
     f"**A single command (`python run_report.py --month {MON}`) turns a 98 MB raw daily file into a board-ready deck, an Excel workbook and an email summary, so the monthly reporting cycle becomes a re-run instead of a rebuild.**",
     [head,f"**Watchlist:** {len(watch)} countries with 5,000+ cases saw cases at least double vs the prior month.",f"**Highest per-capita deaths:** {', '.join(topd.country.head(3))}."],
     ["Run the pipeline on day one of each month and review only the watchlist and top-ten lists.","Schedule it (cron or a scheduled task) once the data feed is automated.","Extend the same pattern to financial, operational or PMO metrics."],
     "1. DuckDB reads the raw daily file and builds country-month rollups with SQL window logic (prior month, same month last year).\n2. Python computes headline KPIs, ranks and the surge watchlist (rule: cases at least double with 5,000+ cases).\n3. The same run writes charts, a five-slide deck (python-pptx), an Excel workbook with formulas and native PivotTables, an HTML dashboard and a plain-text summary.",
     SRC,[("run_report.py","The whole pipeline"),("queries.sql","SQL"),("reports/","Generated decks and summaries for three example months"),("excel/","Formula dashboard + native PivotTables"),("dashboard.html","Interactive dashboard"),("charts/","Generated charts"),("data/","Outputs")],
     "pip install pandas duckdb matplotlib plotly xlsxwriter python-pptx\npython run_report.py --month 2022-01 --full   # add --full for README/Excel/dashboard\npython run_report.py --month 2021-07           # deck + summary only",
     caveat="Counts are as reported and depend on national testing and reporting practices; reporting changes after 2022 make later months less comparable. The surge rule is a simple screen, not a forecast.")
print("DONE",MON)
