# Builds the financial-model test workbooks (DCF, three statements, LBO, budget, messy sales, KPIs).
# Run: python3 make.py OUTDIR, then recalculate with LibreOffice so the files hold saved results:
#   soffice --headless --calc --convert-to xlsx --outdir . OUTDIR/*.xlsx
import sys, openpyxl, datetime as dt, random
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table
OUT=(sys.argv[1] if len(sys.argv) > 1 else '.') + '/'
random.seed(7)
def name(wb, n, ref):
    wb.defined_names[n] = DefinedName(n, attr_text=ref)

# ---------- 1. DCF ----------
wb=openpyxl.Workbook(); a=wb.active; a.title='Assumptions'
rows=[('Revenue FY24',1250.0),('Growth Y1',0.12),('Growth Y2',0.10),('Growth Y3',0.08),('Growth Y4',0.06),('Growth Y5',0.05),
('EBITDA margin',0.22),('D&A % rev',0.04),('Capex % rev',0.05),('NWC % rev',0.10),('Tax rate',0.25),('Risk-free',0.042),('Beta',1.15),
('ERP',0.055),('Cost of debt',0.065),('Debt weight',0.30),('Terminal growth',0.025),('Net debt',420.0),('Shares out',85.0),('Scenario',2)]
for i,(k,v) in enumerate(rows,1): a.cell(i,1,k); a.cell(i,2,v)
name(wb,'TaxRate','Assumptions!$B$11'); name(wb,'TGR','Assumptions!$B$17'); name(wb,'Scenario','Assumptions!$B$20')
a['A22']='Cost of equity'; a['B22']='=B12+B13*B14'
a['A23']='WACC'; a['B23']='=(1-B16)*B22+B16*B15*(1-TaxRate)'
name(wb,'WACC','Assumptions!$B$23')
a['D1']='Scenario'; a['E1']='Bear'; a['F1']='Base'; a['G1']='Bull'
a['D2']='Margin adj'; a['E2']=-0.03; a['F2']=0; a['G2']=0.02
a['A24']='Margin used'; a['B24']='=B7+CHOOSE(Scenario,E2,F2,G2)'
a['A25']='Margin used (INDEX/MATCH)'; a['B25']='=B7+INDEX(E2:G2,MATCH("Base",E1:G1,0))'
d=wb.create_sheet('DCF')
d['A1']='Year'; 
for j in range(6): d.cell(1,2+j,2024+j)
labels=['Revenue','Growth','EBITDA','D&A','EBIT','Taxes','NOPAT','Capex','NWC','Change NWC','FCF','Period','Discount factor','PV FCF']
for i,l in enumerate(labels,2): d.cell(i,1,l)
from openpyxl.utils import get_column_letter as L
d['B2']='=Assumptions!B1'; d['B9']='=B2*Assumptions!$B$9'; d['B10']='=B2*Assumptions!$B$10'
for j in range(1,6):
    c=L(2+j); p=L(1+j)
    d[f'{c}3']=f'=Assumptions!B{1+j}'
    d[f'{c}2']=f'={p}2*(1+{c}3)'
    d[f'{c}4']=f'={c}2*Assumptions!$B$24'
    d[f'{c}5']=f'={c}2*Assumptions!$B$8'
    d[f'{c}6']=f'={c}4-{c}5'
    d[f'{c}7']=f'=MAX(0,{c}6)*TaxRate'
    d[f'{c}8']=f'={c}6-{c}7'
    d[f'{c}9']=f'={c}2*Assumptions!$B$9'
    d[f'{c}10']=f'={c}2*Assumptions!$B$10'
    d[f'{c}11']=f'={c}10-{p}10'
    d[f'{c}12']=f'={c}8+{c}5-{c}9-{c}11'
    d[f'{c}13']=f'={c}1-$B$1'
    d[f'{c}14']=f'=1/(1+WACC)^{c}13'
    d[f'{c}15']=f'={c}12*{c}14'
d['A17']='Sum PV FCF'; d['B17']='=SUM(C15:G15)'
d['A18']='Terminal value'; d['B18']='=G12*(1+TGR)/(WACC-TGR)'
d['A19']='PV TV'; d['B19']='=B18*G14'
d['A20']='EV'; d['B20']='=B17+B19'
d['A21']='Equity'; d['B21']='=B20-Assumptions!B18'
d['A22']='Per share'; d['B22']='=ROUND(B21/Assumptions!B19,2)'
d['A23']='NPV check'; d['B23']='=NPV(WACC,C12:G12)'
d['A24']='TV % EV'; d['B24']='=B19/B20'
d['A25']='Implied EV/EBITDA'; d['B25']='=IFERROR(B20/C4,"n/a")'
# sensitivity table (formula based, not data table)
s=wb.create_sheet('Sensitivity')
s['A1']='Price per share: WACC (down) x TGR (across)'
tg=[0.015,0.02,0.025,0.03,0.035]; wc=[0.07,0.08,0.09,0.10,0.11]
for j,g in enumerate(tg): s.cell(2,2+j,g)
for i,w in enumerate(wc):
    s.cell(3+i,1,w)
    for j in range(5):
        cc=L(2+j); r=3+i
        s.cell(r,2+j,f'=ROUND((SUMPRODUCT(DCF!$C$12:$G$12,1/(1+$A{r})^DCF!$C$13:$G$13)+DCF!$G$12*(1+{cc}$2)/($A{r}-{cc}$2)/(1+$A{r})^5-Assumptions!$B$18)/Assumptions!$B$19,2)')
s['A9']='Max'; s['B9']='=MAX(B3:F7)'; s['A10']='Min'; s['B10']='=MIN(B3:F7)'
s['A11']='Where base sits'; s['B11']='=INDEX(B3:F7,MATCH(0.09,A3:A7,0),MATCH(0.025,B2:F2,0))'
wb.save(OUT+'dcf.xlsx')

# ---------- 2. Three-statement ----------
wb=openpyxl.Workbook(); i_=wb.active; i_.title='IS'
yrs=[2023,2024,2025,2026,2027]
for j,y in enumerate(yrs): 
    for sh in []: pass
def hdr(ws):
    ws['A1']='USD m'
    for j,y in enumerate(yrs): ws.cell(1,2+j,f'FY{y}')
hdr(i_)
bs=wb.create_sheet('BS'); hdr(bs); cf=wb.create_sheet('CF'); hdr(cf); dp=wb.create_sheet('Schedules'); hdr(dp)
isl=['Revenue','COGS','Gross profit','Opex','EBITDA','Depreciation','EBIT','Interest','EBT','Tax','Net income','Dividends']
for k,l in enumerate(isl,2): i_.cell(k,1,l)
i_['B2']=800; i_['B3']='=-B2*0.58'; i_['B5']='=-B2*0.2'
for j in range(5):
    c=L(2+j); p=L(1+j)
    if j>0:
        i_[f'{c}2']=f'={p}2*1.07'; i_[f'{c}3']=f'=-{c}2*0.58'; i_[f'{c}5']=f'=-{c}2*0.2'
    i_[f'{c}4']=f'={c}2+{c}3'
    i_[f'{c}6']=f'={c}4+{c}5'
    i_[f'{c}7']=f'=-Schedules!{c}4'
    i_[f'{c}8']=f'={c}6+{c}7'
    i_[f'{c}9']=f'=-Schedules!{c}9'
    i_[f'{c}10']=f'={c}8+{c}9'
    i_[f'{c}11']=f'=-MAX(0,{c}10)*0.25'
    i_[f'{c}12']=f'={c}10+{c}11'
    i_[f'{c}13']=f'=-ROUND({c}12*0.3,1)'
# schedules: PP&E and debt
for k,l in enumerate(['PP&E open','Capex','Depreciation','PP&E close','','Debt open','Repayment','Debt close','Interest'],2): dp.cell(k,1,l)
for j in range(5):
    c=L(2+j); p=L(1+j)
    dp[f'{c}2']= 600 if j==0 else f'={p}5'
    dp[f'{c}3']=f'=IS!{c}2*0.06'
    dp[f'{c}4']=f'={c}2/10'
    dp[f'{c}5']=f'={c}2+{c}3-{c}4'
    dp[f'{c}7']= 300 if j==0 else f'={p}9'
    dp[f'{c}8']=f'=MIN({c}7,50)'
    dp[f'{c}9']=f'={c}7-{c}8'
    dp[f'{c}10']=f'=AVERAGE({c}7,{c}9)*0.06' if False else f'={c}7*0.06'
# BS
for k,l in enumerate(['Cash','Receivables','Inventory','PP&E','Total assets','Payables','Debt','Equity','Total L+E','Check'],2): bs.cell(k,1,l)
for j in range(5):
    c=L(2+j); p=L(1+j)
    bs[f'{c}3']=f'=IS!{c}2*45/365'
    bs[f'{c}4']=f'=-IS!{c}3*60/365'
    bs[f'{c}5']=f'=Schedules!{c}5'
    bs[f'{c}7']=f'=-IS!{c}3*30/365'
    bs[f'{c}8']=f'=Schedules!{c}9'
    if j==0:
        bs['B2']=120
        bs['B9']='=B6-B7-B8'
    else:
        bs[f'{c}2']=f'=CF!{c}14'
        bs[f'{c}9']=f'={p}9+IS!{c}12+IS!{c}13'
    bs[f'{c}6']=f'=SUM({c}2:{c}5)'
    bs[f'{c}10']=f'={c}7+{c}8+{c}9'
    bs[f'{c}11']=f'=IF(ABS({c}6-{c}10)<0.001,"OK","ERROR")'
# CF
for k,l in enumerate(['Net income','Depreciation','Change receivables','Change inventory','Change payables','CFO','Capex','CFI','Debt repaid','Dividends','CFF','Net change','Opening cash','Closing cash'],2): cf.cell(k,1,l)
for j in range(1,5):
    c=L(2+j); p=L(1+j)
    cf[f'{c}2']=f'=IS!{c}12'; cf[f'{c}3']=f'=-IS!{c}7'
    cf[f'{c}4']=f'=-(BS!{c}3-BS!{p}3)'; cf[f'{c}5']=f'=-(BS!{c}4-BS!{p}4)'; cf[f'{c}6']=f'=BS!{c}7-BS!{p}7'
    cf[f'{c}7']=f'=SUM({c}2:{c}6)'; cf[f'{c}8']=f'=-Schedules!{c}3'; cf[f'{c}9']=f'={c}8'
    cf[f'{c}10']=f'=-Schedules!{c}8'; cf[f'{c}11']=f'=IS!{c}13'; cf[f'{c}12']=f'={c}10+{c}11'
    cf[f'{c}13']=f'={c}7+{c}9+{c}12'; cf[f'{c}14']=f'=BS!{p}2'; cf[f'{c}15']=f'={c}14+{c}13'
# fix: closing cash row 15, BS cash should ref row15
for j in range(1,5):
    c=L(2+j); bs[f'{c}2']=f'=CF!{c}15'
r=wb.create_sheet('Ratios'); hdr(r)
for k,(l,f) in enumerate([('Gross margin','=IS!{c}4/IS!{c}2'),('EBITDA margin','=IS!{c}6/IS!{c}2'),('ROE','=IS!{c}12/BS!{c}9'),('Net debt/EBITDA','=(BS!{c}8-BS!{c}2)/IS!{c}6'),('Current ratio','=(BS!{c}2+BS!{c}3+BS!{c}4)/BS!{c}7'),('Rev CAGR','=IF(COLUMN()=2,"",(IS!{c}2/IS!$B$2)^(1/(COLUMN()-2))-1)')],2):
    r.cell(k,1,l)
    for j in range(5): r.cell(k,2+j,f.format(c=L(2+j)))
r['A9']='All checks OK'; r['B9']='=COUNTIF(BS!B11:F11,"OK")=5'
wb.save(OUT+'three-statement.xlsx')

# ---------- 3. LBO ----------
wb=openpyxl.Workbook(); l=wb.active; l.title='LBO'
l['A1']='Entry EBITDA'; l['B1']=150
l['A2']='Entry multiple'; l['B2']=9.5
l['A3']='Enterprise value'; l['B3']='=B1*B2'
l['A4']='Senior debt x'; l['B4']=4
l['A5']='Sub debt x'; l['B5']=1.5
l['A6']='Senior debt'; l['B6']='=B1*B4'
l['A7']='Sub debt'; l['B7']='=B1*B5'
l['A8']='Fees'; l['B8']='=B3*2%'
l['A9']='Sponsor equity'; l['B9']='=B3+B8-B6-B7'
l['A10']='Senior rate'; l['B10']=0.07; l['A11']='Sub rate'; l['B11']=0.11; l['A12']='Exit multiple'; l['B12']=10
l['A14']='Year'; l['A15']='Date'; l['A16']='EBITDA'; l['A17']='Senior int'; l['A18']='Sub int'; l['A19']='Tax'; l['A20']='Capex'; l['A21']='FCF for debt'; l['A22']='Senior open'; l['A23']='Senior paydown'; l['A24']='Senior close'; l['A25']='Sub close'
for j in range(6):
    c=L(2+j); p=L(1+j)
    l[f'{c}14']=j
    l[f'{c}15']=dt.date(2025,6,30) if j==0 else f'=EDATE({p}15,12)'
    l[f'{c}15'].number_format='yyyy-mm-dd'
    if j==0:
        l['B16']='=B1'; l['B24']='=B6'; l['B25']='=B7'
        continue
    l[f'{c}16']=f'=ROUND({p}16*1.06,2)'
    l[f'{c}17']=f'={p}24*$B$10'
    l[f'{c}18']=f'={p}25*$B$11'
    l[f'{c}19']=f'=MAX(0,({c}16-{c}17-{c}18-{c}16*0.3))*0.25'
    l[f'{c}20']=f'={c}16*0.15'
    l[f'{c}21']=f'={c}16-{c}17-{c}18-{c}19-{c}20'
    l[f'{c}22']=f'={p}24'
    l[f'{c}23']=f'=MIN({c}22,MAX(0,{c}21))'
    l[f'{c}24']=f'={c}22-{c}23'
    l[f'{c}25']=f'={p}25'
l['A27']='Exit EV'; l['B27']='=G16*B12'
l['A28']='Exit equity'; l['B28']='=B27-G24-G25'
l['A29']='MOIC'; l['B29']='=B28/B9'
l['A30']='IRR'; l['B30']='=B29^(1/5)-1'
l['A31']='IRR (cash flows)'; l['B31']='=IRR(B33:G33)'
l['A32']='XIRR'; l['B32']='=XIRR(B33:G33,B15:G15)'
l['A33']='Equity CF'; l['B33']='=-B9'; 
for j in range(1,5): l[f'{L(2+j)}33']=0
l['G33']='=B28'
l['A35']='Sub debt PMT'; l['B35']='=PMT(B11,5,-B7)'
l['A36']='Year1 interest'; l['B36']='=IPMT(B11,1,5,-B7)'
l['A37']='Year1 principal'; l['B37']='=PPMT(B11,1,5,-B7)'
l['A38']='Cum interest'; l['B38']='=CUMIPMT(B11,5,B7,1,5,0)'
l['A39']='Rate check'; l['B39']='=RATE(5,-B35,B7)'
l['A40']='NPER'; l['B40']='=NPER(B11,-B35,B7)'
l['A41']='FV'; l['B41']='=FV(0.05,10,-100,-1000)'
l['A42']='PV'; l['B42']='=PV(0.08,10,-50)'
l['A43']='MIRR'; l['B43']='=MIRR(B33:G33,0.07,0.1)'
l['A44']='XNPV'; l['B44']='=XNPV(0.1,B33:G33,B15:G15)'
l['A45']='SLN'; l['B45']='=SLN(1000,100,9)'
l['A46']='DDB'; l['B46']='=DDB(1000,100,9,2)'
l['A47']='DB'; l['B47']='=DB(1000,100,9,2)'
l['A48']='SYD'; l['B48']='=SYD(1000,100,9,2)'
l['A49']='EFFECT'; l['B49']='=EFFECT(0.06,12)'
l['A50']='NOMINAL'; l['B50']='=NOMINAL(0.0617,12)'
l['A51']='YEARFRAC'; l['B51']='=YEARFRAC(B15,G15,1)'
l['A52']='Days'; l['B52']='=DAYS(G15,B15)'
l['A53']='Networkdays'; l['B53']='=NETWORKDAYS(B15,C15)'
l['A54']='EOMONTH'; l['B54']='=EOMONTH(B15,3)'
l['A55']='Text date'; l['B55']='=TEXT(B15,"mmm yyyy")'
l['A56']='Fmt money'; l['B56']='=TEXT(B9,"$#,##0.0")'
wb.save(OUT+'lbo.xlsx')

# ---------- 4. Budget with table + SUMIFS ----------
wb=openpyxl.Workbook(); t=wb.active; t.title='Transactions'
t.append(['Date','Dept','Category','Amount','Type'])
depts=['Sales','Marketing','R&D','Ops','HR']; cats=['Salaries','Travel','Software','Rent','Events']
for k in range(400):
    d0=dt.date(2025,1,1)+dt.timedelta(days=random.randint(0,364))
    t.append([d0, random.choice(depts), random.choice(cats), round(random.uniform(50,5000),2), random.choice(['Actual','Actual','Actual','Committed'])])
for r_ in range(2,402): t.cell(r_,1).number_format='yyyy-mm-dd'
tab=Table(displayName='Tx', ref='A1:E401'); t.add_table(tab)
b=wb.create_sheet('Budget')
b['A1']='Dept'; 
for m in range(12): b.cell(1,2+m,dt.date(2025,m+1,1)); b.cell(1,2+m).number_format='mmm'
b['N1']='Total'; b['O1']='Budget'; b['P1']='Variance'; b['Q1']='Var %'; b['R1']='Flag'
for k,dname in enumerate(depts,2):
    b.cell(k,1,dname)
    for m in range(12):
        c=L(2+m)
        b.cell(k,2+m,f'=SUMIFS(Tx[Amount],Tx[Dept],$A{k},Tx[Date],">="&{c}$1,Tx[Date],"<="&EOMONTH({c}$1,0),Tx[Type],"Actual")')
    b[f'N{k}']=f'=SUM(B{k}:M{k})'
    b[f'O{k}']=100000+k*15000
    b[f'P{k}']=f'=O{k}-N{k}'
    b[f'Q{k}']=f'=IFERROR(P{k}/O{k},0)'
    b[f'R{k}']=f'=IF(Q{k}<0,"Over",IF(Q{k}<0.1,"Tight","OK"))'
b['A7']='Total'
for m in range(15): c=L(2+m); b[f'{c}7']=f'=SUBTOTAL(9,{c}2:{c}6)'
b['A9']='Travel YTD'; b['B9']='=SUMIF(Tx[Category],"Travel",Tx[Amount])'
b['A10']='Avg ticket R&D'; b['B10']='=ROUND(AVERAGEIFS(Tx[Amount],Tx[Dept],"R&D"),2)'
b['A11']='Count committed'; b['B11']='=COUNTIFS(Tx[Type],"Committed")'
b['A12']='Largest'; b['B12']='=MAX(Tx[Amount])'
b['A13']='Largest dept'; b['B13']='=INDEX(Tx[Dept],MATCH(MAX(Tx[Amount]),Tx[Amount],0))'
b['A14']='Median'; b['B14']='=MEDIAN(Tx[Amount])'
b['A15']='P90'; b['B15']='=PERCENTILE(Tx[Amount],0.9)'
b['A16']='Stdev'; b['B16']='=ROUND(STDEV(Tx[Amount]),4)'
b['A17']='Rank Sales'; b['B17']='=RANK(N2,N2:N6)'
b['A18']='Q1 Sales'; b['B18']='=SUM(OFFSET(B2,0,0,1,3))'
b['A19']='Indirect'; b['B19']='=SUM(INDIRECT("N2:N6"))'
b['A20']='Sumproduct'; b['B20']='=SUMPRODUCT((Tx[Dept]="Ops")*(Tx[Category]="Rent")*Tx[Amount])'
b['A21']='Rows'; b['B21']='=ROWS(Tx[Amount])'
b['A22']='Lookup'; b['B22']='=VLOOKUP("Ops",A2:R6,14,FALSE)'
b['A23']='HLookup'; b['B23']='=HLOOKUP("Budget",A1:R6,3,FALSE)'
b['A24']='Forecast'; b['B24']='=ROUND(FORECAST(13,B2:M2,{1,2,3,4,5,6,7,8,9,10,11,12}),4)'
b['A25']='Trend slope'; b['B25']='=ROUND(SLOPE(B2:M2,{1,2,3,4,5,6,7,8,9,10,11,12}),4)'
b['A26']='Correl'; b['B26']='=ROUND(CORREL(B2:M2,B3:M3),6)'
b['A27']='Month of max'; b['B27']='=TEXT(INDEX(B1:M1,MATCH(MAX(B2:M2),B2:M2,0)),"mmmm")'
wb.save(OUT+'budget.xlsx')

# ---------- 5. Messy business data ----------
wb=openpyxl.Workbook(); m=wb.active; m.title='Sales Report'
m['A1']='ACME Corp - Regional Sales Report'; m.merge_cells('A1:G1')
m['A2']='Prepared by finance, figures in USD'
m['A3']=None
m.append(['Order ID','Order Date','Region','Rep','Product','Units','Revenue'])
regions=['North','South','East','West','north ',' South','EAST']
reps=['Ann Lee','Bob Ray','Cy Dunn','Di Moss',None]
prods=['Widget','Gadget','Gizmo','Doohickey']
for k in range(1,301):
    dd=dt.date(2024,1,1)+dt.timedelta(days=random.randint(0,700))
    form=k%6
    date = dd if form<3 else (dd.strftime('%d/%m/%Y') if form==3 else (dd.strftime('%b %d, %Y') if form==4 else dd.strftime('%Y-%m-%d')))
    units = random.randint(1,40)
    rev = units*random.choice([12.5,30,49.99,7.25])
    revv = rev if k%5 else (f'${rev:,.2f}' if k%10==0 else f'{rev:,.2f}')
    if k%37==0: revv=None
    if k%41==0: units='n/a'
    m.append([f'SO-{1000+k}', date, random.choice(regions), random.choice(reps), random.choice(prods), units, revv])
m.append([]); m.append(['Total',None,None,None,None,'=SUM(F5:F304)','=SUM(G5:G304)'])
m.append(['Note: revenue excludes returns'])
m2=wb.create_sheet('Targets')
m2.append(['Region','Target 2024','Target 2025'])
for rg,a1,a2 in [('North',40000,45000),('South',38000,41000),('East',30000,36000),('West',25000,30000)]: m2.append([rg,a1,a2])
m3=wb.create_sheet('Empty sheet')
m4=wb.create_sheet('Pivot-ish')
m4['A1']='Units by product'; m4['A2']='Product'; m4['B2']='Units'
for k,pp in enumerate(prods,3): m4.cell(k,1,pp); m4.cell(k,2,f"=SUMIF('Sales Report'!E:E,A{k},'Sales Report'!F:F)")
wb.save(OUT+'messy-sales.xlsx')

# ---------- 6. Wide time series, KPI style ----------
wb=openpyxl.Workbook(); k=wb.active; k.title='Monthly KPIs'
k.append(['Metric']+[dt.date(2024,1,1)+dt.timedelta(days=31*i) for i in range(18)])
for name_,base in [('MRR',100000),('Customers',820),('Churn %',0.025),('CAC',410),('ARPU',122)]:
    vals=[]; v=base
    for i in range(18): v = v*random.uniform(0.98,1.06) if base>1 else round(random.uniform(0.015,0.04),4); vals.append(round(v,2) if base>1 else v)
    k.append([name_]+vals)
wb.save(OUT+'kpi-wide.xlsx')
print('ok')
