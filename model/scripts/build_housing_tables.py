# Builds tidy monthly UK housing driver table from HMRC, Land Registry UK HPI, ONS PIPR rents and BoE series.
import pandas as pd, openpyxl, sys, os, re
H=sys.argv[1]; M=sys.argv[2]; OUT=sys.argv[3]
# HMRC monthly residential transactions
x=pd.read_excel(os.path.join(H,'hmrc_uk_monthly_property_transactions_Nov2026.ods'),engine='odf',sheet_name='Residential_monthly',header=None)
hi=x.index[x[0].astype(str).str.startswith('Month and year')][0]
h=x.iloc[hi+1:].copy(); h.columns=['month','hmrc_england','hmrc_scotland','hmrc_wales','hmrc_ni','hmrc_uk','hmrc_uk_sa']
h=h[h.month.astype(str).str.match(r'^[A-Z][a-z]+ \d{4}')]
h['month']=pd.to_datetime(h.month.astype(str).str.extract(r'^([A-Z][a-z]+ \d{4})')[0],format='%B %Y').dt.to_period('M')
for c in h.columns[1:]: h[c]=pd.to_numeric(h[c],errors='coerce')
nr=pd.read_excel(os.path.join(H,'hmrc_uk_monthly_property_transactions_Nov2026.ods'),engine='odf',sheet_name='Non-residential_monthly',header=None)
hi=nr.index[nr[0].astype(str).str.startswith('Month and year')][0]
nr=nr.iloc[hi+1:,[0,5,6]]; nr.columns=['month','hmrc_nonres_uk','hmrc_nonres_uk_sa']
nr=nr[nr.month.astype(str).str.match(r'^[A-Z][a-z]+ \d{4}')]
nr['month']=pd.to_datetime(nr.month.astype(str).str.extract(r'^([A-Z][a-z]+ \d{4})')[0],format='%B %Y').dt.to_period('M')
for c in nr.columns[1:]: nr[c]=pd.to_numeric(nr[c],errors='coerce')
# Land Registry UK HPI (UK and England rows)
cols=['Date','RegionName','AveragePrice','Index','IndexSA','12m%Change','AveragePriceSA','SalesVolume','CashSalesVolume','MortgageSalesVolume','FTBPrice','NewSalesVolume','OldSalesVolume','NewPrice']
l=pd.read_csv(os.path.join(H,'land_registry_uk_hpi','UK-HPI-full-file-2026-09.csv'),usecols=cols)
l=l[l.RegionName.isin(['United Kingdom','England','London'])]
l['month']=pd.to_datetime(l.Date,format='%d/%m/%Y').dt.to_period('M')
piv=l.pivot_table(index='month',columns='RegionName',values=[c for c in cols if c not in('Date','RegionName')],aggfunc='first')
piv.columns=[f"hpi_{ {'United Kingdom':'uk','England':'eng','London':'ldn'}[r]}_{re.sub(r'[^0-9a-zA-Z]+','_',v).strip('_').lower()}" for v,r in piv.columns]
keep=[c for c in piv.columns if c.startswith('hpi_uk_') and any(k in c for k in ['averageprice','index','12m','salesvolume'])]+[c for c in piv.columns if c.startswith('hpi_eng_')]+['hpi_ldn_averageprice','hpi_ldn_12m_change','hpi_ldn_salesvolume']
piv=piv[[c for c in dict.fromkeys(keep) if c in piv.columns]]
# ONS PIPR rents UK
wb=openpyxl.load_workbook(os.path.join(H,'ons_private_rents','pipr_monthly_price_statistics_Nov2026.xlsx'),read_only=True)
rows=[r for r in wb['Table 1'].iter_rows(values_only=True)]
hdr=rows[2]; r=pd.DataFrame(rows[3:],columns=hdr)
r=r[r['Area name'].isin(['United Kingdom','England','London'])]
r['month']=pd.to_datetime(r['Time period']).dt.to_period('M')
rp=r.pivot_table(index='month',columns='Area name',values=['Index','Annual change','Rental price'],aggfunc='first')
rp.columns=[f"rent_{ {'United Kingdom':'uk','England':'eng','London':'ldn'}[a]}_{v.lower().replace(' ','_')}" for v,a in rp.columns]
rp=rp.apply(pd.to_numeric,errors='coerce')
# BoE monthly series
b1=pd.read_csv(os.path.join(M,'boe_rates_mortgages_monthly.csv')); b2=pd.read_csv(os.path.join(M,'boe_bankrate_mortgage_rates_monthly.csv'))
b=b1.merge(b2,on='DATE',how='outer'); b['month']=pd.to_datetime(b.DATE,format='%d %b %Y').dt.to_period('M')
b=b.drop(columns='DATE').set_index('month').rename(columns={'IUMABEDR':'boe_bank_rate_avg','IUMBEDR':'boe_bank_rate_month_end','IUMSNPY':'boe_gilt_5y_nominal_par_yield','IUMMNPY':'boe_gilt_10y_nominal_par_yield','IUMLNPY':'boe_gilt_20y_nominal_par_yield','LPMVTVX':'boe_mortgage_approvals_house_purchase_sa','IUMBV34':'boe_mortgage_2y_fixed_75ltv','IUMBV42':'boe_mortgage_5y_fixed_75ltv','IUMTLMV':'boe_mortgage_svr'})
df=h.set_index('month').join(nr.set_index('month'),how='outer').join(piv,how='outer').join(rp,how='outer').join(b,how='outer').sort_index()
df=df[df.index>=pd.Period('2000-01','M')]
df.index=df.index.astype(str); df.index.name='month'
df.to_csv(os.path.join(OUT,'uk_housing_drivers_monthly.csv'))
# annual roll-up
a=df.copy(); a['year']=a.index.str[:4]
agg={'hmrc_uk':'sum','hmrc_england':'sum','boe_mortgage_approvals_house_purchase_sa':'sum','hpi_uk_salesvolume':'sum','hpi_eng_newsalesvolume':'sum','hpi_uk_averageprice':'mean','boe_bank_rate_avg':'mean','boe_mortgage_2y_fixed_75ltv':'mean','boe_mortgage_5y_fixed_75ltv':'mean','rent_uk_rental_price':'mean'}
agg={k:v for k,v in agg.items() if k in a.columns}
ann=a.groupby('year').agg(agg); cnt=a.groupby('year').hmrc_uk.count().rename('hmrc_months')
ann=ann.join(cnt); ann.to_csv(os.path.join(OUT,'uk_housing_drivers_annual.csv'))
print(df.shape, df.index[0], df.index[-1]); print(list(df.columns))
print(ann.tail(8).round(1).to_string())
