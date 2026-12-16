# Extract discount-rate inputs from Damodaran (Jan 2026 update) files into tidy CSVs.
import pandas as pd, warnings, sys, os; warnings.filterwarnings('ignore')
D=sys.argv[1]; OUT=sys.argv[2]
IND=['Advertising','Information Services','Software (Internet)','Software (System & Application)','Real Estate (Operations & Services)','Publishing & Newspapers','Total Market','Total Market (without financials)']
def ind_table(f,key):
    x=pd.read_excel(os.path.join(D,f),sheet_name='Industry Averages',header=None)
    hi=x.index[x.iloc[:,0].astype(str).str.strip()=='Industry Name'][0]
    t=x.iloc[hi+1:].copy(); t.columns=[str(c).strip() for c in x.iloc[hi]]
    t=t[t['Industry Name'].astype(str).str.strip().isin(IND)]
    t.insert(0,'file',key); return t
rows=[]
for f,k in [('betaEurope.xls','beta_europe'),('waccEurope.xls','wacc_europe'),('vebitdaEurope.xls','ev_ebitda_europe')]:
    t=ind_table(f,k); t=t.loc[:,~t.columns.str.startswith('nan')]
    t.to_csv(os.path.join(OUT,f'damodaran_{k}_selected_industries_jan2026.csv'),index=False); print(k,t.shape); print(t.iloc[:,:9].to_string()[:1500])
c=pd.read_excel(os.path.join(D,'ctryprem.xlsx'),sheet_name='ERPs by country',header=None)
hdr=[str(v) for v in c.iloc[7]]
cc=c[c.iloc[:,0].astype(str).isin(['United Kingdom','United States','Germany','Australia','Sweden','Norway','Spain'])].iloc[:,:9]; cc.columns=hdr[:9]
cc.to_csv(os.path.join(OUT,'damodaran_country_erp_jan2026.csv'),index=False); print(cc.to_string())
h=pd.read_excel(os.path.join(D,'histimpl.xls'),sheet_name='Historical Impl Premiums',header=None)
hi=h.index[h.iloc[:,0].astype(str)=='Year'][0]; hh=h.iloc[hi+1:].copy(); hh.columns=[str(v) for v in h.iloc[hi]]
hh=hh[pd.to_numeric(hh['Year'],errors='coerce').notna()]
hh.to_csv(os.path.join(OUT,'damodaran_implied_erp_us_1960_2025.csv'),index=False); print(hh.columns.tolist()); print(hh.tail(3).iloc[:,[0,1,2,9]].to_string() if hh.shape[1]>9 else hh.tail(3).to_string())
