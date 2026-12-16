# Builds tidy month-end UK spot curves (BoE GLC nominal/real/inflation and OIS) at standard tenors.
import openpyxl,glob,os,csv,datetime,sys
BASE=sys.argv[1]; OUT=sys.argv[2]
TENORS=[0.5,1,2,3,5,7,10,15,20,25,30,40]
fams={'nominal':'glcnominalmonthedata','real':'glcrealmonthedata','inflation':'glcinflationmonthedata','ois':'oismonthedata'}
data={}
for fam,d in fams.items():
    for f in sorted(glob.glob(os.path.join(BASE,d,'*.xlsx'))):
        wb=openpyxl.load_workbook(f,read_only=True,data_only=True)
        sh=[s for s in wb.sheetnames if 'spot curve' in s.lower()][0]
        rows=list(wb[sh].iter_rows(values_only=True))
        hi=[i for i,r in enumerate(rows) if r and r[0]=='years:'][0]
        hdr=list(rows[hi]); yrs=[]
        prev=None
        for j,v in enumerate(hdr[1:]):
            if isinstance(v,(int,float)): prev=float(v)
            elif isinstance(v,str) and v.startswith('=') and prev is not None:
                step=float(v.split('+')[-1]) if '+' in v else 0.5; prev=round(prev+step,6)
            else: prev=None
            yrs.append(prev)
        for r in rows[hi+1:]:
            if not isinstance(r[0],datetime.datetime): continue
            dt=r[0].date().isoformat()
            for j,y in enumerate(yrs):
                if y is None: continue
                for t in TENORS:
                    if abs(y-t)<1e-6:
                        v=r[j+1]
                        if isinstance(v,(int,float)): data[(dt,fam,t)]=float(v)
        wb.close()
dates=sorted({k[0] for k in data})
with open(os.path.join(OUT,'uk_spot_curves_month_end_long.csv'),'w',newline='') as fh:
    w=csv.writer(fh); w.writerow(['month_end','curve','tenor_years','spot_rate_pct'])
    for k in sorted(data): w.writerow([k[0],k[1],k[2],round(data[k],4)])
with open(os.path.join(OUT,'uk_spot_curves_month_end_wide.csv'),'w',newline='') as fh:
    w=csv.writer(fh); cols=[(f,t) for f in fams for t in TENORS]
    w.writerow(['month_end']+[f'{f}_{t:g}y' for f,t in cols])
    for dt in dates: w.writerow([dt]+[('' if (dt,f,t) not in data else round(data[(dt,f,t)],4)) for f,t in cols])
print(len(dates),'months',dates[0],dates[-1],len(data),'points')
