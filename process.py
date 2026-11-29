import pandas as pd,re,sys
from datetime import datetime as DT
p=sys.argv[1]; out=sys.argv[2]
d=pd.read_excel(p)
d['dt']=pd.to_datetime(d.Date+' '+d.Time,format='%d-%m-%Y %H:%M')
c=d['Attendance Check Point'].str.lower()
d['kind']=['in' if ('вход' in x or 'enter' in x or 'ener' in x) else 'out' for x in c]
D0=d.dt.min().normalize(); D1=D0+pd.Timedelta(days=1)
def T(day,h,m=0): return day+pd.Timedelta(hours=h,minutes=m)
# bad names
def bad(n):
    w=n.split()
    return len(w)<3 or any(len(x)<=2 for x in w)
badn={n for n in d.Name.unique() if bad(n)}
good=d[~d.Name.isin(badn)]
res={'night_in':[], 'night_out':[], 'day_out':[], 'day_in':[]}
shift={}; unc=[]; miss=[]
def dev(g,kind,day,target):
    e=g[(g.kind==kind)&(g.dt.dt.normalize()==day)]
    if e.empty: return 600
    return min(600,min(abs((e.dt-target).dt.total_seconds()/60)))
for n,g in good.groupby('Name'):
    ns=dev(g,'in',D0,T(D0,19))+dev(g,'out',D1,T(D1,6))
    ds=dev(g,'out',D0,T(D0,19))+dev(g,'in',D1,T(D1,8))
    s='ночная' if ns<ds else 'дневная'; shift[n]=s
    if abs(ns-ds)<90: unc.append((n,s,ns,ds))
    ins=g[g.kind=='in'];outs=g[g.kind=='out']
    def add(k,row,note=''):
        res[k].append((row,note))
    if s=='ночная':
        e=ins[(ins.dt>=T(D0,15))&(ins.dt<=T(D0,19))]
        if len(e): add('night_in',e.sort_values('dt').iloc[-1],'по графику')
        else:
            e=ins[(ins.dt>T(D0,19))&(ins.dt<=T(D0,22))]
            if len(e): add('night_in',e.sort_values('dt').iloc[0],'опоздал')
            else: miss.append((n,s,'вход вечером'))
        e=outs[(outs.dt>=T(D1,6))&(outs.dt.dt.normalize()==D1)]
        if len(e): add('night_out',e.sort_values('dt').iloc[0],'')
        else:
            e=outs[(outs.dt<T(D1,6))&(outs.dt>=T(D0,22))]
            if len(e): add('night_out',e.sort_values('dt').iloc[-1],'ушёл до 06:00')
            else: miss.append((n,s,'выход утром'))
    else:
        e=outs[(outs.dt>=T(D0,19))&(outs.dt.dt.normalize()==D0)]
        if len(e): add('day_out',e.sort_values('dt').iloc[-1],'')
        else:
            e=outs[(outs.dt<T(D0,19))&(outs.dt.dt.normalize()==D0)]
            if len(e): add('day_out',e.sort_values('dt').iloc[-1],'ушёл до 19:00')
            else: miss.append((n,s,'выход вечером'))
        e=ins[(ins.dt>=T(D1,5,30))&(ins.dt<=T(D1,8))]
        if len(e): add('day_in',e.sort_values('dt').iloc[0],'')
        else:
            e=ins[(ins.dt>T(D1,8))&(ins.dt<=T(D1,10,30))]
            if len(e): add('day_in',e.sort_values('dt').iloc[0],'опоздал')
            else: miss.append((n,s,'вход утром'))
names={'night_in':'1_Ночная_вход_%s','night_out':'2_Ночная_выход_%s','day_out':'3_Дневная_выход_%s','day_in':'4_Дневная_вход_%s'}
files=[]
cols=['Name','Date','Time','Day of Week','Person Group','Attendance Check Point']
for k,lst in res.items():
    day=D0 if k in('night_in','day_out') else D1
    df=pd.DataFrame([dict(**{c:r[c] for c in cols},Примечание=note) for r,note in lst]).sort_values(['Name'])
    f=f"{out}/{names[k]%day.strftime('%d-%m-%Y')}.xlsx"
    with pd.ExcelWriter(f) as w:
        df.to_excel(w,'Sheet1',index=False)
        if k=='night_in': 
            b=d[d.Name.isin(badn)].drop(columns=['dt','kind']).copy()
            ws=None
    files.append((f,len(df)))
# bad names sheet in separate file
b=d[d.Name.isin(badn)].drop(columns=['dt','kind']).copy()
def why(n):
    w=n.split()
    if len(w)<3: return 'нет отчества/неполное ФИО'
    return 'слишком короткая часть ФИО'
b['Ошибка в ФИО']=b.Name.map(why)
f=f"{out}/5_Ошибки_в_ФИО.xlsx"
if len(b): b.to_excel(f,index=False)
print(files, len(b), b.Name.nunique())
print(sorted(badn))
print('shifts',pd.Series(shift).value_counts().to_dict())
print('unc',unc)
print('miss',miss)
