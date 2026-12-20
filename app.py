"""Northline — single-user, loopback-only portfolio demo."""
import csv, io, math, os, re, secrets, sqlite3
from datetime import date, timedelta
from pathlib import Path
from flask import Flask, request, session, redirect, render_template, g, flash, abort, Response
from werkzeug.security import generate_password_hash, check_password_hash

ROOT=Path(__file__).resolve().parent
app=Flask(__name__)
app.config.update(SECRET_KEY=secrets.token_bytes(32),MAX_CONTENT_LENGTH=2_000_000,
                  SESSION_COOKIE_SAMESITE='Strict',TRUSTED_HOSTS=[
    'localhost',
    '127.0.0.1',
    'cyberquant-cybersecurity-risk.onrender.com'
])
DB=ROOT/'portfolio.db'
classes=['ATM','Bank server','Customer database','Firewall','Cloud instance','Payment gateway','Workstation']
deps=['Retail','Treasury','Payments','Technology','Operations','Corporate']
bands=['Low','Medium','High','Critical']
controls=dict(zip(classes,['ATM monitoring · A.7.4 / DE.CM','Patch review · A.8.8 / ID.RA','Encryption · A.8.24 / PR.DS','Segmentation · A.8.20 / PR.IR','Cloud baseline · A.8.9 / PR.PS','Payment logs · A.8.15 / DE.CM','Endpoint defense · A.8.7 / PR.PS']))
fields='AssetID Class Department Owner ValueUSD Likelihood Impact Effectiveness Exposure ARO DueSerial Progress Evidence'.split()
epoch=date(1899,12,30)
def initialize():
    if DB.exists(): return
    c=sqlite3.connect(DB)
    c.executescript("""CREATE TABLE assets(AssetID TEXT PRIMARY KEY COLLATE NOCASE,Class,Department,Owner,ValueUSD REAL,Likelihood INTEGER,Impact INTEGER,Effectiveness REAL,Exposure REAL,ARO REAL,DueSerial INTEGER,Progress REAL,Evidence);
    CREATE TABLE history(month INTEGER,asset,department,class,l,i,e,score INTEGER,PRIMARY KEY(month,asset));
    CREATE TABLE settings(low,medium,high,appetite,review);
    INSERT INTO settings VALUES(5,10,15,10,'2025-12-31');
    CREATE TABLE audit(id INTEGER PRIMARY KEY,stamp DEFAULT CURRENT_TIMESTAMP,event,detail);
    CREATE TABLE account(password);""")
    with c:
        for name,size in [('assets',13),('history',8)]:
            with open(ROOT/'data'/(name+'.csv')) as f:
                rows=csv.reader(f);next(rows)
                c.executemany('INSERT INTO '+name+' VALUES('+','.join('?'*size)+')',rows)
        c.execute('INSERT INTO account VALUES(?)',(generate_password_hash('Northline525!'),))
    c.close()
initialize()

@app.before_request
def guard():
    g.db=sqlite3.connect(DB)
    g.db.row_factory=sqlite3.Row
    session.setdefault('token',secrets.token_hex(24))
    if request.method=='POST' and request.form.get('token')!=session['token']: abort(400)
    if request.endpoint not in ('login','static') and not session.get('user'):return redirect('/login')

@app.teardown_request
def close(error):
    if 'db' in g:g.db.close()

def log(action,detail):
    g.db.execute('INSERT INTO audit(event,detail) VALUES(?,?)',(action,detail))

@app.route('/login',methods=['GET','POST'])
def login():
    if request.method=='POST':
        pw=g.db.execute('SELECT password FROM account').fetchone()[0]
        if request.form.get('user')=='analyst' and check_password_hash(pw,request.form.get('password','')):
            session.update(user='analyst',token=secrets.token_hex(24))
            with g.db:log('Login','analyst')
            return redirect('/')
        flash('Check your username and password.')
    return render_template('login.html')

@app.post('/logout')
def logout():
    session.clear()
    return redirect('/login')

def validate(obj):
    v=[str(obj[k]).strip() for k in fields]
    if not re.fullmatch('[A-Za-z][A-Za-z0-9_-]{0,24}',v[0]) or not re.fullmatch('[A-Za-z][A-Za-z0-9 ._-]{0,59}',v[3]):raise ValueError
    if v[1] not in classes or v[2] not in deps or v[12] not in ('Pass','Gap'):raise ValueError
    for i,lo,hi in [(4,1,1e9),(5,1,5),(6,1,5),(7,0,1),(8,0,1),(9,0,100),(10,36526,73050),(11,0,1)]:
        v[i]=(int if i in (5,6,10) else float)(v[i])
        if not lo<=v[i]<=hi:raise ValueError
    return v

@app.post('/change/<action>')
def change(action):
    try:
        with g.db:
            if action=='settings':
                a,b,c,d=[int(request.form[k]) for k in ('low','medium','high','appetite')]
                day=date.fromisoformat(request.form['review'])
                if not 1<=a<b<c<25 or not 1<=d<=25:raise ValueError
                g.db.execute('UPDATE settings SET low=?,medium=?,high=?,appetite=?,review=?',(a,b,c,d,day.isoformat()))
                log('Settings',f'{a} / {b} / {c}, appetite {d}, review {day}')
            elif action=='delete':
                key=request.form['AssetID']
                if not g.db.execute('DELETE FROM assets WHERE AssetID=?',(key,)).rowcount:raise ValueError
                log('Delete',key)
            elif action in ('add','edit','import'):
                if action=='import':
                    rows=csv.DictReader(io.StringIO(request.files['file'].read().decode('utf-8-sig')))
                    if rows.fieldnames!=fields:raise ValueError
                else:
                    obj=request.form.to_dict()
                    obj['DueSerial']=(date.fromisoformat(obj['DueSerial'])-epoch).days
                    rows=[obj]
                count=0
                for obj in rows:
                    if None in obj or None in obj.values():raise ValueError
                    v=validate(obj)
                    if action=='edit':
                        if not g.db.execute('UPDATE assets SET '+','.join(k+'=?' for k in fields[1:])+' WHERE AssetID=?',v[1:]+v[:1]).rowcount:raise ValueError
                    else:g.db.execute('INSERT INTO assets VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',v)
                    log(action.title(),v[0]);count+=1
                if not count:raise ValueError
            else:abort(404)
        flash('Changes saved.')
    except sqlite3.IntegrityError:flash('Duplicate asset ID. No changes saved.')
    except (ValueError,KeyError,csv.Error,OverflowError):flash('Invalid fields or CSV format. No changes saved.')
    return redirect('/?view='+('settings' if action=='settings' else 'assets'))

def assess(r,s):
    raw=r['Likelihood']*r['Impact']
    score=max(1,math.ceil(round(raw*(1-r['Effectiveness']),8)))
    sle=r['ValueUSD']*r['Exposure']
    gross=sle*r['ARO']
    due=epoch+timedelta(days=r['DueSerial'])
    state='Closed' if r['Progress']==1 else 'Overdue' if due<date.fromisoformat(s['review']) else 'Open'
    return dict(r,Inherent=raw,Residual=score,Band=bands[sum(score>s[k] for k in ['low','medium','high'])],
                Reduction=1-score/raw,SLE=sle,GrossALE=gross,NetALE=gross*(1-r['Effectiveness']),
                Due=due.isoformat(),Status=state,Control=controls[r['Class']],Above=score>s['appetite'])

@app.get('/asset')
def editor():
    key=request.args.get('id')
    row=g.db.execute('SELECT * FROM assets WHERE AssetID=?',(key,)).fetchone() if key else None
    if key and not row:abort(404)
    data=dict(row) if row else {}
    if row:data['DueSerial']=(epoch+timedelta(days=row['DueSerial'])).isoformat()
    return render_template('edit.html',data=data,fields=fields,options={'Class':classes,'Department':deps,'Evidence':['Pass','Gap']})

@app.get('/')
def home():
    q=request.args
    view=q.get('view','dashboard')
    s=g.db.execute('SELECT * FROM settings').fetchone()
    dep,kind=q.get('dep',''),q.get('kind','')
    rows=[assess(r,s) for r in g.db.execute('SELECT * FROM assets ORDER BY rowid') if (not dep or dep==r['Department']) and (not kind or kind==r['Class'])]
    if view=='assets':
        rows=[r for r in rows if q.get('search','').lower() in ' '.join(str(r[k]) for k in fields[:4]).lower() and q.get('state','') in ('',r['Band'],r['Status'],r['Evidence'])]
    rows.sort(key=lambda r:r['NetALE'] if q.get('sort')=='loss' else r['Residual'],reverse=True)
    if 'csv' in q:
        out=io.StringIO()
        if rows:
            writer=csv.DictWriter(out,fieldnames=list(rows[0]));writer.writeheader();writer.writerows(rows)
        else:out.write(','.join(fields))
        return Response(out.getvalue(),mimetype='text/csv',headers={'Content-Disposition':'attachment; filename=Northline.csv'})
    trend=dict(g.db.execute("SELECT month,avg(score) FROM history WHERE (?='' OR department=?) AND (?='' OR class=?) GROUP BY month ORDER BY month",(dep,dep,kind,kind)))
    return render_template('index.html',rows=rows,s=s,trend=trend,view=view,q=q,dep=dep,kind=kind,deps=deps,classes=classes,bands=bands,
        audit=g.db.execute('SELECT * FROM audit ORDER BY id DESC LIMIT 200').fetchall(),controls=controls)

if __name__=='__main__':
    app.run(host='127.0.0.1',port=5000,debug=False)
