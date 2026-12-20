"""Run with python test_app.py. Uses a fresh temporary SQLite file."""
import tempfile,sqlite3,csv,io
import app
from pathlib import Path
with tempfile.TemporaryDirectory() as tmp:
    app.DB=Path(tmp)/'test.db'
    app.initialize()
    app.app.testing=True
    c=app.app.test_client()
    assert c.get('/').status_code==302
    assert c.get('/login').status_code==200
    def post(url,**data):
        with c.session_transaction() as s:data['token']=s['token']
        res=c.post(url,data=data,follow_redirects=True)
        assert res.status_code==200
        return res.text
    assert 'Check your' in post('/login',user='analyst',password='wrong')
    page=post('/login',user='analyst',password='Northline525!')
    assert '$42,192,955' in page and '81.9%' in page and '206' in page
    for path in ['/asset','/asset?id=NL0137','/?view=audit','/?view=settings','/?view=assets','/?dep=Payments&kind=Workstation']:
        assert c.get(path).status_code==200
    def download(query=''):
        return list(csv.DictReader(io.StringIO(c.get('/?csv=1&'+query).text)))
    rows=download()
    assert len(rows)==525 and sum(r['Band']=='Critical' for r in rows)==21
    assert round(sum(float(r['NetALE']) for r in rows),2)==42192954.70
    assert download('sort=loss')[0]['AssetID']=='NL0026'
    assert download('dep=Payments&kind=Workstation')[0]['AssetID']=='NL0137'
    data=(app.ROOT/'data/new_asset.csv').read_bytes()
    def upload(blob):return post('/change/import',file=(io.BytesIO(blob),'sample.csv'))
    assert 'Duplicate' in upload(data+data.splitlines()[1]) and len(download())==525
    assert 'Changes saved' in upload(data) and len(download())==526
    asset=dict(next(csv.DictReader(io.StringIO(data.decode()))))
    asset.update(DueSerial='2025-12-29',Effectiveness='0.4')
    post('/change/edit',**asset)
    updated=download('view=assets&search=DEMO01')[0]
    assert updated['Residual']=='15' and float(updated['NetALE'])==12000
    post('/change/delete',AssetID='DEMO01')
    assert len(download())==525
    assert 'Changes saved' in post('/change/add',**asset)
    assert 'Invalid fields' in post('/change/add',**dict(asset,Likelihood='6'))
    assert 'Changes saved' in post('/change/settings',low=4,medium=9,high=14,appetite=9,review='2026-01-01')
    assert c.post('/change/delete').status_code==400
    assert 'DEMO01' in c.get('/?view=audit').text
    post('/logout')
    assert c.get('/').status_code==302
    db=sqlite3.connect(app.DB)
    assert db.execute('select count(*) from history').fetchone()[0]==6300
    db.close()
print('PASS: login, pages, filters, totals, CSV, rollback, CRUD, validation, policy, audit, logout, history')
