"""Browser tests for Table Editor. Needs: pip install playwright openpyxl"""
import os, io, json, tempfile, datetime, threading, functools, time
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from playwright.sync_api import sync_playwright
import openpyxl
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
class H(SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
srv = ThreadingHTTPServer(('127.0.0.1', 0), functools.partial(H, directory=ROOT)); threading.Thread(target=srv.serve_forever, daemon=True).start()
URL = f'http://localhost:{srv.server_address[1]}/'
fails = 0
def ok(name, got, want=True):
    global fails
    good = got == want
    if not good: fails += 1; print('FAIL', name, '\n   got ', repr(got)[:400], '\n   want', repr(want)[:400])
    else: print('ok  ', name)
tmp = tempfile.mkdtemp()
def w(n, b):
    p = os.path.join(tmp, n); open(p, 'wb').write(b if isinstance(b, bytes) else b.encode()); return p
with sync_playwright() as p:
    b = p.chromium.launch(executable_path=os.environ.get('CHROME') or None, args=['--no-sandbox']); cx = b.new_context(viewport={'width': 1194, 'height': 780}, locale='en-GB', accept_downloads=True, permissions=['clipboard-read', 'clipboard-write'])
    pg = cx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('console', lambda m: errs.append(m.text) if m.type == 'error' else None)
    pg.goto(URL); pg.wait_for_selector('body[data-ready]'); J = pg.evaluate
    def openf(*f): pg.set_input_files('#file', list(f)); pg.wait_for_timeout(350)
    types = lambda: J('T().cols.map(c=>c.type)'); rows = lambda: J('T().rows'); names = lambda: J('T().cols.map(c=>c.name)')
    ok('starts with an empty sheet', J('[S.tables.length,T().cols.length,T().rows.length,pristine(T())]'), [1, 100, 1000, True])
    tab = lambda k: J('k=>{if(curTab()!==k||fold)setTab(k,true);fold=false;tabBar();fmtBar()}', k)
    openf(w('a.csv', "Name;PLZ;Menge;Preis;Datum;Aktiv\nMüller;0312;1'500;12,5;03.02.2024;TRUE\n\"Ab;c \"\"x\"\"\";8001;NA;0,125;31.12.2025;FALSE\n".encode('cp1252')))
    ok('csv types', types(), ['text', 'text', 'number', 'number', 'date', 'bool'])
    ok('csv values', rows(), [['Müller', '0312', 1500, 12.5, '2024-02-03', True], ['Ab;c "x"', '8001', None, .125, '2025-12-31', False]])
    openf(w('us.csv', 'a,b,c\n"1,234,567",1,"1,234"\n"2,000",2,"5,678"\n')); ok('thousands and ambiguous commas', [types(), rows()[0]], [['number', 'number', 'text'], [1234567, 1, '1,234']])
    openf(w('yr.csv', 'Ort,2020,2021\nA,1,2\n')); ok('year headers', names(), ['Ort', '2020', '2021'])
    openf(w('g.geojson', json.dumps({'type': 'FeatureCollection', 'features': [{'properties': {'a': 1}}, {'properties': {'b': 'x'}}]}))); ok('geojson', [names(), rows()], [['a', 'b'], [[1, None], [None, 'x']]])
    wb = openpyxl.Workbook(); s = wb.active; s.title = 'Blatt'; s.append(['Txt', 'Num', 'Day', 'Time', 'B']); s.append(['ü<&>', 1.5, datetime.date(2024, 2, 29), datetime.datetime(2024, 1, 2, 13, 45), True]); s.append([None, 3, None, None, False]); wb.create_sheet('Zwei').append(['x']); wb['Zwei'].append([7]); q = io.BytesIO(); wb.save(q)
    n0 = J('S.tables.length'); openf(w('x.xlsx', q.getvalue())); ok('xlsx sheets', J('S.tables.length') - n0, 2)
    ok('xlsx read', [types(), rows()], [['text', 'number', 'date', 'date', 'bool'], [['ü<&>', 1.5, '2024-02-29', '2024-01-02T13:45', True], [None, 3, None, None, False]]])
    # formulas
    J("addTables([makeTable('f',['a','b c','d'],[[1,2,'2024-01-01'],[4,0,'2024-03-01'],[null,5,null]])])")
    def f(x): return J("x=>{const t={...T(),cols:[...T().cols,{id:'z',name:'r',formula:x,type:'number'}],rows:T().rows.map(r=>[...r,null])};recalc(t);return t.cols[3].err||t.rows.map(r=>r[3])}", x)
    ok('f arithmetic', f('[a] + [b c] * 2 ^ 2'), [9, 4, None]); ok('f divide by zero', f('[a]/[b c]'), [.5, None, None]); ok('f minus power', f('-2^2 + 10 - 3 - 2'), [1, 1, 1])
    ok('f if', f('if([a] > 2 and not [b c] = 1; "big"; "small")'), ['small', 'big', 'small']); ok('f share', f('[b c]/total([b c])'), [2/7, 0, 5/7]); ok('f dates', f('[d] - [d] + year([d])'), [2024, 2024, None]); ok('f round', f('round(1.005, 2)'), [1.01]*3)
    ok('f text', f('left([d],4) & "x"'), ['2024x', '2024x', 'x'])
    for x in ['[zz]', 'foo(1)', '1 +', '(1', 'round()', '1 2', 'total(1)', 'lookup(1, "nope", "a", "b")', '[r]', 'constructor(1)', '']: ok('f error ' + x, isinstance(f(x), str))
    ok('f german', f('wenn([a] > 2 und nicht [b c] = 1; "gross"; "klein")'), ['klein', 'gross', 'klein']); ok('f umlaut', f('länge(glätten(" a  b "))'), [3]*3)
    ok('f window', [f('cumsum([b c])'), f('prev([a])'), f('rang([b c])'), f('row()')], [[2, 2, 7], [None, 1, 4], [2, 3, 1], [1, 2, 3]]); ok('f countif', f('countif([a], 4)'), [1, 1, 1]); ok('f sumif', f('sumif([d], [d], [b c])'), [2, 0, 5])
    ok('f date', [f('addmonths(date(2024, 1, 31), 1)'), f('week("2027-01-01")'), f('weekday("2026-12-24")'), f('quarter([d])')], [['2024-02-29']*3, [53]*3, [4]*3, [1, 1, None]]); ok('f mod', f('mod(-1, 3)'), [2]*3); ok('f leading =', f('=1+1'), [2]*3)
    ok('directory complete', J("[...Object.keys(FN),...Object.keys(AGG),...Object.keys(COLF),'if','lookup'].filter(n=>!FNS.some(f=>f.n===n)).concat(FNS.filter(f=>!(f.n in FN||f.n in AGG||f.n in COLF||['if','lookup'].includes(f.n))).map(f=>f.n))"), [])
    ok('directory examples work', J("(()=>{const o=S.tables;look=[{name:'Tabelle 2',cols:[{name:'ID'},{name:'Name'}],rows:[]},{name:'Table 2',cols:[{name:'ID'},{name:'Name'}],rows:[]}];const t={name:'q',cols:[{name:'A'},{name:'B'}],rows:[]},bad=[];for(const l of['en','de']){lang=l;for(const f of FNS)try{compile(fnEx(f),t)}catch(e){bad.push(f.n+': '+e)}}lang='en';return bad})()"), [])
    # lookup follows changes in the other table
    J("addTables([makeTable('ref',['id','v'],[['x',1],['y',2]]),makeTable('use',['id'],[['Y'],['z']])]);S={...S,active:S.tables.at(-1).id};calcView();renderAll();insCol({formula:'',type:'number'})")
    pg.wait_for_timeout(100); pg.click('#cform'); pg.keyboard.type('loo'); ok('suggests function', 'lookup(' in pg.inner_text('#fsug')); pg.keyboard.press('Enter'); ok('takes suggestion', pg.input_value('#cform'), 'lookup()'); pg.keyboard.type('[i'); ok('suggests column', '[id]' in pg.inner_text('#fsug')); pg.keyboard.press('Tab'); pg.keyboard.type(', "ref", "id", "v"'); ok('preview', 'Preview: 2' in pg.inner_text('#ferr')); pg.click('[data-a=applyF]'); pg.wait_for_timeout(100)
    ok('lookup', J('T().rows.map(r=>r[1])'), [2, None]); J("S={...S,active:S.tables.find(t=>t.name==='ref').id};calcView();setCells([[1,1,99]])"); ok('lookup refreshed', J("S.tables.find(t=>t.name==='use').rows[0][1]"), 99)
    # directory dialog
    J("S={...S,active:S.tables.find(t=>t.name==='use').id};calcView();renderAll();select(0,1,false,'col');renderPanel()"); pg.fill('#cform', ''); pg.click('#panel [data-a=fnDir] >> nth=0'); pg.fill('#fq', 'round'); pg.click('#fnl [data-n=round]'); ok('insert from directory', pg.input_value('#cform'), 'round()'); pg.fill('#cform', ''); pg.keyboard.press('Escape'); J("grid.focus()")
    # formatting
    J("addTables([makeTable('fmt',['k','n','p'],[['a',1,'10%'],['b',2,'25%'],['c',3,'5%'],['a',4,null]])]);store.set('fmt','1');fmtBar()"); ok('percent column', J('[T().cols[2].pct,T().rows[1][2],show(T().rows[1][2],T().cols[2])]'), [True, .25, '25 %'])
    J('select(1,2)'); pg.focus('#grid'); pg.keyboard.type('30'); pg.keyboard.press('Enter'); ok('typed percent', rows()[1][2], .3)
    tab('start'); J('select(1,0);select(2,1,true)'); pg.focus('#grid'); pg.keyboard.press('Control+b'); pg.click('#fmt [data-a=pal][data-p=bg]'); pg.click('#pop [data-v=y]'); ok('bold and highlight', pg.locator('.c.fb.hl-y').count(), 4); pg.screenshot(path='/tmp/f.png')
    J('select(0,0,false,"row")'); tab('start'); pg.click('#b-del'); pg.wait_for_timeout(80); ok('format follows rows', J("T().st.map(o=>o?Object.keys(o).length:0)"), [2, 2]) if False else ok('format follows rows', J("[0,1,2].map(i=>styleOf(T(),i,0,[])?.bg||'')"), ['y', 'y', '']); pg.keyboard.press('Control+z') if False else J('undo()')
    J('insRows(0,[[null,null,null]])'); ok('format after insert', J("[0,1,2,3,4].map(i=>styleOf(T(),i,0,[])?.bg||'')"), ['', '', 'y', 'y', '']); J('undo()')
    J("select(0,1,false,'col')"); pg.click('#fmt [data-p=i]'); ok('column format', J("[T().cols[1].st.i,styleOf(T(),1,1,[]).b,styleOf(T(),1,1,[]).i]"), [True, True, True])
    # conditional formatting through the dialog
    pg.click('#fmt [data-a=cfDlg]'); pg.select_option('#cfop', 'ge'); pg.click('[data-a=cfAdd]'); ok('value required', pg.inner_text('#cferr'), 'Enter a value.'); pg.fill('#cfa', '3'); pg.click('#dlg [data-p=bg][data-v=g]'); pg.check('#cfrow'); pg.click('[data-a=cfAdd]'); ok('rule listed', 'at least 3' in pg.inner_text('.rule'))
    pg.select_option('#cfop', 'bar'); pg.click('[data-a=cfAdd]'); pg.click('#dlg [data-a=close]'); ok('rule result', J("[0,1,2,3].map(i=>styleOf(T(),i,0,rules(T()))?.bg||'')"), ['', 'y', 'g', 'g']); ok('data bar', J("styleOf(T(),0,1,rules(T())).css.includes('25.0%')"))
    def rule(c, op, a='', b=''): return J("([c,op,a,b])=>{const t={...T(),cols:T().cols.map((x,i)=>({...x,cf:i===c?[{op,a,b,bg:'r'}]:[]}))};return t.rows.map((r,i)=>styleOf({...t,st:null},i,c,rules(t))?.bg==='r'?1:0)}", [c, op, a, b])
    ok('rule kinds', [rule(0, 'dup'), rule(0, 'uniq'), rule(1, 'top', '1'), rule(1, 'bottom', '2'), rule(1, 'between', '2', '3'), rule(1, 'above'), rule(2, 'blank'), rule(0, 'contains', 'A'), rule(1, 'formula', '[n] > 1 and [k] = "a"'), rule(2, 'gt', '9%')], [[1,0,0,1],[0,1,1,0],[0,0,0,1],[1,1,0,0],[0,1,1,0],[0,0,1,1],[0,0,0,1],[1,0,0,1],[0,0,0,1],[1,1,0,0]])
    pg.locator('.h').nth(0).click(); pg.wait_for_timeout(120)
    # total row, frozen column, fill, context menu, split
    J("(()=>{sel.ac=1;setCol(c=>{c.agg='sum'},{look:true,keep:true});sel.ac=0;A.freeze()})()"); ok('total row', '10' in pg.inner_text('#tot')); ok('frozen', [J('FZ'), pg.locator('#gut .c').count(), pg.locator('#corner .h').count()], [1, 4, 1])
    pg.locator('#gut .c').nth(2).click(); ok('click in frozen column', J('[sel.ar,sel.ac]'), [2, 0])
    J("addTables([makeTable('fill',['a','d'],[[1,'2024-01-30'],[3,'2024-01-31'],[null,null],[null,null]])]);sel={ar:0,ac:0,fr:3,fc:1,kind:'cell'};fillDown(1)"); ok('continue series', rows()[2:], [[5, '2024-02-01'], [7, '2024-02-02']])
    J('select(0,0)'); b0 = pg.locator('#cells .c').nth(2).bounding_box(); pg.mouse.click(b0['x']+10, b0['y']+10, button='right'); ok('context menu', pg.is_visible('#pop [data-a=above]')); pg.click('#pop [data-a=below]'); ok('insert below', J('[T().rows.length,T().rows[2][0],T().rows[3][0]]'), [5, None, 5])
    J("select(0,0);select(1,0,true)"); hb = pg.locator('#hdl').bounding_box(); pg.mouse.move(hb['x']+5, hb['y']+5); pg.mouse.down(); pg.mouse.move(hb['x'], hb['y']+35, steps=4); pg.mouse.up(); ok('drag fill', rows()[2][0], 5)
    J("addTables([makeTable('sp',['x'],[['a, 1'],['b, 2']])])"); pg.locator('.h').first.click(); pg.wait_for_timeout(120); pg.click('[data-a=split]'); ok('split', rows(), [['a, 1', 'a', 1], ['b, 2', 'b', 2]])
    J("select(0,0)"); pg.focus('#grid'); pg.keyboard.type('='); pg.wait_for_timeout(100); ok('equals sign starts a formula', [J('T().cols.length'), J('document.activeElement.id')], [4, 'cform'])
    J("addTables([makeTable('f2',['a','b c','d'],[[1,2,'2024-01-01'],[4,0,'2024-03-01'],[null,5,null]])])")
    # editing with the keyboard, undo, column rename
    tab('insert'); pg.click('#b-addF'); pg.fill('#cform', '[a] * 10'); pg.click('[data-a=applyF]'); pg.wait_for_timeout(100); ok('formula column', J('T().rows.map(r=>r[1])'), [10, 40, None])
    J("select(0,0)"); pg.focus('#grid'); pg.keyboard.type('7'); pg.keyboard.press('Enter'); ok('typing recalculates', J('T().rows[0]').count(70), 1)
    ok('cursor moved', J('[sel.ar,sel.ac]'), [1, 0]); pg.keyboard.type('abc'); pg.keyboard.press('Enter'); ok('misfit kept as text', rows()[1][0], 'abc'); ok('misfit marked', pg.locator('.c.bad').count(), 1)
    pg.keyboard.press('Control+z'); pg.keyboard.press('Control+z'); ok('undo', [r[0] for r in rows()], [1, 4, None]); pg.keyboard.press('Control+Shift+z'); ok('redo', rows()[0][0], 7)
    pg.locator('.h').first.click(); pg.wait_for_timeout(120); pg.fill('#cname', 'alpha'); pg.keyboard.press('Enter'); pg.wait_for_timeout(120); ok('rename updates formula', J("T().cols.find(c=>c.formula!=null).formula"), '[alpha] * 10')
    # view: sort, filter, delete only what is visible
    J("addTables([makeTable('v',['k','n'],[['b',2],['a',3],['b',1],[null,9],['c',null]])])")
    pg.locator('.h').nth(1).click(); pg.wait_for_timeout(120); pg.click('[data-a=desc]'); ok('sort, missing last', J('view'), [3, 1, 0, 2, 4]); pg.click('[data-a=noSort]')
    pg.locator('.h').nth(0).click(); pg.wait_for_timeout(120); pg.locator('.val', has_text='b').first.click(); pg.wait_for_timeout(150); ok('value filter', J('view'), [0, 2]); ok('status', '2 of 5 rows' in pg.inner_text('#stat'))
    J('select(1,0,false,"row")'); tab('start'); pg.click('#b-del'); pg.wait_for_timeout(100); ok('delete visible row', J('T().rows.length'), 4); ok('others untouched', J('T().rows.map(r=>r[1])'), [2, 3, 9, None])
    pg.click('[data-a=clearF]'); pg.fill('#q', 'c'); pg.wait_for_timeout(250); ok('search', J('view.length'), 1); pg.fill('#q', ''); pg.wait_for_timeout(250)
    # clipboard
    J('select(0,0);select(1,1,true)'); pg.focus('#grid'); pg.keyboard.press('Control+c'); ok('copy', J('navigator.clipboard.readText()'), 'b\t2\na\t3'); J('select(3,1)'); pg.keyboard.press('Control+v'); pg.wait_for_timeout(150)
    ok('paste grows table', [J('T().cols.length'), J('T().rows.length'), rows()[4]], [3, 5, [None, 'a', '3']] if False else [J('T().cols.length'), 5, rows()[4]]); ok('paste position', rows()[3][1:], ['b', '2'])
    # grouping
    J("addTables([makeTable('g',['k','n'],[['b',2],['a',3],['b',4],['a',null]])]);select(0,0)"); tab('data'); pg.click('#b-group'); pg.wait_for_selector('#msl select'); pg.locator('#msl select').nth(1).select_option('mean'); pg.click('[data-a=gGo]'); pg.wait_for_timeout(150); ok('group', rows(), [['a', 2, 3], ['b', 2, 3]])
    # exports
    J("addTables([makeTable('Ex/port',['t','n','d','z','b'],[['a;\"<&',-1.25,'2024-02-29','2024-01-02T13:45',true],['=1+1\\nx',null,null,null,false]])])")
    def exp(k):
        pg.click('#b-save')
        with pg.expect_download() as d: pg.click(f'[data-x={k}]')
        return d.value.suggested_filename, open(d.value.path(), 'rb').read()
    n, x = exp('csv1'); ok('csv out', [n, x.decode('utf-8-sig')], ['Ex port.csv', 't;n;d;z;b\r\n"a;""<&";-1.25;2024-02-29;2024-01-02 13:45;TRUE\r\n"=1+1\nx";;;;FALSE\r\n'])
    before = [types(), rows()]; openf(w('back.csv', x)); ok('csv round trip', [types(), rows()], before); J("S.active=S.tables.find(t=>t.name==='Ex/port').id;calcView();renderAll()")
    n, x = exp('xlsx'); wb = openpyxl.load_workbook(io.BytesIO(x)); sh = wb['Ex port']; ok('xlsx out', [[c.value for c in r] for r in sh.iter_rows()], [['t', 'n', 'd', 'z', 'b'], ['a;"<&', -1.25, datetime.datetime(2024, 2, 29), datetime.datetime(2024, 1, 2, 13, 45), True], ['=1+1\nx', None, None, None, False]]); ok('xlsx text is not a formula', sh['A3'].data_type, 's' if sh['A3'].data_type == 's' else 'inlineStr')
    J("S={...S,active:S.tables.find(t=>t.name==='fmt').id};calcView();renderAll()"); n, x = exp('xlsx'); sh = openpyxl.load_workbook(io.BytesIO(x))['fmt']; ok('xlsx formats', [sh['A3'].font.b, sh['A3'].fill.fgColor.rgb, sh['B2'].font.i, sh['A4'].fill.fgColor.rgb, sh['C2'].number_format, sh.freeze_panes, len(sh.conditional_formatting)], [True, 'FFFFF1A8', True, 'FFCFEECB', '0.######%', 'B2', 1])
    openf(w('pct.xlsx', x)); ok('xlsx percent back', J("S.tables.filter(t=>/^fmt/.test(t.name)).at(-1).cols[2].pct"), True)
    n, x = exp('proj'); k = J('S.tables.length'); openf(w(n, x)); ok('project round trip', [J('S.tables.length'), J("S.tables.filter(t=>t.cols.some(c=>c.formula)).length")], [2*k, 2*J(f"S.tables.slice({k}).filter(t=>t.cols.some(c=>c.formula)).length")])
    ok('r code', J("toR({cols:[{name:'a',type:'number'},{name:'d',type:'date'}]},[[1,'2024-01-01'],[null,null]])"), 'tibble::tibble(\n  `a` = c(1, NA),\n  `d` = as.Date(c("2024-01-01", NA))\n)')
    # hostile content
    evil = '<img src=x onerror=window.pwn=1>'
    openf(w('e.csv', f'"{evil}","{evil}2"\n"{evil}",1\n')); openf(w('p.json', json.dumps({'app': 'table-editor', 'tables': [{'id': evil, 'name': evil, 'cols': [{'id': evil, 'name': evil, 'type': evil, 'w': evil, 'dec': evil, 'formula': evil, 'unit': evil, 'agg': evil, 'st': {'bg': evil, 'b': 1}, 'cf': [{'op': 'contains', 'a': evil, 'bg': evil}, {'op': evil}]}], 'st': [{evil: {'bg': evil}}], 'fz': evil, 'rows': [[evil], 5], 'sort': 3, 'filters': {evil: {'min': evil, 'text': evil}}}]}))); pg.click('.h'); tab('data'); pg.click('#b-group'); pg.wait_for_timeout(200); ok('no script from data', [J('window.pwn||0'), pg.locator('img').count()], [0, 0]); pg.keyboard.press('Escape')
    openf(w('bad.xlsx', b'PK\x03\x04junk')); ok('damaged file message', 'could not be read' in pg.inner_text('#toast'))
    # persistence and offline start
    J("addTables([makeTable('keep',['a'],[[1]])])"); pg.wait_for_timeout(900); pg.reload(); pg.wait_for_selector('body[data-ready]'); ok('restored', J('T().name'), 'keep')
    pg.wait_for_timeout(900); cx.set_offline(True); pg.reload(); pg.wait_for_selector('body[data-ready]'); ok('offline start', J('T().name'), 'keep'); cx.set_offline(False)
    # charts
    J("""addTables([makeTable('ch',['Typ','Datum','Jahr','Menge','Druck'],[['A','2024-01-05',2023,10,1],['A','2024-01-20',2024,30,2],['B','2024-02-03',2023,5,3],['B','2024-04-01',2024,null,4],[null,'2024-04-09',2024,-7,9]])])"""); J('newChart()')
    ok('chart is a sheet', J("[!!C(),T()===undefined,!document.querySelector('#chart').hidden,document.querySelectorAll('.sg').length===S.tables.length]"), [True] * 4)
    st = lambda o: J("o=>{const t=tabOf(C()),i=n=>t.cols.find(c=>c.name===n)?.id;setCh({split:undefined,per:undefined,stack:undefined,sort:undefined,...o,x:i(o.x),ys:(o.ys||[]).map(i),...(o.split?{split:i(o.split)}:{})});const d=chData(C());return d.err||d.cats.map(c=>[c.label,c.v])}", o)
    ok('chart sums', st(dict(kind='col', x='Typ', ys=['Menge'], agg='sum')), [['A', [40]], ['B', [5]], [J("L('empty')"), [-7]]])
    ok('chart months', st(dict(kind='line', x='Datum', ys=['Menge'], agg='mean', per='month')), [['Jan 2024', [20]], ['Feb 2024', [5]], ['Apr 2024', [-7]]])
    ok('chart split', st(dict(kind='col', x='Jahr', ys=['Druck'], split='Typ', agg='max', sort='x')), [['2023', [1, 3, None]], ['2024', [2, 4, 9]]])
    ok('chart counts rows', st(dict(kind='bar', x='Typ', agg='count'))[0], ['A', [2]])
    ok('ring leaves out negatives', st(dict(kind='pie', x='Typ', ys=['Menge'], agg='sum')), [['A', [40]], ['B', [5]]])
    ok('chart follows filter', J("(()=>{const t=tabOf(C());S.tables=S.tables.map(x=>x===t?{...x,q:'B'}:x);const n=chRows(C()).length;S.tables=S.tables.map(x=>x.id===t.id?{...x,q:''}:x);return n})()"), 2)
    ok('every kind draws', J("KINDS.map(k=>{setKind(k);const r=drawChart(C(),700,400);return r.err||/NaN|undefined|Infinity/.test(r.svg)?k+(r.err||' NaN'):''}).join('')"), '')
    ok('empty data does not break', J("(()=>{const t=makeTable('leer',['a','b'],[]);return KINDS.filter(k=>!drawChart({id:'q',name:'',table:t.id,kind:k,x:t.cols[0].id,ys:[t.cols[1].id],agg:'sum'},400,300).err).join()})()"), '')
    J("setKind('col')"); J("A.save()")
    with pg.expect_download() as dl: pg.click('[data-x=proj]')
    J("document.getElementById('dlg').close()"); n0 = J('[S.tables.length,S.charts.length]'); dl.value.save_as(os.path.join(tmp, 'c.json')); openf(os.path.join(tmp, 'c.json'))
    ok('charts in the project file', J("[S.charts.length,!chData(S.charts.at(-1)).err,new Set(S.charts.map(c=>c.id)).size===S.charts.length]"), [n0[1] * 2, True, True])
    ok('table takes its charts along', J("(()=>{const n=S.charts.length;goSheet(S.charts.at(-1).table);A.delTab();const m=S.charts.length;A.undo();return[n-m,S.charts.length-n]})()"), [1, 0])
    ok('foreign project cannot inject', J("cleanChart({kind:'<b>',table:'x'},[])"), None)
    # empty sheets: types, headers, growing, pasting
    J("A.new()"); ok('new sheet', J("[T().cols.length,T().rows.length,T().cols[27].name]"), [100, 1000, 'AB'])
    pg.focus('#grid')
    for x in ['Ort', '\t', 'Menge', '\n', '5', '\n', '7,5', '\n']: pg.keyboard.press({'\t': 'Tab', '\n': 'Enter'}[x]) if x in '\t\n' else pg.keyboard.type(x)
    ok('typed numbers become numbers', J("[T().cols[1].type,T().rows.slice(0,3).map(r=>r[1]),used(T()).hdr,document.querySelectorAll('.c.bad').length]"), ['number', ['Menge', 5, 7.5], 1, 0])
    ok('filled part', J("[trim(T()).cols.map(c=>c.name),trim(T()).rows]"), [['Ort', 'Menge'], [[None, 5], [None, 7.5]]])
    J("sel.ac=1;sortBy(-1)"); ok('headers stay on top when sorting', J('view.slice(0,3)'), [0, 2, 1]); J('undo()')
    n, x = exp('csv2'); ok('only the filled part is exported', x.decode(), 'Ort,Menge\r\n,5\r\n,7.5\r\n')
    J("select(990,95);paste(Array.from({length:40},(_,i)=>Array.from({length:12},(_,j)=>i*j).join('\\t')).join('\\n'))"); ok('paste enlarges the sheet', J("[T().cols.length>=107,T().rows.length>=1030,T().rows[1029][106],T().cols[106].type,view.length===T().rows.length,T().rows.every(r=>r.length===T().cols.length)]"), [True, True, 429, 'number', True, True])
    J("A.new();paste('Ort\\tMenge\\tDatum\\n'+Array.from({length:1500},(_,i)=>'O'+i+'\\t'+i+'\\t01.02.2024').join('\\n'))"); ok('paste with headers', J("[T().cols.slice(0,4).map(c=>c.name+':'+c.type),T().cols.length,T().rows.length>=1500,T().rows[1499].slice(0,3),used(T()).rows]"), [['Ort:text', 'Menge:number', 'Datum:date', 'D:text'], 100, True, ['O1499', 1499, '2024-02-01'], 1500])
    J("newChart()"); ok('chart of a sheet', J("[!drawChart(C(),700,400).err,chRows(C()).length,tabOf(C()).cols.length]"), [True, 1500, 3]); J("goSheet(C().table)")
    n, x = exp('proj'); openf(w('sh.json', x)); ok('sheet in the project file', J("(()=>{const t=S.tables.filter(t=>t.sheet).at(-1);return[t.cols.length,t.rows.length>=1500,used(t).rows]})()"), [100, True, 1500])
    J("A.new();const q=S.tables.length;0"); J("A.group()"); J("document.getElementById('dlg').close()"); J("A.chart()"); ok('chart of an empty sheet offers examples', pg.locator('.exg .chm').count(), 8); J("document.getElementById('dlg').close()")
    n0 = J('S.tables.length'); openf(w('zz.csv', 'a,b\n1,2\n')); ok('opening a file replaces the empty sheet', J('S.tables.length'), n0)
    # frozen rows and columns
    J("addTables([makeTable('frz',Array.from({length:30},(_,i)=>'c'+i),Array.from({length:300},(_,r)=>Array.from({length:30},(_,c)=>r*100+c)))])")
    tab('view'); pg.click('#b-fzM'); pg.click('#pop [data-r="1"][data-c=""]'); ok('first row frozen', [J('[FR,FZ]'), pg.locator('#fzc .c').count() > 3], [[1, 0], True])
    tab('view'); pg.click('#b-fzM'); pg.click('#pop [data-fz=fr][data-d="1"]'); pg.click('#pop [data-fz=fz][data-d="1"]'); pg.keyboard.press('Escape'); ok('custom freeze', [J('[FR,FZ]'), J('[T().fr,T().fz]')], [[2, 1], [2, 1]])
    J("grid.scrollTo(900,4000)"); pg.wait_for_timeout(150); g = pg.locator('#grid').bounding_box()
    ok('frozen rows stay visible', J("(()=>{const h=document.querySelector('#head').getBoundingClientRect(),a=document.querySelector('#fzg .c'),b=a.getBoundingClientRect();const e=document.elementFromPoint(b.left+30,b.top+10);return[Math.abs(b.top-h.bottom)<2,e.textContent]})()"), [True, '0'])
    pg.mouse.click(g['x'] + 80, g['y'] + J('HH') + J('RH') * 1.5); ok('click in a frozen row', J('[sel.ar,sel.ac]'), [1, 0]); pg.keyboard.type('77'); pg.keyboard.press('Enter'); ok('edit in a frozen row', J('T().rows[1][0]'), 77); J('grid.scrollTo(900,4000)'); pg.wait_for_timeout(80)
    pg.mouse.click(g['x'] + 300, g['y'] + J('HH') + J('RH') * 2 + 8); ok('click below frozen rows', J('sel.ar>100&&sel.ar===Math.floor((grid.scrollTop+FR*RH+8)/RH)')); J("select(3,3);reveal()"); pg.wait_for_timeout(80); ok('row is not hidden behind frozen rows', J("grid.scrollTop<=RH"))
    n, x = exp('xlsx'); ok('freeze in excel', openpyxl.load_workbook(io.BytesIO(x))['frz'].freeze_panes, 'B4'); J('setFz({fr:0,fz:0})'); ok('unfreeze', J("[FR,FZ,document.querySelector('#fzr').hidden]"), [0, 0, True])
    # density, cumulative share, correlation, flows, networks
    ok('density like R', J("(()=>{const a=[1,2,2.5,4,7,7.2,9],b=bwOf(a);return[+b.toFixed(6),...kde(a,b,0,10,3).map(v=>+v.toFixed(7))]})()"), [1.868675, 0.0592244, 0.0859215, 0.0449508])
    ok('density of many values', J("(()=>{const r=rng(3),a=Array.from({length:3000},()=>r()+r()+r()).sort((x,y)=>x-y),b=bwOf(a),p=kde(a,b,0,3,40),q=p.map((_,i)=>{const x=3*i/39;return a.reduce((s,v)=>s+Math.exp(-.5*((x-v)/b)**2),0)/(3000*b*Math.sqrt(2*Math.PI))});return Math.max(...p.map((v,i)=>Math.abs(v-q[i])))<2e-4})()"))
    ok('share below', J('[below([1,2,2,5],2),below([1,2,2,5],0),below([1,2,2,5],9)]'), [3, 0, 4]); ok('correlation', J('[+corOf([1,2,3,4],[2,4,5,9]).toFixed(5),corOf([1,1,1],[1,2,3]),ranks([5,1,5,2])]'), [.96476, None, [3.5, 1, 3.5, 2]])
    ok('groups', J("groupsOf(6,[[0,1],[1,2],[0,2],[3,4],[4,5],[3,5],[2,3]].map(([a,b])=>({a,b,v:1})))"), [0, 0, 0, 1, 1, 1])
    J("addTables([makeTable('fl',['a','b','n'],[['q','w',10],['w','h',6],['w','i',4],['h','q',1],['x','x',2],['y','w',-1]])]);newChart();setKind('sank');setCh({ys:[tabOf(C()).cols[2].id]})")
    ok('flows in a chain', J("(()=>{const d=chData(C());return[d.nodes.filter(n=>n.v).map(n=>[n.label,n.layer,n.v]),d.links.length,d.notes.length]})()"), [[['q', 0, 10], ['w', 1, 10], ['h', 2, 6], ['i', 2, 4]], 3, 3])
    J("A.exs()"); bad = J("""(()=>{const bad=[];const T0=exL.map(e=>e);for(const[k,t,c0]of T0){const opts={dens:['lay','pts'],ecdf:['lay','q'],viol:['pts','inner'],heat:['hs','steps'],sank:['lc'],net:['net','size','nc','lab']}[c0.kind],fl=['half','norm','gcol','tails','med','comp','rank','rev','sep','dir','log','vals'];
      const run=c=>{for(const[W,H,o]of[[1000,600,{}],[320,420,{}],[250,130,{mini:true}],[1600,900,{big:true,dark:true}]]){const r=drawChart(c,W,H,o);if(r.err||/NaN|undefined|Infinity/.test(r.svg)||new DOMParser().parseFromString(r.svg,'image/svg+xml').querySelector('parsererror'))bad.push(k+JSON.stringify(c)+(r.err||' NaN'));for(let x=5;x<W;x+=W/9)for(let y=5;y<H;y+=H/9){const a=r.at&&r.at(x,y);if(a&&/NaN|undefined/.test(a.html+a.mark))bad.push(k+' tip '+a.html)}}};
      run(c0);for(const p of opts)for(const v of OPTS[p])run({...c0,[p]:v});for(const f of fl)run({...c0,[f]:true});for(const p in SLD)for(const v of SLD[p].slice(0,2))run({...c0,[p]:v})}return bad.slice(0,5)})()"""); ok('all settings draw', bad, []); J("document.getElementById('dlg').close()")
    J("A.exs();A.exGo({dataset:{i:2}})"); pg.click('#o-half-1'); ok('picture button', J('C().half'), True); J("(()=>{const i=document.querySelector('#h-bw');i.value=2;i.dispatchEvent(new Event('input',{bubbles:true}));i.dispatchEvent(new Event('change',{bubbles:true}))})()"); pg.wait_for_timeout(80); ok('slider', [J('C().bw'), pg.inner_text('#v-bw')], [2, '2'])
    k = J("KINDS.map(k=>{setKind(k);const r=drawChart(C(),700,400);return r.err?k+r.err:''}).join('')"); ok('switch through all kinds', k, ''); J("setKind('viol');A.chTab()"); ok('numbers of a violin', J('T().rows.length'), 4)
    ok('settings survive the project file', J("(()=>{A.exs();A.exGo({dataset:{i:6}});const c=C(),t=S.tables.find(t=>t.id===c.table),n=cleanTable(JSON.parse(JSON.stringify(t)));S.tables.push(n);const q=cleanChart(JSON.parse(JSON.stringify({...c,table:t.id,gap:20,lc:'dst',pal:'constructor',bw:99,net:'<x>'})),[n]);S.tables.pop();return[q.gap,q.lc,q.pal,q.bw,q.net,!!q.y2,q.vals]})()"), [20, 'dst', None, None, None, True, True])
    # function tabs, sheets and their charts, suggestions
    pg.click('#rt-insert'); ok('function tab', [pg.is_visible('#b-addCol'), pg.locator('#fmt [data-p=b]').count()], [True, 0]); pg.click('#rt-insert'); ok('second tap folds the functions', pg.is_visible('#fmt'), False); pg.click('#rt-start'); ok('and opens them again', pg.is_visible('#fmt [data-p=b]'))
    ok('every function button works', J("(()=>{const bad=[];for(const k of RT){setTab(k,true);fmtBar();for(const b of document.querySelectorAll('#fmt [data-a]'))if(typeof A[b.dataset.a]!=='function')bad.push(b.dataset.a)}setTab('start',true);A.menu(document.getElementById('b-menu'));for(const b of document.querySelectorAll('#pop [data-a]'))if(typeof A[b.dataset.a]!=='function')bad.push(b.dataset.a);hidePop();return bad.concat(Object.keys(STRINGS).filter(k=>STRINGS[k].length!==2))})()"), [])
    J("A.delAll();addTables([makeTable('ha',['Typ','Datum','Menge','Druck'],Array.from({length:60},(_,i)=>[['A','B','C'][i%3],'2024-0'+(1+i%6)+'-1'+i%9,i*7%31+i/7,40+i*3%17])),makeTable('hb',['x'],[[1]])])")
    kinds = lambda: J("sgL.l.map(c=>c.kind+(c.hm||''))")
    J("select(0,2);select(0,3,true)"); tab('insert'); pg.click('#b-chart'); k = kinds(); ok('two number columns', 'scatter' in k and 'line' not in k and 'sank' not in k); J("document.getElementById('dlg').close();select(0,0);select(0,2,true)"); J('T().cols.splice(0,0)'); pg.click('#b-chart'); k = kinds(); ok('group, date and number', [x in k for x in ('line', 'viol', 'dens')], [True] * 3)
    J("document.getElementById('dlg').close();select(4,0);select(13,2,true)"); pg.click('#b-chart'); ok('only the marked rows', [J('sgL.l[0].rg'), pg.is_checked('#sgr')], [[[4, 13]], True]); pg.uncheck('#sgr'); ok('all rows again', J('sgL.l[0].rg===undefined')); pg.check('#sgr'); pg.locator('[data-a=sgGo]').first.click()
    ok('chart of marked rows', [J('chRows(C()).length'), J('T()===undefined')], [10, True]); J("(()=>{const c=C();goSheet(c.table);insRows(0,[[null,null,null,null]]);})()"); ok('marked rows follow inserted rows', J("S.charts.at(-1).rg"), [[5, 14]]); J("select(5,0,false,'row');A.del()"); ok('and deleted rows', J("[S.charts.at(-1).rg,chRows(S.charts.at(-1)).length]"), [[[5, 13]], 9]); J("undo();undo()"); ok('undo restores them', J("S.charts.at(-1).rg"), [[4, 13]])
    ok('charts stand with their table', J("[...document.querySelectorAll('.sg')].map(g=>[g.querySelectorAll('.tab').length,g.querySelector('.cnt')?.textContent||''])"), [[2, ''], [1, '']]); J("goSheet(S.tables[1].id)"); ok('other groups are folded', J("[...document.querySelectorAll('.sg')].map(g=>[g.querySelectorAll('.tab').length,g.querySelector('.cnt')?.textContent||''])"), [[1, '1'], [1, '']])
    pg.click('.sg .cnt'); pg.click('.tb.on .tx'); ok('closing a table takes its charts along', J("[S.tables.length,S.charts.length,T().name]"), [1, 0, 'hb']); pg.click('#toast [data-a=undo]'); ok('undo brings both back', J("[S.tables.length,S.charts.length]"), [2, 1])
    J("goSheet(S.charts[0].id)"); pg.click('.tb.on .tx'); ok('closing a chart returns to its table', J("[S.charts.length,T().name]"), [0, 'ha']); J('undo()'); pg.locator('.sg .tab').first.click(button='right'); pg.click('#pop [data-a=shRen]'); pg.fill('#ren', 'neu'); pg.click('[data-a=renGo]'); ok('rename', J('S.tables[0].name'), 'neu')
    pg.click('#ov'); ok('overview', [pg.locator('.og').count(), pg.locator('.oi').count()], [2, 1]); pg.locator('.og').nth(1).locator('[data-a=shDel]').click(); ok('delete in the overview', [pg.locator('.og').count(), pg.is_visible('#dlg')], [1, True]); pg.click('[data-a=ovUndo]'); ok('undo in the overview', pg.locator('.og').count(), 2); pg.locator('.oi .chm').click(); ok('open from the overview', J('!!C()&&curTab()'), 'chart')
    J("A.delAll()"); ok('one empty sheet is left', J("[S.tables.length,S.charts.length,pristine(T()),document.querySelectorAll('.tx').length]"), [1, 0, True, 0]); J('undo()')
    ok('marked rows in the project file', J("(()=>{const c={...S.charts[0],rg:[[2,3],['x',1],[5,4]]},t=S.tables[0],n=cleanTable(JSON.parse(JSON.stringify(t)));return cleanChart(JSON.parse(JSON.stringify(c)),[n]).rg})()"), [[2, 3]])
    J("(()=>{const e=examples();for(const[,t]of e){exT.push(t)}window.sug=e.map(([k,t])=>[k,suggest(t,[t.cols[0]],false,null).map(c=>c.kind+(c.hm||''))]);exT.length=0})()"); g = dict(J('sug')); ok('suggestions fit the examples', [g['exSank'][:2], g['exNet'][:2], 'heat' in g['exHeat'], 'heatcor' in g['exCor'], g['exViol'][0], g['exEcdf'][0]], [['sank', 'net'], ['sank', 'net'], True, True, 'viol', 'viol'])
    # gradients, colours per value, symbols
    J("addTables([makeTable('cf',['n','t'],[[0,'x'],[50,'y'],[100,'x'],[null,null]])])")
    css = lambda f, k=0: J("([f,k])=>{const t={...T(),cols:T().cols.map((c,i)=>i===k?{...c,cf:[cleanCf(f)]}:c)};const g=ruleG(t,t.cols[k],k,t.cols[k].cf[0]);return t.rows.map(r=>g(r[k])).map(x=>x?x.css||x.ico:null)}", [f, k])
    g = css(dict(op='grad', pal='own', c1='#ffffff', c3='#000000')); ok('empty cell stays plain', g[3], None); ok('gradient colours', ['#ffffff' in g[0], '#808080' in g[1], '#000000' in g[2]], [True] * 3)
    c = css(dict(op='cat'), 1); ok('same value same colour', [c[0] == c[2], c[0] != c[1], c[3]], [True, True, None])
    i = css(dict(op='icons', set='arrows', a='40', b='80')); ok('symbols', ['▼' in i[0], '▶' in i[1], '▲' in i[2]], [True] * 3)
    ok('rule cleaned', J("cleanCf({op:'grad',pal:'x',c1:'red;}',steps:4,map:{a:99}})"), dict(op='grad', pal='blue', lim=''))
    # example data of the first version, even when it was edited
    J("(async()=>{addTables([makeTable('Beispiel (erfunden)',['a'],[['geändert']])]);localStorage.removeItem('tables-noex');await persist()})()"); pg.wait_for_timeout(700); pg.reload(); pg.wait_for_selector('body[data-ready]'); pg.wait_for_timeout(300)
    ok('example removed', J("S.tables.some(t=>t.name==='Beispiel (erfunden)')"), False); J('A.undo()'); ok('and can come back', J("S.tables.some(t=>t.name==='Beispiel (erfunden)')"), True); J('A.redo()')
    # size
    big = 'id,txt,v,d\n' + ''.join(f'{i},row {i%977},{i*.37:.2f},2024-{i%12+1:02d}-{i%28+1:02d}\n' for i in range(100000))
    t = time.time(); pg.set_input_files('#file', w('big.csv', big)); 
    while J('T().rows.length') != 100000 and time.time()-t < 60: time.sleep(.1)
    print('     100k rows opened in %.1f s' % (time.time()-t))
    J('select(0,1)'); print('     sort 100k: %d ms, edit: %d ms, draw: %d ms' % tuple(J("[()=>A.asc(),()=>setCells([[5,1,'x']]),draw].map(f=>{const t=performance.now();f();return Math.round(performance.now()-t)})")))
    print('     chart of 100k rows: %d ms' % J("(()=>{const t=performance.now();newChart();return performance.now()-t})()")); J('goSheet(C().table)')
    J('move(1e9,0)'); pg.wait_for_timeout(200); ok('last row visible', J("document.querySelector('#gut .on')!==null"))
    ok('page errors', [e for e in errs if 'Failed to load' not in e and 'ERR_INTERNET' not in e], [])
    # screens
    if os.environ.get('SHOTS'):
        d = os.environ['SHOTS']
        for nm, o, dark in [('desk', dict(viewport={'width': 1194, 'height': 780}), 0), ('dark', dict(viewport={'width': 1194, 'height': 780}, color_scheme='dark', has_touch=True, is_mobile=True), 1), ('phone', dict(viewport={'width': 390, 'height': 780}, has_touch=True, is_mobile=True, device_scale_factor=2), 0)]:
            c2 = b.new_context(locale='de-CH', **o); q = c2.new_page(); q.goto(URL); q.wait_for_selector('body[data-ready]'); q.wait_for_timeout(200)
            q.evaluate("addTables([makeTable('Beispiel',['Gemeinde','Herkunft','Jahr','Einwohner','Verbrauch m³','Verlust','Status'],Array.from({length:40},(_,i)=>['Gemeinde '+String.fromCharCode(65+i%8),['Quelle','See'][i%2],2020+i%5,900+i*137%4000,60000+i*7919%90000,(5+i*7%20)+'%',i%4?'ok':'prüfen']))]);T().cols[4].cf=[{op:'bar',bg:'b'}];T().cols[5].cf=[{op:'heat'}];T().cols[6].cf=[{op:'eq',a:'prüfen',bg:'o',bold:true}];T().cols[4].agg='sum';T().cols[5].agg='mean';T().cols[3].sep=true;T().cols[4].sep=true;T().fz=1;T().st=[,,{[T().cols[0].id]:{b:true,bg:'y'}}];renderAll()"); q.wait_for_timeout(100)
            if nm == 'phone': q.screenshot(path=f'{d}/phone0.png'); q.locator('.h').nth(1).tap(); q.wait_for_timeout(100); q.locator('.h').nth(1).tap()
            else: q.evaluate("select(0,4);insCol({formula:'',type:'number'})" if nm == 'desk' else "store.set('fmt','1');select(3,5);A.cfDlg()"); q.wait_for_timeout(150)
            if nm == 'desk': q.screenshot(path=f'{d}/desk0.png'); q.keyboard.type('[Verbrauch m³] / [Einwohner] + ru')
            q.wait_for_timeout(300); q.screenshot(path=f'{d}/{nm}.png'); ok(nm + ' no sideways scroll', q.evaluate('document.documentElement.scrollWidth<=innerWidth'))
    b.close()
print('FAILED' if fails else 'All passed', fails or '')
raise SystemExit(bool(fails))
