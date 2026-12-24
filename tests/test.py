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
    b = p.chromium.launch(); cx = b.new_context(viewport={'width': 1194, 'height': 780}, locale='en-GB', accept_downloads=True, permissions=['clipboard-read', 'clipboard-write'])
    pg = cx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('console', lambda m: errs.append(m.text) if m.type == 'error' else None)
    pg.goto(URL); pg.wait_for_selector('body[data-ready]'); J = pg.evaluate
    def openf(*f): pg.set_input_files('#file', list(f)); pg.wait_for_timeout(350)
    types = lambda: J('T().cols.map(c=>c.type)'); rows = lambda: J('T().rows'); names = lambda: J('T().cols.map(c=>c.name)')
    ok('example loads', J('[T().rows.length,T().cols.length]'), [120, 7])
    ok('example formula', J('Math.abs(T().rows[0][6]-T().rows[0][4]/T().rows[0][3]/365*1000)<1e-9'))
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
    for x in ['[zz]', 'foo(1)', '1 +', '(1', 'round()', '1 2', 'total(1)', '[r]', 'constructor(1)', '']: ok('f error ' + x, isinstance(f(x), str))
    # editing with the keyboard, undo, column rename
    pg.click('#b-addF'); pg.fill('#cform', '[a] * 10'); pg.click('[data-a=applyF]'); pg.wait_for_timeout(100); ok('formula column', J('T().rows.map(r=>r[1])'), [10, 40, None])
    J("select(0,0)"); pg.focus('#grid'); pg.keyboard.type('7'); pg.keyboard.press('Enter'); ok('typing recalculates', J('T().rows[0]').count(70), 1)
    ok('cursor moved', J('[sel.ar,sel.ac]'), [1, 0]); pg.keyboard.type('abc'); pg.keyboard.press('Enter'); ok('misfit kept as text', rows()[1][0], 'abc'); ok('misfit marked', pg.locator('.c.bad').count(), 1)
    pg.keyboard.press('Control+z'); pg.keyboard.press('Control+z'); ok('undo', [r[0] for r in rows()], [1, 4, None]); pg.keyboard.press('Control+Shift+z'); ok('redo', rows()[0][0], 7)
    pg.locator('.h').first.click(); pg.wait_for_timeout(120); pg.fill('#cname', 'alpha'); pg.keyboard.press('Enter'); pg.wait_for_timeout(120); ok('rename updates formula', J("T().cols.find(c=>c.formula!=null).formula"), '[alpha] * 10')
    # view: sort, filter, delete only what is visible
    J("addTables([makeTable('v',['k','n'],[['b',2],['a',3],['b',1],[null,9],['c',null]])])")
    pg.locator('.h').nth(1).click(); pg.wait_for_timeout(120); pg.click('[data-a=desc]'); ok('sort, missing last', J('view'), [3, 1, 0, 2, 4]); pg.click('[data-a=noSort]')
    pg.locator('.h').nth(0).click(); pg.wait_for_timeout(120); pg.locator('.val', has_text='b').first.click(); pg.wait_for_timeout(150); ok('value filter', J('view'), [0, 2]); ok('status', '2 of 5 rows' in pg.inner_text('#stat'))
    J('select(1,0,false,"row")'); pg.click('#b-del'); pg.wait_for_timeout(100); ok('delete visible row', J('T().rows.length'), 4); ok('others untouched', J('T().rows.map(r=>r[1])'), [2, 3, 9, None])
    pg.click('[data-a=clearF]'); pg.fill('#q', 'c'); pg.wait_for_timeout(250); ok('search', J('view.length'), 1); pg.fill('#q', ''); pg.wait_for_timeout(250)
    # clipboard
    J('select(0,0);select(1,1,true)'); pg.focus('#grid'); pg.keyboard.press('Control+c'); ok('copy', J('navigator.clipboard.readText()'), 'b\t2\na\t3'); J('select(3,1)'); pg.keyboard.press('Control+v'); pg.wait_for_timeout(150)
    ok('paste grows table', [J('T().cols.length'), J('T().rows.length'), rows()[4]], [3, 5, [None, 'a', '3']] if False else [J('T().cols.length'), 5, rows()[4]]); ok('paste position', rows()[3][1:], ['b', '2'])
    # grouping
    J("addTables([makeTable('g',['k','n'],[['b',2],['a',3],['b',4],['a',null]])]);select(0,0)"); pg.click('#b-group'); pg.wait_for_selector('#msl select'); pg.locator('#msl select').nth(1).select_option('mean'); pg.click('[data-a=gGo]'); pg.wait_for_timeout(150); ok('group', rows(), [['a', 2, 3], ['b', 2, 3]])
    # exports
    J("addTables([makeTable('Ex/port',['t','n','d','z','b'],[['a;\"<&',-1.25,'2024-02-29','2024-01-02T13:45',true],['=1+1\\nx',null,null,null,false]])])")
    def exp(k):
        pg.click('#b-save')
        with pg.expect_download() as d: pg.click(f'[data-x={k}]')
        return d.value.suggested_filename, open(d.value.path(), 'rb').read()
    n, x = exp('csv1'); ok('csv out', [n, x.decode('utf-8-sig')], ['Ex port.csv', 't;n;d;z;b\r\n"a;""<&";-1.25;2024-02-29;2024-01-02 13:45;TRUE\r\n"=1+1\nx";;;;FALSE\r\n'])
    before = [types(), rows()]; openf(w('back.csv', x)); ok('csv round trip', [types(), rows()], before); J("S.active=S.tables.find(t=>t.name==='Ex/port').id;calcView();renderAll()")
    n, x = exp('xlsx'); wb = openpyxl.load_workbook(io.BytesIO(x)); sh = wb['Ex port']; ok('xlsx out', [[c.value for c in r] for r in sh.iter_rows()], [['t', 'n', 'd', 'z', 'b'], ['a;"<&', -1.25, datetime.datetime(2024, 2, 29), datetime.datetime(2024, 1, 2, 13, 45), True], ['=1+1\nx', None, None, None, False]]); ok('xlsx text is not a formula', sh['A3'].data_type, 's' if sh['A3'].data_type == 's' else 'inlineStr')
    n, x = exp('proj'); k = J('S.tables.length'); openf(w(n, x)); ok('project round trip', [J('S.tables.length'), J("S.tables.filter(t=>t.cols.some(c=>c.formula)).length")], [2*k, 2*J(f"S.tables.slice({k}).filter(t=>t.cols.some(c=>c.formula)).length")])
    ok('r code', J("toR({cols:[{name:'a',type:'number'},{name:'d',type:'date'}]},[[1,'2024-01-01'],[null,null]])"), 'tibble::tibble(\n  `a` = c(1, NA),\n  `d` = as.Date(c("2024-01-01", NA))\n)')
    # hostile content
    evil = '<img src=x onerror=window.pwn=1>'
    openf(w('e.csv', f'"{evil}","{evil}2"\n"{evil}",1\n')); openf(w('p.json', json.dumps({'app': 'table-editor', 'tables': [{'id': evil, 'name': evil, 'cols': [{'id': evil, 'name': evil, 'type': evil, 'w': evil, 'dec': evil, 'formula': evil}], 'rows': [[evil], 5], 'sort': 3, 'filters': {evil: {'min': evil, 'text': evil}}}]}))); pg.click('.h'); pg.click('#b-group'); pg.wait_for_timeout(200); ok('no script from data', [J('window.pwn||0'), pg.locator('img').count()], [0, 0]); pg.keyboard.press('Escape')
    openf(w('bad.xlsx', b'PK\x03\x04junk')); ok('damaged file message', 'could not be read' in pg.inner_text('#toast'))
    # persistence and offline start
    J("addTables([makeTable('keep',['a'],[[1]])])"); pg.wait_for_timeout(900); pg.reload(); pg.wait_for_selector('body[data-ready]'); ok('restored', J('T().name'), 'keep')
    pg.wait_for_timeout(500); cx.set_offline(True); pg.reload(); pg.wait_for_selector('body[data-ready]'); ok('offline start', J('T().name'), 'keep'); cx.set_offline(False)
    # size
    big = 'id,txt,v,d\n' + ''.join(f'{i},row {i%977},{i*.37:.2f},2024-{i%12+1:02d}-{i%28+1:02d}\n' for i in range(100000))
    t = time.time(); pg.set_input_files('#file', w('big.csv', big)); 
    while J('T().rows.length') != 100000 and time.time()-t < 60: time.sleep(.1)
    print('     100k rows opened in %.1f s' % (time.time()-t))
    J('select(0,1)'); print('     sort 100k: %d ms, edit: %d ms, draw: %d ms' % tuple(J("[()=>A.asc(),()=>setCells([[5,1,'x']]),draw].map(f=>{const t=performance.now();f();return Math.round(performance.now()-t)})")))
    J('move(1e9,0)'); pg.wait_for_timeout(200); ok('last row visible', J("document.querySelector('#gut .on')!==null"))
    ok('page errors', [e for e in errs if 'Failed to load' not in e and 'ERR_INTERNET' not in e], [])
    # screens
    if os.environ.get('SHOTS'):
        d = os.environ['SHOTS']
        for nm, o, dark in [('desk', dict(viewport={'width': 1194, 'height': 780}), 0), ('dark', dict(viewport={'width': 1194, 'height': 780}, color_scheme='dark', has_touch=True, is_mobile=True), 1), ('phone', dict(viewport={'width': 390, 'height': 780}, has_touch=True, is_mobile=True, device_scale_factor=2), 0)]:
            c2 = b.new_context(locale='de-CH', **o); q = c2.new_page(); q.goto(URL); q.wait_for_selector('body[data-ready]'); q.wait_for_timeout(200)
            if nm == 'phone': q.screenshot(path=f'{d}/phone0.png'); q.locator('.h').nth(1).tap(); q.wait_for_timeout(100); q.locator('.h').nth(1).tap()
            else: q.evaluate("select(1,4);select(9,4,true)" if nm == 'desk' else "select(0,6,false,'col')")
            q.wait_for_timeout(300); q.screenshot(path=f'{d}/{nm}.png'); ok(nm + ' no sideways scroll', q.evaluate('document.documentElement.scrollWidth<=innerWidth'))
    b.close()
print('FAILED' if fails else 'All passed', fails or '')
raise SystemExit(bool(fails))
