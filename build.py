"""U-15リーグ 結果ページを作る
使い方:  python build.py
  「データ」フォルダに入れた各リーグの運営書類（.xlsx）を読み、docs/index.html を作り直します。
  1ファイル＝1リーグ（試合日程表シートの「年度・期・リーグ」で見分けます）。同じリーグのファイルが
  複数あるときは、更新日時がいちばん新しいものを使います。
"""
import sys, re, json, datetime, unicodedata, pathlib
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')
HERE = pathlib.Path(__file__).parent
DATA = HERE / 'データ'
OUT = HERE / 'docs' / 'index.html'

# 警告・退場の一覧などで略して書かれるチーム名（左を右のチームとして扱う）。足りなければ足してください
ALIAS = {
    'AZUL': 'FC Azul', 'ＦＣ Azul': 'FC Azul',
    'U韮崎': 'ユナイテッドFC-U15', 'ユナイテッド韮崎': 'ユナイテッドFC-U15',
    'ラーゴ河口湖': 'ＦＣラーゴ河口湖', 'ラーゴ': 'ＦＣラーゴ河口湖',
    'アロンドラ': 'アロンドラFC', 'ZONA': 'FC ZONA',
}
SHOW_PLAYER_NAME = False   # 警告・退場に選手名を出すか（False＝チーム＋背番号のみ）
CIRCLED = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'


def clean(v):
    if v is None: return ''
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(v))).strip()

def key(name):
    s = clean(name).lower().replace(' ', '')
    for w in ('fc', 'u-15', 'u15', '中学校', '中'):
        s = s.replace(w, '')
    return s

def resolve(name, teams):
    """表記ゆれのあるチーム名を、そのリーグのチーム名にそろえる"""
    n = clean(name)
    if not n: return ''
    for t in teams:
        if clean(t) == n: return t
    a = ALIAS.get(n) or ALIAS.get(n.replace(' ', ''))
    if a:
        for t in teams:
            if clean(t) == clean(a): return t
    k = key(n)
    hits = [t for t in teams if k and (k in key(t) or key(t) in k)]
    return hits[0] if len(hits) == 1 else n

def num(v):
    if v is None or str(v).strip() == '': return None
    try: return int(float(v))
    except Exception: return None

def excel_date(v):
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, (int, float)): return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(v))).date()
    return None


def read_book(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['試合日程表']
    year = num(re.sub(r'\D', '', clean(ws['C2'].value))) or datetime.date.today().year
    half = clean(ws['G2'].value)            # 前期／後期
    code = clean(ws['J2'].value)            # B、C1 など
    # チーム一覧（組み合わせ表）と節
    teams, rounds = [], {}
    if '組み合わせ表' in wb.sheetnames:
        cs = wb['組み合わせ表']
        for r in range(2, 30):
            if clean(cs.cell(r, 2).value) in CIRCLED and clean(cs.cell(r, 3).value):
                teams.append(clean(cs.cell(r, 3).value))
        for row in cs.iter_rows():
            for c in row:
                m = re.fullmatch(r'第(\d+)節', clean(c.value).replace(' ', ''))
                if not m: continue
                rnd = int(m.group(1))
                for rr in range(c.row + 1, c.row + 7):
                    a = clean(cs.cell(rr, c.column).value); b = clean(cs.cell(rr, c.column + 3).value)
                    if clean(cs.cell(rr, c.column + 1).value) == '対' and a and b:
                        rounds[frozenset((a, b))] = rnd
    # 日程表
    matches, day, venue, boss = [], None, '', ''
    for r in range(1, ws.max_row + 1):
        if clean(ws.cell(r, 1).value) == '■':
            mo, d = num(ws.cell(r, 2).value), num(ws.cell(r, 4).value)
            if mo and d:
                y = year if mo >= 1 else year
                try: day = datetime.date(y, mo, d)
                except ValueError: day = None
            venue = boss = ''
            continue
        if clean(ws.cell(r, 4).value).startswith('◇会場'):
            venue, boss = clean(ws.cell(r, 5).value), clean(ws.cell(r, 14).value)
            continue
        if clean(ws.cell(r, 11).value) != 'vs': continue
        lg = clean(ws.cell(r, 5).value)
        a, b = clean(ws.cell(r, 7).value), clean(ws.cell(r, 13).value)
        if not a or not b or lg.upper() != code.upper(): continue
        a, b = resolve(a, teams or [a, b]), resolve(b, teams or [a, b])
        t = ws.cell(r, 3).value
        ko = t.strftime('%H:%M') if isinstance(t, (datetime.time, datetime.datetime)) else clean(t)
        refs = [clean(ws.cell(r, c).value) for c in (14, 15, 16, 17)]
        matches.append(dict(date=day.isoformat() if day else '', ko=ko, venue=venue, home=a, away=b,
                            hs=num(ws.cell(r, 10).value), as_=num(ws.cell(r, 12).value),
                            ref=refs[0], ar=[x for x in refs[1:3] if x], hq=refs[3],
                            rnd=rounds.get(frozenset((a, b)))))
    if not teams:
        for m in matches:
            for t in (m['home'], m['away']):
                if t not in teams: teams.append(t)
    # 同じ対戦で、結果のある試合があれば、結果のない方は「延期」とみなす
    done = {frozenset((m['home'], m['away'])) for m in matches if m['hs'] is not None}
    for m in matches:
        if m['hs'] is None and frozenset((m['home'], m['away'])) in done: m['postponed'] = True
    # 日程が決まっていない対戦（組み合わせ表にあって日程表にない）
    have = {frozenset((m['home'], m['away'])) for m in matches}
    for pair, rnd in rounds.items():
        if pair not in have:
            a, b = sorted(pair, key=lambda t: teams.index(t) if t in teams else 99)
            matches.append(dict(date='', ko='', venue='', home=a, away=b, hs=None, as_=None, ref='', ar=[], hq='', rnd=rnd))
    # 警告・退場
    cards = []
    cname = next((n for n in wb.sheetnames if '警告' in n), None)
    if cname:
        cs = wb[cname]
        for r in range(5, cs.max_row + 1):
            kind = clean(cs.cell(r, 9).value)
            if kind not in ('警告', '退場'): continue
            d = excel_date(cs.cell(r, 1).value)
            cards.append(dict(date=d.isoformat() if d else '', team=resolve(cs.cell(r, 7).value, teams),
                              opp=resolve(cs.cell(r, 8).value, teams), no=clean(cs.cell(r, 5).value),
                              name=clean(cs.cell(r, 6).value), kind=kind, reason=clean(cs.cell(r, 11).value)))
    return dict(id=f'{year}{half}{code}', year=year, half=half, code=code, teams=teams, matches=matches, cards=cards,
                file=path.name, updated=datetime.datetime.fromtimestamp(path.stat().st_mtime).strftime('%Y-%m-%d %H:%M'))


def add_suspensions(lg):
    """警告2回で次の1試合、退場で次の1試合 出場停止（要項）。同じ試合で警告2枚は退場として数える"""
    per = {}
    for c in sorted(lg['cards'], key=lambda c: c['date']):
        k = (c['team'], c['no'], c['name'])
        per.setdefault(k, []).append(c)
    players = []
    for (team, no, name), cs in per.items():
        y = r = 0; events = []; stop = []
        bydate = {}
        for c in cs: bydate.setdefault(c['date'], []).append(c)
        for d, lst in bydate.items():
            ny = sum(1 for c in lst if c['kind'] == '警告'); nr = sum(1 for c in lst if c['kind'] == '退場')
            if ny >= 2 or nr:
                r += 1; stop.append(d); events.append((d, '退場'))
                y += 0 if ny >= 2 else ny
            else:
                y += ny; events.append((d, '警告'))
                if y and y % 2 == 0: stop.append(d)
        players.append(dict(team=team, no=no, name=name if SHOW_PLAYER_NAME else '', yellow=y, red=r,
                            stop=stop, last=max(bydate)))
    lg['players'] = sorted(players, key=lambda p: (-p['red'], -p['yellow'], p['team'], p['no']))
    for c in lg['cards']:
        if not SHOW_PLAYER_NAME: c['name'] = ''


def main():
    books = {}
    for f in sorted(DATA.glob('*.xlsx')):
        if f.name.startswith('~$'): continue
        try: lg = read_book(f)
        except Exception as e:
            print('× 読めない：', f.name, e); continue
        if lg['id'] in books and books[lg['id']]['updated'] >= lg['updated']: continue
        books[lg['id']] = lg
    leagues = list(books.values())
    for lg in leagues:
        add_suspensions(lg)
        n = sum(1 for m in lg['matches'] if m['hs'] is not None)
        print(f"■ {lg['year']}年度 {lg['half']} {lg['code']}リーグ：{len(lg['teams'])}チーム 試合{len(lg['matches'])}（結果{n}） 警告・退場{len(lg['cards'])}  ← {lg['file']}")
    order = {'A': 0, 'B': 1, 'B1': 2, 'B2': 3, 'C': 4, 'C1': 5, 'C2': 6, 'D': 7}
    leagues.sort(key=lambda l: (-l['year'], 0 if l['half'] == '後期' else 1, order.get(l['code'], 50), l['code']))
    data = dict(built=datetime.datetime.now().strftime('%Y-%m-%d %H:%M'), leagues=leagues)
    tpl = (HERE / 'template.html').read_text(encoding='utf-8')
    js = json.dumps(data, ensure_ascii=False).replace('</', '<\\/')
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(tpl.replace('/*__DATA__*/null', js), encoding='utf-8')
    print('作成 →', OUT)


if __name__ == '__main__':
    main()
