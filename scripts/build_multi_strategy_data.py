#!/usr/bin/env python3
"""依 strategies.yml 整份重新產生 multi_strategy_data.xlsx，並和上一版逐格比對。

來源（皆為私有 repo 的產出檔，另加槓桿存股回測平台的輸出）
  --hybrid     backtest-weekly-update@data  00631L_00635U_MARSVRS_Hybrid.xlsx
  --twn        backtest-weekly-update@data  台股波動率輪換策略回測__TWN_Stocks_VIX_Strategy_.xlsx
  --barometer  volatility-thermometer-model Volatility_Barometer_model.xlsx（Strategic Tail Risk，VTS 訊號實際回測）
  --strs       Leverage-B-H-Backtester data/strs_backtest.csv（Strategic Tail Risk 自建回測，Barometer 模型之前的歷史段）
  --stock      stock-data-collection@data   Stock_data_collection.xlsx（SPY 收盤價）
  --lev-exports Leverage-B-H-Backtester 的 exports 資料夾（<preset>.csv，A 欄日期、B 欄日報酬）

規則
  * 欄位與順序完全依 strategies.yml；上一版有、清單沒有的欄位會被移除，清單新增的欄位會被加入。
  * 日期＝上一版的所有日期，加上新交易日（calendar 欄來源中大於上一版最新日、且不超過各來源最新日最小值的日子）。
  * 每格：來源有那天就用來源值，沒有就依 fill（keep＝沿用上一版同一格，zero＝0）。新日期每個來源都必須有資料。
  * 和上一版比對：既有日期的值有變動（差 > 1e-9）的欄位，除非列在 --accept，否則不輸出（exit 2）。
  * 輸出前檢查：日期嚴格遞減、沒有 NaN、Benchmarks 與對應的 Strategies 欄在來源涵蓋的日子相同。
結束碼：0 有變動並已輸出；10 與上一版完全相同；2 有未放行的歷史變動；其他為錯誤。
"""
import argparse, csv, datetime as dt, math, os, re, sys
import openpyxl
from openpyxl.styles import Alignment, Font
import yaml

TOL = 1e-9

# 2546：來源 C 欄的股利含股票股利面額，股價序列另有提前回溯調整的人為跳動（2026-12 核對）。
# 下列日期的股價報酬乘回係數；除息日用現金股利 ÷ 實際除息前價；2026-08-10 的 0.12 股股票股利未反映在股價，另以除權日收盤價計入。
# 新的除權息請補在這三個表（槓桿存股回測平台 scripts/build_data.py 有同一份表）。
FIX_2546 = {'2020-07-13': 1.10, '2023-07-24': 1.035, '2024-07-10': 1.02, '2025-07-29': 1.06}
DIV_2546 = {  # 除息日: (現金股利, 實際除息前價)
    '2015-08-11': (1.5, 17.0), '2016-08-01': (1.0, 16.3), '2017-07-19': (1.5, 18.7), '2018-07-18': (2.16, 25.4),
    '2019-07-04': (3.0, 38.9), '2020-07-15': (3.0, 44.45), '2021-08-09': (3.6, 48.0), '2022-08-01': (2.6, 55.7),
    '2023-07-27': (4.15, 75.4), '2024-07-29': (4.0, 99.3), '2025-08-05': (3.2, 84.5), '2026-08-10': (4.8, 99.1)}
STOCK_2546 = {'2026-08-10': 0.12}


def isnum(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool) and not (isinstance(x, float) and math.isnan(x))


class Book:
    """快取讀取：同一個 xlsx 的同一個分頁只讀一次"""
    def __init__(self, path):
        self.path, self.cache = path, {}

    def rows(self, sheet, ncol):
        key = sheet
        if key not in self.cache or len(self.cache[key][0]) < ncol:
            wb = openpyxl.load_workbook(self.path, read_only=True, data_only=True)
            rows = [tuple(r[:ncol]) + (None,) * (ncol - len(r[:ncol])) for r in wb[sheet].iter_rows(values_only=True)]
            wb.close()
            self.cache[key] = (rows[0] if rows else (), rows)
        return self.cache[key][1]

    def col(self, sheet, c):
        out = {}
        for r in self.rows(sheet, max(c + 1, 60)):
            if isinstance(r[0], dt.datetime) and isnum(r[c]):
                out.setdefault(r[0].date(), float(r[c]))
        return out


def total_return(book, sheet, code):
    rows = book.rows(sheet, 60)
    pts = sorted((r[0].date(), float(r[1]), float(r[2]) if isnum(r[2]) else 0.0)
                 for r in rows if isinstance(r[0], dt.datetime) and isnum(r[1]))
    has = {r[0].date() for r in rows if isinstance(r[0], dt.datetime) and isnum(r[4])}  # 來源分頁有日報酬的日期
    out = {}
    for (d0, p0, _), (d, p, dv) in zip(pts, pts[1:]):
        if d not in has:
            continue
        if code == '2546':
            k = d.isoformat()
            r = p / p0 * FIX_2546.get(k, 1.0) - 1
            if k in DIV_2546:
                cash, pre = DIV_2546[k]
                r += cash / pre + STOCK_2546.get(k, 0.0) * p / pre
            elif dv:
                r += dv / p0
                print(f'  ::warning::2546 {d} 有股利 {dv} 但不在 DIV_2546 表，暫以現金股利 ÷ 前一日股價計', flush=True)
            out[d] = r
        else:
            out[d] = (p + dv) / p0 - 1
    return out


def lev713(book, base, mode):
    """沿用「回測(00713還原股價)」分頁公式：AF 每日再平衡、AQ 無再平衡（借款固定、每日從持股付息）"""
    row3 = book.rows('回測(00713還原股價)', 60)[2]
    L, rate = (row3[36], row3[37]) if mode == 'daily' else (row3[47], row3[48])
    L, rate = float(L), float(rate)
    out, nav = {}, 1.0
    for d in sorted(base):
        e = base[d]
        if mode == 'daily':
            out[d] = L * e - (L - 1) * rate / 252
        else:
            new = (nav + (L - 1)) * (1 + e) - (L - 1) - (L - 1) * rate / 252
            out[d] = new / nav - 1
            nav = new
    return out


def read_preset_csv(path):
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    out = {}
    for r in rows[1:]:
        if len(r) > 1 and re.match(r'\d{4}-\d{2}-\d{2}$', r[0] or '') and r[1] != '':
            out[dt.date.fromisoformat(r[0])] = float(r[1])
    return rows[0][1] if rows and len(rows[0]) > 1 else '', out


def load_prev(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for sn in ('Strategies', 'Benchmarks'):
        rows = list(wb[sn].iter_rows(values_only=True))
        hdr = [h for h in rows[0] if h is not None]
        vals = {}
        tv = lambda x: (x - dt.datetime(1899, 12, 30)).total_seconds() / 86400  # 被誤格式化成日期時間的數值（同 MPT 平台的處理）
        for r in rows[1:]:
            if isinstance(r[0], dt.datetime):
                vals[r[0].date()] = {hdr[i]: (float(r[i]) if isnum(r[i]) else tv(r[i]) if isinstance(r[i], dt.datetime)
                                              else (r[i].hour * 3600 + r[i].minute * 60 + r[i].second) / 86400 if isinstance(r[i], dt.time) else None)
                                     for i in range(1, len(hdr))}
        out[sn] = (hdr[1:], vals)
    wb.close()
    return out


def main():
    ap = argparse.ArgumentParser()
    for k in ('target', 'hybrid', 'twn', 'barometer', 'stock'):
        ap.add_argument('--' + k, required=True)
    ap.add_argument('--strs', required=True, help='Strategic Tail Risk 自建回測（槓桿存股回測平台 data/strs_backtest.csv）')
    ap.add_argument('--output', default=None)
    ap.add_argument('--manifest', default='strategies.yml')
    ap.add_argument('--lev-exports', default=None)
    ap.add_argument('--dates-out', default=None, help='只輸出資料檔日曆（不含 lev_preset 來源）後結束')
    ap.add_argument('--accept', default='', help='放行歷史變動的欄位 id（逗號分隔），或 all')
    ap.add_argument('--hold', default='', help='這些欄位 id 的既有日期一律沿用上一版（只補新日期），用來暫緩處理來源的歷史變動')
    ap.add_argument('--summary', default=None)
    ap.add_argument('--report', default=None, help='逐欄差異報告（Markdown）')
    a = ap.parse_args()

    man = yaml.safe_load(open(a.manifest, encoding='utf-8'))
    cols = man['strategies']
    ids = [c['id'] for c in cols]
    assert len(set(ids)) == len(ids), '欄位 id 重複'
    assert len({c['title'] for c in cols}) == len(cols), '欄位標題重複'
    byid = {c['id']: c for c in cols}
    for b in man.get('benchmarks', []):
        assert b in byid, f'benchmarks 的 {b} 不在 strategies'
    accept = set(ids) if a.accept.strip() == 'all' else {x.strip() for x in a.accept.split(',') if x.strip()}
    hold = {x.strip() for x in a.hold.split(',') if x.strip()}
    for x in accept | hold:
        assert x in byid, f'--accept／--hold 的 {x} 不是欄位 id'

    prev = load_prev(a.target)
    pdates = set(prev['Strategies'][1])
    last = max(pdates)
    print(f'上一版：{len(pdates)} 列，最新 {last}；Strategies {len(prev["Strategies"][0])} 欄、Benchmarks {len(prev["Benchmarks"][0])} 欄', flush=True)

    books = {'hybrid': Book(a.hybrid), 'twn': Book(a.twn)}
    spy_close = Book(a.stock).col('NASDAQ historical data', 1)
    us = sorted(spy_close)
    spy = {d: spy_close[d] / spy_close[us[i - 1]] - 1 for i, d in enumerate(us) if i}
    bar = Book(a.barometer).col('VTS (Strategic Tail Risk)', 40)
    # Strategic Tail Risk 歷史段：槓桿存股回測平台 data/strs_backtest.csv（自建回測 STRS），最後一天以後才用 Barometer 模型
    hist = {}
    for ln in open(a.strs, encoding='utf-8'):
        if ln.startswith('#') or ln.startswith('Date'): continue
        d, _, x = ln.strip().split(',')
        hist[dt.date.fromisoformat(d)] = float(x)
    hend = max(hist)
    nxt = min(u for u in us if u > hend)
    if nxt not in bar: raise SystemExit(f'Barometer 模型沒有接上 {a.strs} 的最後一天 {hend}')
    miss = [u for u in us if min(hist) <= u <= hend and u not in hist]
    if miss: raise SystemExit(f'{a.strs} 缺 {len(miss)} 個美股交易日（例如 {miss[0]}）')
    bar = {**hist, **{d: v for d, v in bar.items() if d > hend}}

    # ── 1) 各欄來源值 ────────────────────────────────────────────────
    src, lastd, info = {}, {}, {}

    def resolve(cid, stack=()):
        if cid in src: return src[cid]
        assert cid not in stack, f'derived 迴圈：{stack + (cid,)}'
        s = byid[cid]['source']; t = s['type']
        if t == 'sheet':
            v = books[s['file']].col(s['sheet'], s['col']); lastd[cid] = max(v)
            info[cid] = f"{s['file']}「{s['sheet']}」第 {s['col']} 欄"
        elif t == 'total_return':
            v = total_return(books['twn'], s['sheet'], str(s['code'])); lastd[cid] = max(v)
            info[cid] = f"TWN VIX「{s['sheet']}」股價＋股利（再投入）"
        elif t == 'lev713':
            v = lev713(books['twn'], resolve(s['base'], stack + (cid,)), s['mode'])
            info[cid] = f"「回測(00713還原股價)」2x {'每日再平衡' if s['mode'] == 'daily' else '無再平衡'}公式，標的＝{s['base']}"
        elif t == 'lev_preset':
            assert a.lev_exports, f'{cid} 需要 --lev-exports'
            p = os.path.join(a.lev_exports, s['preset'] + '.csv')
            name, raw = read_preset_csv(p)
            v = align_nav(raw, twcal)
            if re.sub(r'\s+', ' ', name).strip() != re.sub(r'\s+', ' ', byid[cid]['title']).strip():
                raise SystemExit(f'{p} 的標題「{name}」和 strategies.yml 的 title 不同')
            info[cid] = f"槓桿存股回測平台 presets/{s['preset']}.json（依台股日曆以淨值對齊）"
        elif t in ('tail', 'spy'):
            v = to_tw(bar if t == 'tail' else spy, twcal)
            if t == 'tail' and min(bar) < twcal[0] and twcal[0] in bar:  # 資料檔第一天：只有當天的美股報酬（自建回測早於資料檔起點）
                v[twcal[0]] = bar[twcal[0]]
        elif t == 'scale':
            b = resolve(s['base'], stack + (cid,))
            v = {d: s['k'] * x - s.get('cost', 0.0) for d, x in b.items()}
            info[cid] = f"{s['k']} × {s['base']} − {s.get('cost', 0.0):.3g}/日"
        elif t == 'const':
            v = None; info[cid] = f"固定 {s['value']}"
        else:
            raise SystemExit(f'{cid}：未知的 source.type {t}')
        if v is not None and s.get('since'):  # 只採用 since 之後的來源值，更早沿用上一版
            since = dt.date.fromisoformat(str(s['since']))
            v = {d: x for d, x in v.items() if d >= since}
        src[cid] = v
        return v

    usdays = sorted(spy_close)

    def to_tw(raw, cal):
        """美股日報酬 → 台股日曆：每個台股交易日放進「上一個台股交易日之後、到當天為止」所有美股交易日的複利報酬，
        台股休市而美股有開盤的日子不會漏掉；區間內沒有美股交易日＝0；有美股交易日但來源缺資料＝視為沒有資料。"""
        import bisect
        out, first = {}, min(raw)
        for d0, d in zip(cal, cal[1:]):
            if d0 < first: continue  # 來源開始之前（含開始當週）不算
            days = usdays[bisect.bisect_right(usdays, d0):bisect.bisect_right(usdays, d)]
            if all(u in raw for u in days):
                g = 1.0
                for u in days: g *= 1 + raw[u]
                out[d] = g - 1
        return out

    def align_nav(raw, cal):
        """平台日報酬（平台自己的日曆）→ 以淨值對齊到資料檔日曆：值＝淨值(≤當天最後一筆)／淨值(≤前一天最後一筆)−1"""
        import bisect
        ds = sorted(raw); nav, x = [], 1.0
        for d in ds: x *= 1 + raw[d]; nav.append(x)
        at = lambda d: nav[bisect.bisect_right(ds, d) - 1] if bisect.bisect_right(ds, d) else None
        out = {}
        for d0, d in zip(cal, cal[1:]):
            if d0 < ds[0] or d > ds[-1]: continue
            out[d] = at(d) / at(d0) - 1
        return out

    # 先取得各「原始來源」的最新日（美股兩類直接用來源最新日），決定日期，再把美股報酬對到台股日曆
    for c in cols:
        t = c['source']['type']
        if t == 'tail': lastd[c['id']] = max(bar); info[c['id']] = f'自建回測 STRS（→ {hend}）＋ Volatility Barometer 模型「VTS (Strategic Tail Risk)」第 40 欄（美股日報酬依台股日曆複利合併）'
        elif t == 'spy': lastd[c['id']] = usdays[-1]; info[c['id']] = 'stock-data-collection SPY 收盤價（美股日報酬依台股日曆複利合併）'
        elif t in ('sheet', 'total_return'): resolve(c['id'])
        elif t == 'lev_preset' and not a.dates_out:
            name, raw = read_preset_csv(os.path.join(a.lev_exports, c['source']['preset'] + '.csv'))
            lastd[c['id']] = max(raw)

    # ── 2) 日期 ──────────────────────────────────────────────────────
    cut = min(lastd.values())
    cal = src[man['calendar']]
    new = sorted(d for d in cal if last < d <= cut)
    dates = sorted(pdates | set(new), reverse=True)
    twcal = sorted(dates)
    if a.dates_out:  # 只輸出日曆（給槓桿存股回測平台延伸 Strategic Tail Risk 用），不產生資料檔
        open(a.dates_out, 'w').write('\n'.join(d.isoformat() for d in twcal) + '\n')
        print(f'已輸出 {len(twcal)} 個日期到 {a.dates_out}（最新 {twcal[-1]}）')
        return 0
    print(f"各來源最新日最小值 {cut}（{min(lastd, key=lastd.get)}）→ 新增 {len(new)} 天" + (f'：{new[0]} ~ {new[-1]}' if new else ''), flush=True)
    for c in cols:
        resolve(c['id'])
        v = src[c['id']]
        print(f"  {c['id']:<22} {info[c['id']]} → {'—' if v is None else f'{len(v)} 列，最新 {max(v)}'}", flush=True)

    def value(cid, d, sheet):
        c = byid[cid]; s = c['source']; v = src[cid]
        if s['type'] == 'scale' and s['base'] in hold and cid not in hold and d <= last:
            hold.add(cid)  # 衍生欄跟著基礎欄暫緩
        if s['type'] == 'const':
            return float(s['value'])
        if v is not None and d in v and (d > last or cid not in hold):
            return v[d]
        if d > last:  # 新日期：美股休市日 Tail／SPY 為 0（scale 欄為 −cost），其他來源一定要有資料
            bt = byid[s['base']]['source']['type'] if s['type'] == 'scale' else s['type']
            if bt in ('tail', 'spy') and d not in spy_close:
                return -s.get('cost', 0.0) if s['type'] == 'scale' else 0.0
            raise SystemExit(f'{d} 是新日期，但欄 {cid} 的來源沒有資料')
        if c.get('fill', 'keep') == 'zero':
            return 0.0
        pr = prev[sheet][1].get(d, {})
        pv = pr.get(c['title'], pr.get(c.get('prev_title')))  # prev_title：改名時從舊標題的欄沿用
        return pv if pv is not None else 0.0

    sheets = {'Strategies': [c['id'] for c in cols], 'Benchmarks': list(man.get('benchmarks', []))}
    data = {sn: {d: [value(cid, d, sn) for cid in ids_] for d in dates} for sn, ids_ in sheets.items()}

    # ── 3) 和上一版比對 ──────────────────────────────────────────────
    lines, blocked, changed_any = [], [], bool(new)
    for sn, ids_ in sheets.items():
        ptitles, pvals = prev[sn]
        titles = [byid[i]['title'] for i in ids_]
        add = [t for t in titles if t not in ptitles]; rem = [t for t in ptitles if t not in titles]
        if titles != ptitles: changed_any = True
        lines.append(f'## {sn}')
        if add: lines.append('- 新增欄位：' + '、'.join(t.replace('\n', '') for t in add))
        if rem: lines.append('- 移除欄位：' + '、'.join(t.replace('\n', '') for t in rem))
        if [t for t in titles if t in ptitles] != [t for t in ptitles if t in titles]: lines.append('- 欄位順序有變')
        lines.append('')
        lines.append('| 欄位 | id | 來源 | 歷史變動格數 | 變動期間 | 最大差 |')
        lines.append('|---|---|---|---|---|---|')
        for j, cid in enumerate(ids_):
            t = byid[cid]['title']
            pt = t if t in ptitles else byid[cid].get('prev_title')  # 改名的欄位和舊標題比對
            ch = []
            if pt in ptitles:
                for d in pdates:
                    y = pvals[d].get(pt); x = data[sn][d][j]
                    if y is None or abs(x - y) > TOL: ch.append((d, x - (y or 0.0)))
            if ch:
                changed_any = True
                if cid not in accept: blocked.append(f'{sn}/{cid}')
            span = f'{min(d for d, _ in ch)} ~ {max(d for d, _ in ch)}' if ch else ''
            mx = f'{max(abs(x) for _, x in ch):.3g}' if ch else ''
            flag = '' if not ch else ('（已放行）' if cid in accept else '（**未放行**）')
            lines.append(f"| {t.replace(chr(10), '')} | {cid} | {info[cid]} | {'新欄位' if pt not in ptitles else (len(ch) if pt == t else f'{len(ch)}（改名自「' + pt.replace(chr(10), '') + '」）')}{flag} | {span} | {mx} |")
        lines.append('')
    report = '\n'.join(lines)
    if a.report: open(a.report, 'w', encoding='utf-8').write(report + '\n')

    head = f'上一版最新 {last}；新增 {len(new)} 天' + (f'（{new[0]} ~ {new[-1]}）' if new else '') + '\n'
    if blocked:
        msg = head + '有未放行的歷史變動，未輸出：' + '、'.join(blocked) + '\n確認來源正確後，以 accept 填入欄位 id 重跑。\n\n' + report
        print(msg)
        if a.summary: open(a.summary, 'w', encoding='utf-8').write(msg + '\n')
        return 2
    if not changed_any:
        msg = head + '與上一版完全相同，不輸出。'
        print(msg)
        if a.summary: open(a.summary, 'w', encoding='utf-8').write(msg + '\n')
        return 10

    # ── 4) 檢查 ──────────────────────────────────────────────────────
    for sn in sheets:
        for d in dates:
            assert all(isnum(x) for x in data[sn][d]), f'{sn} {d} 有非數值'
    assert all(dates[i] > dates[i + 1] for i in range(len(dates) - 1))
    sj = {cid: j for j, cid in enumerate(sheets['Strategies'])}
    for k, cid in enumerate(sheets['Benchmarks']):
        v = src[cid]
        for d in (new if v is None else [d for d in dates if d in v]):
            assert abs(data['Benchmarks'][d][k] - data['Strategies'][d][sj[cid]]) < 1e-15, f'Benchmarks/{cid} {d} 與 Strategies 不同'

    # ── 5) 寫檔 ──────────────────────────────────────────────────────
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sn, ids_ in sheets.items():
        ws = wb.create_sheet(sn)
        ws.append(['Date'] + [byid[i]['title'] for i in ids_])
        for cell in ws[1]:
            cell.alignment = Alignment(wrap_text=True, vertical='top'); cell.font = Font(bold=True)
        for d in dates:
            ws.append([dt.datetime(d.year, d.month, d.day)] + data[sn][d])
        for row in ws.iter_rows(min_row=2):
            row[0].number_format = 'yyyy/m/d'
            for c in row[1:]: c.number_format = '0.00%'
        ws.column_dimensions['A'].width = 11
        for j in range(len(ids_)):
            ws.column_dimensions[openpyxl.utils.get_column_letter(j + 2)].width = 16
        ws.row_dimensions[1].height = 48
        ws.freeze_panes = 'B2'
    ws = wb.create_sheet('欄位說明')
    ws.append(['id', '欄位標題', '來源', '資料開始前', '說明'])
    for c in cols:
        v = src[c['id']]
        ws.append([c['id'], c['title'].replace('\n', ' '), info[c['id']],
                   ('沿用上一版' if c.get('fill', 'keep') == 'keep' else '補 0') + (f'（來源自 {min(v)} 起）' if v else ''), c.get('note', '')])
    ws.append([]); ws.append(['由 scripts/build_multi_strategy_data.py 依 strategies.yml 產生', dt.date.today().isoformat()])
    for col, w in zip('ABCDE', (22, 44, 60, 30, 60)): ws.column_dimensions[col].width = w
    wb.save(a.output)

    msg = head + report
    print(msg)
    if a.summary: open(a.summary, 'w', encoding='utf-8').write(msg + '\n')
    return 0


if __name__ == '__main__':
    sys.exit(main())
