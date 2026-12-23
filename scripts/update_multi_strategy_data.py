#!/usr/bin/env python3
"""每週更新 multi_strategy_data.xlsx：把「所有來源都已有資料」的新交易日補在 Strategies / Benchmarks 兩張表的最上方。

來源（皆為私有 repo 的產出檔）
  --hybrid     backtest-weekly-update@data  00631L_00635U_MARSVRS_Hybrid.xlsx        (Hybrid IV/III/II/Hybrid、VIX+BTD、60MA、00631L、00635U)
  --twn        backtest-weekly-update@data  台股波動率輪換策略回測__TWN_Stocks_VIX_Strategy_.xlsx (631L/Cash、00713、2546、2330、0050)
  --barometer  volatility-thermometer-model Volatility_Barometer_model.xlsx          (Strategic Tail Risk)
  --stock      stock-data-collection@data   Stock_data_collection.xlsx                (SPY 收盤價 → SPY、SPY 1.3x)
  --extra      （選用，可多次）槓桿存股回測平台輸出的 CSV（A 欄日期、B 欄日報酬），依 B 欄標題對應到同名欄位

規則
  * 新增日期 = Hybrid 檔裡「大於目前最新日、且 ≤ 各來源最新日的最小值」的交易日（來源更新進度不一，取最短的那個）。
  * 直接改 xlsx 的 XML：既有儲存格（含 T 欄 RANDBETWEEN 公式的快取值）逐字不動，只把列號下移、補新列。
  * 寫入前會用目前檔案最近 --check-rows 列驗證每個欄位的來源對照沒有跑掉，對不上就中止（exit 2）。
  * 台股「還原」欄（0050、2330、2546、00713 及 00713 2x 兩欄）改用「股利再投入」總報酬：
    r_t ＝（股價_t ＋ 現金股利_t）／股價_{t−1} − 1，股價與股利取自來源分頁的 B、C 欄。
    來源分頁 D 欄的「股價＋累積股利」加法還原會低估報酬與波動（越後期越明顯），不再使用。
結束碼：0 有更新並已輸出；10 已是最新；2 驗證失敗；其他為錯誤。
"""
import argparse, copy, datetime as dt, re, sys, zipfile
import openpyxl

# ── 欄位對照：Strategies 欄位索引(0=Date) -> (來源key, 工作表, 欄位索引0-based) ─────────────
# 2026-12-23 起的版面（使用者加入槓桿存股回測平台的兩欄：10、17）：
#   1 Hybrid IV  2 Hybrid III  3 Hybrid II  4 Hybrid  5 VIX+BTD  6 60MA+BIAS II  7 00631L/Cash
#   8 00713 2x Daily  9 00713 2x Daily(還原)  10 [外部] 00713 2.00x 質押…  11 00713 2x Without Rebalance(還原)
#   12 B&H 2546  13 B&H 2546(還原)  14 SPY 1.3x  15 Tail  16 Tail x1.3  17 [外部] Strategic Tail Risk 1.50x CHF…
#   18 00631L  19 00635U  20 2330(還原)  21 0050(還原)  22 00713(還原)  23 SPY  24 Cash
H, W, B = 'hybrid', 'twn', 'barometer'
SRC = {
    1: (H, 'Backtest(631L-635U Hybrid IV)', 53),
    2: (H, 'Backtest(631L-635U Hybrid III)', 50),
    3: (H, 'Backtest(631L-635U Hybrid II)', 50),
    4: (H, 'Backtest(631L-635U Hybrid)', 50),
    5: (H, '回測(631L+00635U VIX RT+BTD)', 55),
    6: (H, 'Backtest(631L-00635U 60MA乖離II)', 46),
    7: (W, '回測(631L+Cash VIX RT 2015-)', 38),
    8: (W, '回測(00713)', 28),
    12: (W, 'B&H 2546', 2),
    15: (B, 'VTS (Strategic Tail Risk)', 40),
    18: (H, 'Backtest(631L-635U Hybrid III)', 16),
    19: (H, 'Backtest(631L-635U Hybrid III)', 10),
}
TAIL, TAIL13, SPY, SPY13, CASH = 15, 16, 23, 14, 24
# 股利再投入總報酬（由來源分頁的股價 B 欄、股利 C 欄重算）
TR_SHEET = {22: '回測(00713還原股價)', 21: 'B&H 0050 (還原股價)', 20: 'B&H 2330 (還原股價)', 13: 'B&H 2546 (還原股價)'}
LEV713 = {9: 'daily', 11: 'none'}       # 00713 2x：沿用來源分頁的槓桿與利率參數，只把標的報酬換成總報酬
# 2546：來源 C 欄的股利含股票股利面額（每股 1 元股票股利＝0.1 股），股價序列另有提前回溯調整的人為跳動。
# 依 2026-12 核對結果：下列日期的股價報酬乘回調整係數；除息日用現金股利 ÷ 實際除息前價；
# 2026-08-10 的股票股利 0.12 股未反映在股價，另以除權日收盤價計入。新的除權息請補在這三個表。
FIX_2546 = {'2020-07-13': 1.10, '2023-07-24': 1.035, '2024-07-10': 1.02, '2025-07-29': 1.06}
DIV_2546 = {  # 除息日: (現金股利, 實際除息前價)
    '2015-08-11': (1.5, 17.0), '2016-08-01': (1.0, 16.3), '2017-07-19': (1.5, 18.7), '2018-07-18': (2.16, 25.4), '2019-07-04': (3.0, 38.9), '2020-07-15': (3.0, 44.45), '2021-08-09': (3.6, 48.0),
    '2022-08-01': (2.6, 55.7), '2023-07-27': (4.15, 75.4), '2024-07-29': (4.0, 99.3), '2025-08-05': (3.2, 84.5),
    '2026-08-10': (4.8, 99.1)}
STOCK_2546 = {'2026-08-10': 0.12}       # 未反映在股價的股票股利（股／股）
EXT = {10, 17}                          # 由 --extra CSV 提供
FIN = 0.025 / 252                     # ×1.3 系列每日融資成本（與既有資料一致）
BENCH = {1: 18, 2: 20, 3: 21, 4: 22, 5: 23, 6: 15}   # Benchmarks 欄位 -> Strategies 欄位
NCOL_STRAT = 25                       # Date + 24 欄
TOL = 1e-9


def col_values(path, sheet, c, dc=0):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for r in wb[sheet].iter_rows(values_only=True):
        if len(r) > max(c, dc) and isinstance(r[dc], dt.datetime) and isinstance(r[c], (int, float)) and not isinstance(r[c], bool):
            out.setdefault(r[dc].date(), float(r[c]))
    wb.close()
    return out


def sheet_rows(path, sheet, ncol):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = [r[:ncol] for r in wb[sheet].iter_rows(values_only=True)]
    wb.close()
    return rows


def total_return(path, sheet, code):
    """股利再投入日報酬 {日期: r}，r_t ＝（P_t ＋ D_t）／P_{t−1} − 1"""
    rows = sheet_rows(path, sheet, 5)
    num = lambda x: float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else None
    pts = sorted((r[0].date(), num(r[1]), num(r[2]) or 0.0) for r in rows if isinstance(r[0], dt.datetime) and num(r[1]))
    has = {r[0].date() for r in rows if isinstance(r[0], dt.datetime) and num(r[4]) is not None}  # 來源分頁有日報酬的日期（00713 自上市次日起）
    out, warn = {}, []
    for (d0, p0, _), (d, p, dv) in zip(pts, pts[1:]):
        if d not in has:
            continue
        if code == '2546':
            k = d.isoformat()
            g = p / p0 * FIX_2546.get(k, 1.0)
            r = g - 1
            if k in DIV_2546:
                cash, pre = DIV_2546[k]
                r += cash / pre + STOCK_2546.get(k, 0.0) * p / pre
            elif dv:
                r += dv / p0
                warn.append(f'2546 {d} 有股利 {dv} 但不在 DIV_2546 表，暫以現金股利 ÷ 前一日股價計')
            out[d] = r
        else:
            out[d] = (p + dv) / p0 - 1
    for w in warn: print('  ::warning::' + w, flush=True)
    return out


def lev713(path, tr, mode):
    """00713 2x：沿用來源分頁公式（AF 每日再平衡、AQ 無再平衡），標的報酬換成總報酬"""
    rows = sheet_rows(path, '回測(00713還原股價)', 50)
    L, rate = (rows[2][36], rows[2][37]) if mode == 'daily' else (rows[2][47], rows[2][48])
    L, rate = float(L), float(rate)
    out, nav = {}, 1.0
    for d in sorted(tr):
        e = tr[d]
        if mode == 'daily':
            out[d] = L * e - (L - 1) * rate / 252
        else:
            new = (nav + (L - 1)) * (1 + e) - (L - 1) - (L - 1) * rate / 252
            out[d] = new / nav - 1
            nav = new
    return out, L, rate


def read_extra(paths, header):
    """槓桿存股回測平台 CSV → {Strategies 欄位: {日期: r}}，以 B 欄標題比對"""
    import csv
    norm = lambda x: re.sub(r'\s+', ' ', str(x or '')).strip()
    want = {norm(h): j for j, h in enumerate(header) if j in EXT}
    out = {}
    for p in paths:
        with open(p, encoding='utf-8-sig', newline='') as f:
            rows = list(csv.reader(f))
        name = norm(rows[0][1])
        if name not in want:
            raise SystemExit(f'--extra {p} 的 B 欄標題「{name}」對不到 Strategies 的欄位 {sorted(want)}')
        vals = {}
        for r in rows[1:]:
            if len(r) > 1 and re.match(r'\d{4}-\d{2}-\d{2}$', r[0] or '') and r[1] != '':
                vals[dt.date.fromisoformat(r[0])] = float(r[1])
        out[want[name]] = vals
        print(f'  讀取 欄{want[name]:>2} extra     {name} → {len(vals)} 列，最新 {max(vals)}', flush=True)
    return out


def serial(d):
    return (d - dt.date(1899, 12, 30)).days


def fmt(x):
    return '0' if x == 0 else repr(float(x))


class Sources:
    def __init__(self, a):
        paths = {H: a.hybrid, W: a.twn, B: a.barometer}
        self.v = {}
        for j, (k, sh, c) in SRC.items():
            self.v[j] = col_values(paths[k], sh, c)
            print(f'  讀取 欄{j:>2} {k:<9} {sh} [{c}] → {len(self.v[j])} 列，最新 {max(self.v[j])}', flush=True)
        for j, sh in TR_SHEET.items():
            self.v[j] = total_return(a.twn, sh, sh.split()[-2] if sh.startswith('B&H') else '00713')
            print(f'  計算 欄{j:>2} 總報酬    {sh} → {len(self.v[j])} 列，最新 {max(self.v[j])}', flush=True)
        for j, mode in LEV713.items():
            self.v[j], L, rate = lev713(a.twn, self.v[22], mode)
            print(f'  計算 欄{j:>2} 00713 {L:g}x {"每日再平衡" if mode == "daily" else "無再平衡"}（利率 {rate:.2%}）→ {len(self.v[j])} 列', flush=True)
        self.v.update(read_extra(a.extra or [], a.header))
        self.missing_ext = sorted(EXT - set(self.v))
        self.close = col_values(a.stock, 'NASDAQ historical data', 1)
        self.us = sorted(self.close)
        self.us_idx = {d: i for i, d in enumerate(self.us)}
        print(f'  讀取 SPY 收盤 → {len(self.close)} 列，最新 {self.us[-1]}', flush=True)

    def spy(self, d):
        if d not in self.close:
            return 0.0                                    # 美股休市
        i = self.us_idx[d]
        return self.close[d] / self.close[self.us[i - 1]] - 1

    def tail(self, d):
        if d in self.v[TAIL]:
            return self.v[TAIL][d]
        if d in self.close:
            raise KeyError(f'{d} 美股有開盤但 Barometer 沒有 Strategic Tail Risk 報酬')
        return 0.0                                        # 美股休市

    def row(self, d, skip_missing_ext=False):
        r = {}
        for j in list(SRC) + list(TR_SHEET) + list(LEV713) + sorted(EXT):
            if skip_missing_ext and j in self.missing_ext:
                continue
            if j == TAIL:
                r[TAIL] = self.tail(d)
            else:
                if j not in self.v:
                    raise KeyError(f'{d} 欄{j} 沒有來源（請用 --extra 提供槓桿存股回測平台的 CSV）')
                if d not in self.v[j]:
                    raise KeyError(f'{d} 來源缺少欄{j}（{SRC[j][1] if j in SRC else TR_SHEET.get(j, "外部 CSV")}）')
                r[j] = self.v[j][d]
        r[TAIL13] = 1.3 * r[TAIL] - FIN
        r[SPY] = self.spy(d)
        r[SPY13] = 1.3 * r[SPY] - FIN
        r[CASH] = 0.0
        return r

    def latest_common(self):
        lasts = {'hybrid': max(self.v[1]), 'twn': max(self.v[8]), 'barometer': max(self.v[TAIL]), 'stock(SPY)': self.us[-1]}
        for j in EXT:
            if j in self.v: lasts[f'extra(欄{j})'] = max(self.v[j])
        return min(lasts.values()), lasts


def main():
    ap = argparse.ArgumentParser()
    for k in ('target', 'hybrid', 'twn', 'barometer', 'stock', 'output'):
        ap.add_argument('--' + k, required=True)
    ap.add_argument('--summary', default=None)
    ap.add_argument('--check-rows', type=int, default=10)
    ap.add_argument('--extra', action='append', help='槓桿存股回測平台輸出的 CSV（可多次）')
    ap.add_argument('--force', action='store_true', help='驗證不過也照寫（不建議）')
    ap.add_argument('--rebuild', default='', help='以來源改寫「既有列」的指定欄位（逗號分隔的 Strategies 欄位索引，例：2,5,12,14,15）。'
                    '只改來源有該日資料且數值不同的儲存格；欄 14（Barometer）以來源涵蓋日期為限，欄 15 隨欄 14 重算。')
    a = ap.parse_args()

    # 目前檔案的值（用來驗證與找最新日）
    wbt = openpyxl.load_workbook(a.target, read_only=True, data_only=True)
    rows = {}
    a.header = next(wbt['Strategies'].iter_rows(max_row=1, values_only=True))
    if len([h for h in a.header if h is not None]) != NCOL_STRAT:
        raise SystemExit(f'Strategies 欄位數 {len([h for h in a.header if h is not None])} 與腳本設定 {NCOL_STRAT} 不符，請更新 SRC 對照')
    for r in wbt['Strategies'].iter_rows(min_row=2, values_only=True):
        if isinstance(r[0], dt.datetime):
            rows[r[0].date()] = r
    wbt.close()
    last = max(rows)
    print(f'目前最新日 {last}（{len(rows)} 列）', flush=True)

    src = Sources(a)
    cut, lasts = src.latest_common()
    print('各來源最新日：', {k: str(v) for k, v in lasts.items()}, '→ 可更新到', cut)
    # 0) --rebuild：算出「既有列」要被來源改寫的儲存格 {(日期, 欄): 新值}
    rb = {int(x) for x in a.rebuild.split(',') if x.strip()}
    over = {}
    fcell = set()                                     # 公式儲存格（上市前的 RANDBETWEEN 等）不改寫
    if rb:
        xml = zipfile.ZipFile(a.target).read('xl/worksheets/sheet1.xml').decode('utf8')
        for m in re.finditer(r'<row r="\d+"[^>]*>(.*?)</row>', xml):
            dm = re.match(r'<c r="A\d+"[^>]*><v>(\d+)</v>', m.group(1))
            if not dm: continue
            d = dt.date(1899, 12, 30) + dt.timedelta(days=int(dm.group(1)))
            for cm in re.finditer(r'<c r="([A-Z]+)\d+"[^>]*(?<!/)>(?:(?!</c>).)*?<f', m.group(1)):
                fcell.add((d, ord(cm.group(1)) - 65))
    for d in sorted(rows):
        for j in sorted(rb):
            if j == TAIL13:
                if d not in src.v[TAIL]: continue
                x = 1.3 * src.v[TAIL][d] - FIN
            elif j in src.v:
                if d not in src.v[j]: continue
                x = src.v[j][d]
            else:
                raise SystemExit(f'--rebuild 不支援欄 {j}')
            if (d, j) in fcell: continue
            y = rows[d][j]
            if not isinstance(y, (int, float)) or abs(x - y) > TOL:
                over[(d, j)] = x
    if rb:
        cnt = {j: sum(1 for (_, c) in over if c == j) for j in sorted(rb)}
        print('--rebuild 將改寫既有儲存格：', cnt, flush=True)

    new = sorted((d for d in src.v[1] if last < d <= cut), reverse=True)
    if new and src.missing_ext:
        raise SystemExit(f'有 {len(new)} 個新交易日要補，但欄 {src.missing_ext} 沒有來源：請用 --extra 提供槓桿存股回測平台輸出的 CSV')
    if src.missing_ext:
        print(f'  ::warning::欄 {src.missing_ext} 沒有 --extra 來源，本次不驗證、不改寫這些欄位', flush=True)
    if not new and not over:
        msg = f'已是最新（目前 {last}；來源最短到 {cut}：{ {k: str(v) for k, v in lasts.items()} }）'
        print(msg)
        if a.summary: open(a.summary, 'w', encoding='utf8').write(msg + '\n')
        return 10

    # 1) 驗證：最近幾列，來源重算值要等於目前檔案的值（--rebuild 指定的欄位改以來源為準，不在此驗證）
    bad = []
    for d in sorted(rows, reverse=True)[:a.check_rows]:
        try:
            r = src.row(d, skip_missing_ext=True)
        except KeyError as e:
            bad.append(f'{d}: {e}'); continue
        for j, x in r.items():
            if j == CASH or j in rb: continue
            y = rows[d][j]
            if not isinstance(y, (int, float)) or abs(x - y) > TOL:
                bad.append(f'{d} 欄{j}: 檔案={y} 來源={x}')
    if bad:
        print('驗證失敗（來源對照與現有資料不一致）：\n  ' + '\n  '.join(bad[:30]))
        if a.summary: open(a.summary, 'w', encoding='utf8').write('驗證失敗：\n' + '\n'.join(bad[:30]) + '\n')
        if not a.force:
            return 2

    # 2) 組新列
    newvals = {d: src.row(d) for d in new}

    # 3) 改 XML
    n = len(new)
    zin = zipfile.ZipFile(a.target)
    files = {nm: zin.read(nm) for nm in zin.namelist()}
    infos = {i.filename: i for i in zin.infolist()}
    wbxml = files['xl/workbook.xml'].decode('utf8')
    assert wbxml.index('name="Strategies"') < wbxml.index('name="Benchmarks"')

    def shift(xml):
        xml = re.sub(r'<row r="(\d+)"', lambda m: m.group(0) if int(m.group(1)) < 2 else '<row r="%d"' % (int(m.group(1)) + n), xml)
        xml = re.sub(r'<c r="([A-Z]+)(\d+)"', lambda m: m.group(0) if int(m.group(2)) < 2 else '<c r="%s%d"' % (m.group(1), int(m.group(2)) + n), xml)
        xml = re.sub(r'(<f [^>]*?\bref=")([A-Z]+)(\d+)(")', lambda m: '%s%s%d%s' % (m.group(1), m.group(2), int(m.group(3)) + n, m.group(4)), xml)
        xml = re.sub(r'(<f[^>]*>)([^<]*)(</f>)',
                     lambda m: m.group(1) + re.sub(r'([A-Z]+)\$(\d+)', lambda k: '%s$%d' % (k.group(1), int(k.group(2)) + n), m.group(2)) + m.group(3), xml)
        return xml

    def new_rows(old2, mapping):
        m = re.match(r'<row r="2"([^>]*)>', old2)
        sty = lambda at: (re.search(r's="(\d+)"', at).group(1) if 's="' in at else '0')
        cells = [(c, sty(at), e) for c, at, e in re.findall(r'<c r="([A-Z]+)2"((?: [a-z]+="[^"]*")*)\s*(/?)>', old2)]
        out = []
        for k, d in enumerate(new):
            r, v, parts = 2 + k, newvals[d], []
            for col, st, empty in cells:
                ci = ord(col) - 65
                if ci == 0:
                    parts.append('<c r="A%d" s="%s"><v>%d</v></c>' % (r, st, serial(d)))
                elif empty:
                    parts.append('<c r="%s%d" s="%s"/>' % (col, r, st))
                else:
                    parts.append('<c r="%s%d" s="%s"><v>%s</v></c>' % (col, r, st, fmt(mapping(v, ci))))
            out.append('<row r="%d"%s>%s</row>' % (r, m.group(1), ''.join(parts)))
        return ''.join(out)

    BENCH_INV = {v: k for k, v in BENCH.items()}      # Strategies 欄 -> Benchmarks 欄

    def patch_existing(xml, colmap):
        """colmap: {欄位索引: {日期: 新值}}；以日期序號找列，只替換該儲存格的 <v>。"""
        rowof = {}
        for m in re.finditer(r'<row r="(\d+)"[^>]*><c r="A\d+"[^>]*><v>(\d+)</v>', xml):
            rowof[int(m.group(2))] = int(m.group(1))
        for ci, dv in colmap.items():
            L = chr(65 + ci)
            for d, x in dv.items():
                r = rowof[serial(d)]
                pat = re.compile(r'<c r="%s%d"((?: [a-z]+="[^"]*")*)\s*(?:/>|>(.*?)</c>)' % (L, r))
                def sub(m):
                    assert '<f' not in (m.group(2) or ''), f'{L}{r}（{d}）是公式儲存格，不改寫'
                    st = re.search(r' s="\d+"', m.group(1))
                    return '<c r="%s%d"%s t="n"><v>%s</v></c>' % (L, r, st.group(0) if st else '', fmt(x))
                xml, k = pat.subn(sub, xml, count=1)
                assert k == 1, f'找不到可改寫的儲存格 {L}{r}（{d}）'
        return xml

    strat_map, bench_map = {}, {}
    for (d, j), x in over.items():
        strat_map.setdefault(j, {})[d] = x
        if j in BENCH_INV: bench_map.setdefault(BENCH_INV[j], {})[d] = x

    for sheet, mapping in (('xl/worksheets/sheet1.xml', lambda v, ci: v[ci]),
                           ('xl/worksheets/sheet2.xml', lambda v, ci: v[BENCH[ci]])):
        xml = files[sheet].decode('utf8')
        xml = patch_existing(xml, strat_map if sheet.endswith('sheet1.xml') else bench_map)
        old2 = re.search(r'<row r="2".*?</row>', xml).group(0)
        sh = shift(xml)
        i = sh.index('<row r="%d"' % (2 + n))
        sh = sh[:i] + new_rows(old2, mapping) + sh[i:]
        sh = re.sub(r'<dimension ref="A1:([A-Z]+)(\d+)"/>', lambda m: '<dimension ref="A1:%s%d"/>' % (m.group(1), int(m.group(2)) + n), sh)
        files[sheet] = sh.encode('utf8')
    if 'xl/calcChain.xml' in files:
        files['xl/calcChain.xml'] = re.sub(r'(<c r="[A-Z]+)(\d+)(" i="6")', lambda m: '%s%d%s' % (m.group(1), int(m.group(2)) + n, m.group(3)),
                                           files['xl/calcChain.xml'].decode('utf8')).encode('utf8')
    with zipfile.ZipFile(a.output, 'w', zipfile.ZIP_DEFLATED) as zo:
        for nm in zin.namelist():
            zo.writestr(infos[nm], files[nm], compress_type=zipfile.ZIP_DEFLATED)

    # 4) 寫完驗證：舊列逐格不變、日期嚴格遞減、新列等於來源
    A_ = openpyxl.load_workbook(a.target, data_only=True)
    B_ = openpyxl.load_workbook(a.output, data_only=True)
    for sn in ('Strategies', 'Benchmarks'):
        x, y = A_[sn], B_[sn]
        assert y.max_row == x.max_row + n, f'{sn} 列數不對'
        for r in range(2, x.max_row + 1):
            dkey = x.cell(r, 1).value.date() if isinstance(x.cell(r, 1).value, dt.datetime) else None
            for c in range(1, x.max_column + 1):
                sc = (c - 1) if sn == 'Strategies' else BENCH.get(c - 1)
                want = over.get((dkey, sc)) if (dkey and sc is not None) else None
                got = y.cell(r + n, c).value
                if want is not None:
                    if abs(got - want) > 1e-12:
                        raise SystemExit(f'改寫值不符：{sn} R{r}C{c}')
                elif x.cell(r, c).value != got:
                    raise SystemExit(f'舊資料被改到：{sn} R{r}C{c}')
        ds = [y.cell(r, 1).value for r in range(2, y.max_row + 1) if y.cell(r, 1).value is not None]
        assert all(ds[i] > ds[i + 1] for i in range(len(ds) - 1)), f'{sn} 日期未遞減'
    fa = openpyxl.load_workbook(a.target)['Strategies']; fb = openpyxl.load_workbook(a.output)['Strategies']
    nf = sum(1 for row in fa.iter_rows() for c in row if hasattr(c.value, 'text'))
    nf2 = sum(1 for row in fb.iter_rows() for c in row if hasattr(c.value, 'text'))
    assert nf == nf2, '陣列公式數量改變'
    for k, d in enumerate(new):
        for j, x in newvals[d].items():
            assert abs(B_['Strategies'].cell(2 + k, j + 1).value - x) < 1e-12
    chg = ''.join(f'  改寫欄{j}：{c} 格\n' for j, c in sorted(cnt.items())) if rb else ''
    if n:
        msg = (chg + f'已補 {n} 個交易日：{new[-1]} ~ {new[0]}（原最新 {last}）\n'
               f'各來源最新日：{ {k: str(v) for k, v in lasts.items()} }\n'
               + ''.join(f'  {d}  Hybrid IV {newvals[d][1]:+.2%}  Hybrid III {newvals[d][2]:+.2%}  Tail {newvals[d][TAIL]:+.2%}  SPY {newvals[d][SPY]:+.2%}\n' for d in new))
    else:
        msg = chg + f'沒有新日期（目前最新 {last}），只改寫既有儲存格。\n'
    print(msg)
    if a.summary: open(a.summary, 'w', encoding='utf8').write(msg)
    return 0


if __name__ == '__main__':
    sys.exit(main())
