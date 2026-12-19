#!/usr/bin/env python3
"""每週更新 multi_strategy_data.xlsx：把「所有來源都已有資料」的新交易日補在 Strategies / Benchmarks 兩張表的最上方。

來源（皆為私有 repo 的產出檔）
  --hybrid     backtest-weekly-update@data  00631L_00635U_MARSVRS_Hybrid.xlsx        (Hybrid IV/III/II/Hybrid、VIX+BTD、60MA、00631L、00635U)
  --twn        backtest-weekly-update@data  台股波動率輪換策略回測__TWN_Stocks_VIX_Strategy_.xlsx (631L/Cash、00713、2546、2330、0050)
  --barometer  volatility-thermometer-model Volatility_Barometer_model.xlsx          (Strategic Tail Risk)
  --stock      stock-data-collection@data   Stock_data_collection.xlsx                (SPY 收盤價 → SPY、SPY 1.3x)

規則
  * 新增日期 = Hybrid 檔裡「大於目前最新日、且 ≤ 各來源最新日的最小值」的交易日（來源更新進度不一，取最短的那個）。
  * 直接改 xlsx 的 XML：既有儲存格（含 T 欄 RANDBETWEEN 公式的快取值）逐字不動，只把列號下移、補新列。
  * 寫入前會用目前檔案最近 --check-rows 列驗證每個欄位的來源對照沒有跑掉，對不上就中止（exit 2）。
結束碼：0 有更新並已輸出；10 已是最新；2 驗證失敗；其他為錯誤。
"""
import argparse, copy, datetime as dt, re, sys, zipfile
import openpyxl

# ── 欄位對照：Strategies 欄位索引(0=Date) -> (來源key, 工作表, 欄位索引0-based) ─────────────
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
    9: (W, '回測(00713還原股價)', 31),
    10: (W, '回測(00713還原股價)', 42),
    11: (W, 'B&H 2546', 2),
    12: (W, 'B&H 2546 (還原股價)', 4),
    14: (B, 'VTS (Strategic Tail Risk)', 40),
    16: (H, 'Backtest(631L-635U Hybrid III)', 16),
    17: (H, 'Backtest(631L-635U Hybrid III)', 10),
    18: (W, 'B&H 2330 (還原股價)', 4),
    19: (W, 'B&H 0050 (還原股價)', 4),
    20: (W, '回測(00713還原股價)', 4),
}
# 衍生欄位：13 = SPY×1.3、15 = Tail×1.3、21 = SPY、22 = Cash
FIN = 0.025 / 252                     # ×1.3 系列每日融資成本（與既有資料一致）
BENCH = {1: 16, 2: 18, 3: 19, 4: 20, 5: 21, 6: 14}   # Benchmarks 欄位 -> Strategies 欄位
NCOL_STRAT = 23                       # Date + 22 欄
TOL = 1e-9


def col_values(path, sheet, c, dc=0):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for r in wb[sheet].iter_rows(values_only=True):
        if len(r) > max(c, dc) and isinstance(r[dc], dt.datetime) and isinstance(r[c], (int, float)) and not isinstance(r[c], bool):
            out.setdefault(r[dc].date(), float(r[c]))
    wb.close()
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
        if d in self.v[14]:
            return self.v[14][d]
        if d in self.close:
            raise KeyError(f'{d} 美股有開盤但 Barometer 沒有 Strategic Tail Risk 報酬')
        return 0.0                                        # 美股休市

    def row(self, d):
        r = {}
        for j in SRC:
            if j == 14:
                r[14] = self.tail(d)
            else:
                if d not in self.v[j]:
                    raise KeyError(f'{d} 來源缺少欄{j}（{SRC[j][1]}）')
                r[j] = self.v[j][d]
        r[15] = 1.3 * r[14] - FIN
        r[21] = self.spy(d)
        r[13] = 1.3 * r[21] - FIN
        r[22] = 0.0
        return r

    def latest_common(self):
        lasts = {'hybrid': max(self.v[1]), 'twn': max(self.v[8]), 'barometer': max(self.v[14]), 'stock(SPY)': self.us[-1]}
        return min(lasts.values()), lasts


def main():
    ap = argparse.ArgumentParser()
    for k in ('target', 'hybrid', 'twn', 'barometer', 'stock', 'output'):
        ap.add_argument('--' + k, required=True)
    ap.add_argument('--summary', default=None)
    ap.add_argument('--check-rows', type=int, default=10)
    ap.add_argument('--force', action='store_true', help='驗證不過也照寫（不建議）')
    ap.add_argument('--rebuild', default='', help='以來源改寫「既有列」的指定欄位（逗號分隔的 Strategies 欄位索引，例：2,5,12,14,15）。'
                    '只改來源有該日資料且數值不同的儲存格；欄 14（Barometer）以來源涵蓋日期為限，欄 15 隨欄 14 重算。')
    a = ap.parse_args()

    # 目前檔案的值（用來驗證與找最新日）
    wbt = openpyxl.load_workbook(a.target, read_only=True, data_only=True)
    rows = {}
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
    for d in sorted(rows):
        for j in sorted(rb):
            if j == 15:
                if d not in src.v[14]: continue
                x = 1.3 * src.v[14][d] - FIN
            elif j == 14:
                if d not in src.v[14]: continue
                x = src.v[14][d]
            elif j in SRC:
                if d not in src.v[j]: continue
                x = src.v[j][d]
            else:
                raise SystemExit(f'--rebuild 不支援欄 {j}')
            y = rows[d][j]
            if not isinstance(y, (int, float)) or abs(x - y) > TOL:
                over[(d, j)] = x
    if rb:
        cnt = {j: sum(1 for (_, c) in over if c == j) for j in sorted(rb)}
        print('--rebuild 將改寫既有儲存格：', cnt, flush=True)

    new = sorted((d for d in src.v[1] if last < d <= cut), reverse=True)
    if not new and not over:
        msg = f'已是最新（目前 {last}；來源最短到 {cut}：{ {k: str(v) for k, v in lasts.items()} }）'
        print(msg)
        if a.summary: open(a.summary, 'w', encoding='utf8').write(msg + '\n')
        return 10

    # 1) 驗證：最近幾列，來源重算值要等於目前檔案的值（--rebuild 指定的欄位改以來源為準，不在此驗證）
    bad = []
    for d in sorted(rows, reverse=True)[:a.check_rows]:
        try:
            r = src.row(d)
        except KeyError as e:
            bad.append(f'{d}: {e}'); continue
        for j, x in r.items():
            if j == 22 or j in rb: continue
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
        cells = re.findall(r'<c r="([A-Z]+)2" s="(\d+)"(/?)>', old2)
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
                pat = re.compile(r'(<c r="%s%d"(?: s="\d+")?>)<v>[^<]*</v>' % (L, r))
                xml, k = pat.subn(lambda m: m.group(1) + '<v>%s</v>' % fmt(x), xml)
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
               + ''.join(f'  {d}  Hybrid IV {newvals[d][1]:+.2%}  Hybrid III {newvals[d][2]:+.2%}  Tail {newvals[d][14]:+.2%}  SPY {newvals[d][21]:+.2%}\n' for d in new))
    else:
        msg = chg + f'沒有新日期（目前最新 {last}），只改寫既有儲存格。\n'
    print(msg)
    if a.summary: open(a.summary, 'w', encoding='utf8').write(msg)
    return 0


if __name__ == '__main__':
    sys.exit(main())
