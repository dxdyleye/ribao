# -*- coding: utf-8 -*-
"""D84/D87：“两热”疫情清零扫尾专项 —— 扫尾清零文件读取 + 扫尾格式整合表生成。

原「BI+ADI整合表」按《全省“两热”疫情清零扫尾蚊媒密度监测情况》格式输出（13 列）：

    个案(病种) | 个案(姓名) | 感染地类别 | 市 | 区县 | 镇街 | 监测区域 |
    报卡日期 | 报卡后第N天 | ADI | BI | 灭蚊烟片发放率（%） | 灭蚊烟片点燃率（%）

规则（D84/D85/D86/D87）：
- “个案”拆两列：**病种**（相同病种纵向合并单元格）+ **病例姓名**（脱敏：三字→姓*名、两字→姓*）；
- **感染地类别** ← 源数据“输入/本地疫情”：**只有“境外输入”写“境外输入”，其余一律写“本地”**（D89）；
- **监测区域** ← 防控区类型（核心区/警戒区）；**同一病例的监测点含核心区与警戒区时分别成行**，
  各自在该防控区内取 ADI、BI 最高值（格式同参考表中“杨*”的核心区/警戒区两行）；
- 市 ← 地市；区县 ← 显示口径（去“市/县/区”，东莞/中山“市辖区”记“/”）；镇街 ← 街道；
- 报卡日期 ← 该个案距输入监测日期最近的末例病例报告时间（无末例取首例），格式 M/D；
- 报卡后第N天 = 输入监测日期 − 报卡日期 + 1（报卡当天算第 1 天），**一律按输入日期重算**；
- 只保留 报卡后第N天 ≤ 5 的数据；
- 发放率/点燃率：无数据填“/”（扫尾文件同镇街有值时取文件值）；
- 与扫尾文件重复（同一 市/区县/镇街）时以扫尾文件为准；
- 排序：病种（基孔肯雅热 → 登革热 → 其他）→ 报卡后第N天（降序）→ 原有排序
  （地市固定顺序 → 区县 → 镇街 → 姓名）。
"""
import re

import pandas as pd

from . import config as C

# 内部列
RAW_COLS = ['个案病种', '个案姓名', '感染地类别', '市', '区县', '镇街', '监测区域',
            '报卡日期', '报卡后第N天', 'ADI', 'BI',
            '灭蚊烟片发放率（%）', '灭蚊烟片点燃率（%）']
# 输出列（前两列在参考 Word 中都叫“个案”，Excel 里保留两列同名）
OUT_COLS = ['个案', '个案', '感染地类别', '市', '区县', '镇街', '监测区域',
            '报卡日期', '报卡后第N天', 'ADI', 'BI',
            '灭蚊烟片发放率（%）', '灭蚊烟片点燃率（%）']
# 隐藏列（不进 Excel，供统计 Word 用：社区/村居、区县全称）
HL_COLS = ['_社区', '_区县全']
_NA = ('', '/', '-', 'nan', 'NaN', 'None')
MAX_DAY = 5                                       # 只统计 报卡后第N天 ≤ 5
DISEASE_ORDER = {'基孔肯雅热': 0, '登革热': 1}      # 病种排序：基孔肯雅热 → 登革热 → 其他
OLN_INFECT = '境外输入'          # 只有“境外输入”保留，其余一律“本地”


def _s(v):
    return '' if v is None or (isinstance(v, float) and v != v) else str(v).strip()


def mask_case_name(name):
    """病例姓名脱敏 —— 三字 → 姓*名（李*三）；两字 → 姓*（李*）；更长 → 姓*末字。"""
    s = _s(name)
    if not s:
        return ''
    out = []
    for part in re.split(r'[、,，/]', s):
        p = part.strip()
        if not p:
            continue
        n = len(p)
        if n == 1:
            out.append(p)
        elif n == 2:
            out.append(p[0] + '*')
        elif n == 3:
            out.append(p[0] + '*' + p[2])
        else:
            out.append(p[0] + '*' + p[-1])
    return '、'.join(out)


def infect_category(v):
    """感染地类别：**只有“境外输入”写“境外输入”，其余（本地疫情/省内市外输入/省外输入/
    轨迹涉及/外市疫情/空值）一律写“本地”**（D89）。"""
    s = _s(v)
    return OLN_INFECT if s == OLN_INFECT else '本地'



def disp_district(v):
    """区县显示口径：去末尾 市/县/区；**东莞/中山“市辖区”（含 -、/、空）→ “-”**（D91）。"""
    s = _s(v)
    if s in _NA or s == '市辖区':
        return '-'
    s = s.rstrip('市县区')
    return s if s else '-'


def match_district(v):
    """匹配用区县键：'-'、'/'、'市辖区'、空 统一为空串（东莞/中山只按 市+镇街 匹配）。"""
    d = disp_district(v)
    return '' if d == '-' else d


def norm_key(city, district, street):
    """(市, 区县, 镇街) 归一键：市去“市”；东莞/中山的区县视为空（只按市+镇街匹配）。"""
    c = _s(city)
    if c.endswith('市'):
        c = c[:-1]
    return (c, match_district(district), _s(street))


def _fmt_md(d):
    return '%d/%d' % (d.month, d.day)


def _parse_md(text, target_date):
    """把“M/D”还原成日期（年份取输入日期所在年；落在输入日期之后则回退一年）。"""
    m = re.match(r'^\s*(\d{1,2})\s*[/／-]\s*(\d{1,2})\s*$', str(text or ''))
    if not m:
        return None
    import datetime as _dt
    month, day = int(m.group(1)), int(m.group(2))
    try:
        d = _dt.date(target_date.year, month, day)
    except ValueError:
        return None
    if (d - target_date).days > 0:
        try:
            d = _dt.date(target_date.year - 1, month, day)
        except ValueError:
            return None
    return d


def read_sweep_docx(path):
    """读取扫尾清零 Word 表格 → DataFrame（列 = RAW_COLS）。

    兼容两种表头：
    - 13 列（参考《全省“两热”疫情清零扫尾蚊媒密度监测情况》）：个案|个案|感染地类别|市|区县|镇街|
      监测区域|报卡日期|报卡后第N天|ADI|BI|发放率|点燃率（按表头名定位）；
    - 11 列（旧版）：个案|个案|市|区县|镇街|报卡日期|报卡后第N天|ADI|BI|发放率|点燃率
      （感染地类别留空、监测区域默认“核心区”）。
    """
    from docx import Document
    from .pipeline import ProcessingError
    try:
        doc = Document(path)
    except Exception as e:
        raise ProcessingError('读取扫尾清零文件失败（%s）：\n%s' % (e, path))
    if not doc.tables:
        raise ProcessingError('扫尾清零文件中未找到表格：\n%s' % path)
    tb = doc.tables[0]
    rows = [[c.text.strip() for c in r.cells] for r in tb.rows]
    if not rows:
        return pd.DataFrame(columns=RAW_COLS)
    hdr = rows[0]

    def idx(name, default=-1):
        try:
            return hdr.index(name)
        except ValueError:
            return default

    if '监测区域' in hdr or '感染地类别' in hdr:        # 13 列布局
        pos = {'个案病种': 0, '个案姓名': 1,
               '感染地类别': idx('感染地类别'), '市': idx('市'), '区县': idx('区县'),
               '镇街': idx('镇街'), '监测区域': idx('监测区域'),
               '报卡日期': idx('报卡日期'), '报卡后第N天': idx('报卡后第N天'),
               'ADI': idx('ADI'), 'BI': idx('BI'),
               '灭蚊烟片发放率（%）': idx('灭蚊烟片发放率（%）'),
               '灭蚊烟片点燃率（%）': idx('灭蚊烟片点燃率（%）')}
    else:                                              # 11 列旧布局
        pos = {'个案病种': 0, '个案姓名': 1, '感染地类别': -1, '市': 2, '区县': 3, '镇街': 4,
               '监测区域': -1, '报卡日期': 5, '报卡后第N天': 6, 'ADI': 7, 'BI': 8,
               '灭蚊烟片发放率（%）': 9, '灭蚊烟片点燃率（%）': 10}

    data = []
    for r in rows[1:]:
        if not any(r):
            continue

        def get(name):
            i = pos.get(name, -1)
            return r[i] if 0 <= i < len(r) else ''

        rec = {k: get(k) for k in RAW_COLS}
        rec['感染地类别'] = infect_category(rec['感染地类别'])
        rec['监测区域'] = _s(rec['监测区域']) or '核心区'
        rec['区县'] = disp_district(rec['区县'])
        data.append(rec)
    return pd.DataFrame(data, columns=RAW_COLS)


def drop_late_filled(df, target_date, col='填报时间'):
    """D92：只保留“填报时间”不晚于输入日期当天 24:00 的记录。

    总库是滚动导出，事后补录（如次日补填的 12/15 数据）的记录会串进历史日期；
    官方当日的《清零扫尾蚊媒密度监测情况》用的是当天已有的数据，故按填报时间过滤。
    填报时间为空/无法解析的记录一律保留。
    """
    if df is None or df.empty or col not in df.columns:
        return df
    t = pd.to_datetime(df[col], errors='coerce')
    cut = pd.Timestamp(target_date) + pd.Timedelta(days=1)
    keep = t.isna() | (t < cut)
    return df[keep].reset_index(drop=True)


def build_sweep_table(base, target_date):
    """由基础数据集生成扫尾格式整合表（我方数据部分），列 = RAW_COLS。"""
    if base is None or base.empty or C.COL_CASE_NAME not in base.columns:
        return pd.DataFrame(columns=RAW_COLS + HL_COLS)
    df = drop_late_filled(base.copy(), target_date)
    tgt = pd.Timestamp(target_date)
    method = df[C.COL_METHOD].astype(str)
    val = pd.to_numeric(df[C.COL_VALUE], errors='coerce')
    first = pd.to_datetime(df[C.COL_FIRST_CASE], errors='coerce')
    last = pd.to_datetime(df[C.COL_LAST_CASE], errors='coerce')
    disease = df[C.COL_DISEASE].astype(str) if C.COL_DISEASE in df.columns else None
    infect = df['输入/本地疫情'].astype(str) if '输入/本地疫情' in df.columns else None

    area_keys, comms, draws = [], [], []
    for i in range(len(df)):
        k = norm_key(df['地市'].iat[i], df['区县'].iat[i], df['街道'].iat[i])
        area_keys.append(k + (_s(df[C.COL_TYPE].iat[i]),))     # (市,区县,镇街,监测区域)
        comms.append(_s(df[C.COL_COMMUNITY].iat[i]))
        draws.append(_s(df['区县'].iat[i]))

    # 各 (镇街, 监测区域) 的 ADI / BI 最高值。
    # BI 取值口径（D92，与主流程 _bi_ssi_pipeline 一致）：有同键 BI 行时取 BI 最大值，
    # 同键 SSI×2 < 5 忽略、≥ 5 才与原 BI 取大者；无同键 BI 行时用 SSI×2 换算值。
    adi_max, bi_max, ssi_max = {}, {}, {}
    for i, ak in enumerate(area_keys):
        v = val.iat[i]
        if pd.isna(v):
            continue
        m = method.iat[i]
        if m == C.METHOD_ADI:
            adi_max[ak] = max(adi_max.get(ak, float('-inf')), float(v))
        elif m == C.METHOD_SSI:
            ssi_max[ak] = max(ssi_max.get(ak, float('-inf')), float(v) * 2)
        elif m == C.METHOD_BI:
            bi_max[ak] = max(bi_max.get(ak, float('-inf')), float(v))
    for ak, s in ssi_max.items():
        if ak in bi_max:
            if s >= 5:
                bi_max[ak] = max(bi_max[ak], s)
        else:
            bi_max[ak] = s

    order, dates, cats, comm_of, draw_of = [], {}, {}, {}, {}
    for i, ak in enumerate(area_keys):
        dn = _s(disease.iat[i]) if disease is not None else ''
        nm = _s(df[C.COL_CASE_NAME].iat[i])
        g = ak + (dn, nm)
        if g not in dates:
            dates[g] = []
            order.append(g)
            cats[g] = ''
            comm_of[g] = comms[i]
            draw_of[g] = draws[i]
        dates[g].append((last.iat[i], first.iat[i]))
        if not cats[g] and infect is not None:
            c = infect_category(infect.iat[i])
            if c and c != '/':
                cats[g] = c

    rows = []
    for g in order:
        cand = [t for t, _ in dates[g] if pd.notna(t)] or [t for _, t in dates[g] if pd.notna(t)]
        if cand:
            pick = min(cand, key=lambda t: abs((t - tgt).days))
            md, n_day = _fmt_md(pick.date()), int((tgt - pick).days) + 1
        else:
            md, n_day = '/', '/'
        adi, bi = adi_max.get(g[:4]), bi_max.get(g[:4])
        rows.append({
            '个案病种': g[4], '个案姓名': mask_case_name(g[5]),
            '感染地类别': cats[g] or '本地',
            '市': g[0], '区县': g[1] if g[1] else '-', '镇街': g[2],
            '监测区域': g[3],
            '报卡日期': md, '报卡后第N天': n_day,
            'ADI': round(adi, 1) if adi is not None else '/',
            'BI': round(bi, 1) if bi is not None else '/',
            '灭蚊烟片发放率（%）': '/', '灭蚊烟片点燃率（%）': '/',
            '_社区': comm_of.get(g, ''), '_区县全': draw_of.get(g, ''),
        })
    return pd.DataFrame(rows, columns=RAW_COLS + HL_COLS)


def merge_sweep(ours, sweep_df):
    """合并我方表与扫尾文件 —— 同一 (市, 区县, 镇街) 以扫尾文件为准。"""
    if sweep_df is None or sweep_df.empty:
        return ours
    sw = sweep_df.copy()
    sw_keys = {norm_key(r['市'], r['区县'], r['镇街']) for _, r in sw.iterrows()}
    kept = [r for _, r in ours.iterrows()
            if norm_key(r['市'], r['区县'], r['镇街']) not in sw_keys]
    out = pd.DataFrame(kept, columns=RAW_COLS) if kept else pd.DataFrame(columns=RAW_COLS)
    # 扫尾文件没有“感染地类别”时，用我方同 (市,区县,镇街,姓名) 的类别回填
    cat_map = {}
    for _, r in ours.iterrows():
        c = _s(r.get('感染地类别'))
        if c and c != '/':
            cat_map.setdefault((norm_key(r['市'], r['区县'], r['镇街']), _s(r['个案姓名'])), c)
    if not sw.empty:
        sw = sw.copy()
        for i in range(len(sw)):
            if _s(sw['感染地类别'].iat[i]) in ('', '/'):
                k = (norm_key(sw['市'].iat[i], sw['区县'].iat[i], sw['镇街'].iat[i]),
                     _s(sw['个案姓名'].iat[i]))
                if k in cat_map:
                    sw['感染地类别'].iat[i] = cat_map[k]
    return pd.concat([out, sw[RAW_COLS]], ignore_index=True)


def merge_final(report, total):
    """D90：合并「报卡信息表」与「总库表」——同一病例（病种+姓名+市+区县+镇街+监测区域）
    以**报卡信息为准**（报卡表的行取代总库表的同键行）。"""
    cols = RAW_COLS + HL_COLS
    if report is None or report.empty:
        rep = pd.DataFrame(columns=cols)
    else:
        rep = report.copy()
    if total is None or total.empty:
        tot = pd.DataFrame(columns=cols)
    else:
        tot = total.copy()
    for df in (rep, tot):
        for c in cols:
            if c not in df.columns:
                df[c] = ''

    def _key(r):
        return (_s(r['个案病种']), _s(r['个案姓名']), _s(r['市']), _s(r['区县']),
                _s(r['镇街']), _s(r['监测区域']))

    def _surname(name):
        """姓名首字（姓）；脱敏名如“梁*伟”“梁*某”的姓都是首字。"""
        s = _s(name)
        return s[0] if s else ''

    # 报卡表同一病例（病种+姓名+市+区县+镇街）的报卡日期/第N天，覆盖总库表同病例的所有行
    # （报卡日期以病例信息表的“订正终审日期”为准，总库表的首例/末例时间不覆盖它，D92）
    day_map = {}
    for _, r in rep.iterrows():
        k = _key(r)[:5]
        day_map.setdefault(k, (_s(r['报卡日期']), r['报卡后第N天']))
        day_map.setdefault((k[0], mask_case_name(k[1])) + k[2:],
                           (_s(r['报卡日期']), r['报卡后第N天']))

    keep = []
    rep_keys = {_key(r) for _, r in rep.iterrows()}
    # 总库源数据的姓名常已脱敏（如“梁嘉某”），与报卡表“梁*伟”同人不同写法 →
    # 再按 (病种, 姓, 市, 区县, 镇街, 监测区域) 判为同一病例（D92），以报卡表为准
    rep_sk = {(_key(r)[0], _surname(r['个案姓名'])) + _key(r)[2:] for _, r in rep.iterrows()}
    for _, r in tot.iterrows():
        k = _key(r)
        if k in rep_keys:
            continue
        # 姓名列可能因源数据本身已脱敏（如“曹某荣”→“曹*荣”）而与报卡表一致，故按 mask 后比较
        alt = (k[0], mask_case_name(r['个案姓名']), k[2], k[3], k[4], k[5])
        if alt in rep_keys:
            continue
        if (k[0], _surname(r['个案姓名'])) + k[2:] in rep_sk:
            continue
        hit = day_map.get(k[:5]) or day_map.get(alt[:5])
        if hit and hit[0]:
            r = r.copy()
            r['报卡日期'], r['报卡后第N天'] = hit[0], hit[1]
        keep.append(r)
    out = pd.concat([rep[cols], pd.DataFrame(keep, columns=cols)], ignore_index=True)
    return out


def recompute_days(table, target_date):
    """报卡后第N天 = 输入监测日期 − 报卡日期 + 1（报卡当天算第 1 天），一律重算。"""
    if table is None or table.empty:
        return table
    t = table.copy()
    for i in range(len(t)):
        d = _parse_md(t['报卡日期'].iat[i], target_date)
        if d is not None:
            t['报卡日期'].iat[i] = _fmt_md(d)
            t['报卡后第N天'].iat[i] = int((target_date - d).days) + 1
    return t


def filter_by_day(table, max_day=MAX_DAY):
    """只保留“报卡后第N天 ≤ max_day（默认 5）”的数据。"""
    if table is None or table.empty:
        return table
    t = table.copy()
    d = pd.to_numeric(t['报卡后第N天'], errors='coerce')
    return t[d.notna() & (d <= max_day)].reset_index(drop=True)


def sort_sweep(table):
    """排序：病种（基孔肯雅热→登革热→其他）→ 报卡后第N天（降序）→ 原有排序。"""
    if table is None or table.empty:
        return table

    def gbk(s):
        try:
            return str(s).encode('gbk').hex()
        except UnicodeEncodeError:
            return str(s)

    t = table.copy()
    t['_dis'] = t['个案病种'].map(lambda v: DISEASE_ORDER.get(_s(v), 2))
    t['_day'] = -pd.to_numeric(t['报卡后第N天'], errors='coerce').fillna(0)
    t['_c'] = t['市'].map(lambda v: C.CITY_INDEX.get(str(v), 99))
    for col, src in (('_d', '区县'), ('_s', '镇街'), ('_n', '个案姓名')):
        t[col] = t[src].map(gbk)
    # 同一病例内部：核心区 → 警戒区（与原一览表“社区内类型排序”一致）
    t['_a'] = t['监测区域'].map(lambda v: {'核心区': 0, '警戒区': 1}.get(_s(v), 2))
    t = t.sort_values(['_dis', '_day', '_c', '_d', '_s', '_n', '_a'], kind='stable') \
         .drop(columns=['_dis', '_day', '_c', '_d', '_s', '_n', '_a']).reset_index(drop=True)
    return t[RAW_COLS + HL_COLS]


def to_output(table):
    """内部列 → 输出列（前两列都叫“个案”：病种、姓名）。"""
    if table is None or table.empty:
        return pd.DataFrame(columns=OUT_COLS)
    out = table[RAW_COLS].reset_index(drop=True).copy()
    out.columns = OUT_COLS
    return out
