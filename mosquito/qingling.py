# -*- coding: utf-8 -*-
"""D90：“两热”清零扫尾 —— 清零扫尾 Excel 读取 + 病例信息（姓名/住址/订正终审日期）报卡表构建。

流程（D90）：
1. 读入「清零扫尾 Excel」（如 (清零扫尾-广州)清零扫尾-广州.xlsx）→ 逐条监测记录；
2. 读入 GUI 右侧“病例信息表”（姓名 / 住址 / 订正终审日期）；
3. **按住址优先匹配**扫尾 Excel（同街道、监测时间不晚于输入日期中取最近一次）；
   匹配不到再回退到**总库**同日同街道/同姓名记录；
   仍匹配不到的写入「情况说明」；
4. 得到「BI+ADI整合表-报卡信息」；另按原流程由总库得到「BI+ADI整合表-总库」；
5. 两表合并为最终「BI+ADI整合表」，同一病例（病种+姓名+市+区县+镇街+监测区域）以**报卡信息为准**。
"""
import re

import pandas as pd

from . import config as C
from .parser import parse_location

CASES_COLS = ['姓名', '住址', '订正终审日期']          # GUI 右侧病例信息表列名
QL_COLS = ['地市', '区县', '区县全', '街道', '社区', '监测地址', '监测区域',
           '监测时间', '疫点第几天', 'ADI', 'BI', '发放率', '点燃率']
STREET_RE = re.compile(r'^(.+?(?:街道|镇|乡))')
_DATE_TIME_RE = re.compile(r'(\d{4})\s*[-/年]\s*(\d{1,2})\s*[-/月]\s*(\d{1,2})')


def _s(v):
    return '' if v is None or (isinstance(v, float) and v != v) else str(v).strip()


def street_of(addr):
    """从住址中取出“XX街道/XX镇/XX乡”；取不到返回 ''。"""
    s = _s(addr)
    parsed = parse_location(s)
    tail = parsed[2] if parsed else s
    m = STREET_RE.match(tail or '')
    return m.group(1) if m else ''


def parse_case_date(text):
    """解析“订正终审日期”（如 2026/12/14 21:19 或 2026-12-14）→ datetime.date。"""
    m = _DATE_TIME_RE.search(_s(text))
    if not m:
        return None
    import datetime as _dt
    try:
        return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def parse_cases(text):
    """把 GUI 粘贴的多行文本解析为病例表（姓名 / 住址 / 订正终审日期）。

    每行以制表符或 ≥2 个空格分隔三列；忽略空行与表头行。
    """
    rows = []
    for line in str(text or '').splitlines():
        line = line.strip()
        if not line:
            continue
        parts = [p.strip() for p in re.split(r'\t+|\s{2,}', line) if p.strip()]
        if len(parts) < 3:
            parts = [p.strip() for p in re.split(r'\t+', line) if p.strip()]
        if len(parts) < 3:
            continue
        name, addr, date = parts[0], parts[1], ' '.join(parts[2:])
        if name in ('姓名', '') or addr == '住址':
            continue
        rows.append({'姓名': name, '住址': addr, '订正终审日期': date})
    return pd.DataFrame(rows, columns=CASES_COLS)


def _num(v):
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return None


def _bi_from_total(v):
    """'总BI值（自动计算）' 形如 '4.84(3/62)'、'0(0/24)' → 取前面的数值。"""
    s = _s(v)
    m = re.match(r'^\s*([0-9]+(?:\.[0-9]+)?)', s)
    return float(m.group(1)) if m else None


def _r1(v):
    from .pipeline import round1
    return round1(float(v)) if v is not None else '/'


def _rate(v):
    from .pipeline import round1
    x = _num(v)
    return round1(x) if x is not None else '/'


def read_qingling_excel(path):
    """读取清零扫尾 Excel → DataFrame（列 = QL_COLS）。"""
    from .pipeline import ProcessingError
    try:
        df = pd.read_excel(path)
    except Exception as e:
        raise ProcessingError('读取扫尾清零 Excel 失败（%s）：\n%s' % (e, path))
    need = ['地市-区/县/市-街道/乡/镇', '社区/村居', '防控区类型', '监测时间（年/月/日）']
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise ProcessingError('扫尾清零 Excel 缺少必需列：' + '、'.join(missing))
    rows = []
    for _, r in df.iterrows():
        loc = _s(r.get('地市-区/县/市-街道/乡/镇'))
        if not loc:
            continue
        p = parse_location(loc)
        if not p:
            continue
        city, dist_raw, street_full = p
        m = STREET_RE.match(street_full or '')
        street = m.group(1) if m else street_full
        t = pd.to_datetime(r.get('监测时间（年/月/日）'), errors='coerce')
        rows.append({
            '地市': city,
            '区县': ('-' if (not dist_raw or dist_raw == '市辖区') else dist_raw.rstrip('市县区') or '-'),
            '区县全': dist_raw or '',
            '街道': street,
            '社区': _s(r.get('社区/村居')),
            '监测地址': _s(r.get('监测地址')),
            '监测区域': _s(r.get('防控区类型')) or '核心区',
            '监测时间': (t.date() if pd.notna(t) else None),
            '疫点第几天': _num(r.get('该疫点监测第几天')),
            'ADI': _r1(_num(r.get('ADI值（自动计算）'))),
            'BI': _r1(_bi_from_total(r.get('总BI值（自动计算）'))),
            '发放率': _rate(r.get('灭蚊烟片派发率（自动计算）')),
            '点燃率': _rate(r.get('烟片点燃率（自动计算）')),
        })
    return pd.DataFrame(rows, columns=QL_COLS)


def _match_qingling(ql, city, dist_raw, street, target_date):
    """按住址（市+区县+街道）匹配扫尾 Excel —— **只取监测时间等于输入日期的记录**（D92）。

    官方日报中的发放率/点燃率只在“当天扫尾清零记录”里出现；同一镇街更早日期的扫尾记录
    不参与匹配（否则历史日期会被旧记录的值覆盖），匹配不到时回退到总库同日数据。
    """
    if ql is None or ql.empty:
        return ql
    sub = ql[ql['监测时间'].map(lambda d: d is not None and d == target_date)]
    if not sub.empty and city:
        sub2 = sub[sub['地市'] == city]
        if not sub2.empty:
            sub = sub2
    if street:
        # 住址里有明确街道时必须同街道匹配（不退回区县，避免把别的街道错配上）
        cand = sub[sub['街道'] == street]
    elif dist_raw:
        # 住址里没有街道（如“东源县县城美的城…”）才按区县匹配
        cand = sub[sub['区县全'] == dist_raw]
    else:
        # 街道、区县都取不到（如“东莞市东莞本地樟木头富达1路…”）→ 不做匹配，
        # 否则会错配到当日任意一条扫尾记录（D92）
        cand = sub.iloc[0:0]
    return cand


def _match_total(base, name, city, dist_raw, street, target_date):
    """回退匹配总库：同日、姓名一致优先，其次同街道（只看当天及之前填报的记录，D92）。"""
    if base is None or base.empty:
        return base
    from .sweep import drop_late_filled
    base = drop_late_filled(base, target_date)
    t = pd.to_datetime(base[C.COL_TIME], errors='coerce').dt.date
    sub = base[t == target_date]
    if sub.empty:
        return sub
    if C.COL_CASE_NAME in sub.columns:
        hit = sub[sub[C.COL_CASE_NAME].astype(str).str.strip() == name]
        if not hit.empty:
            return hit
    if street:
        hit = sub[sub['街道'].astype(str) == street]
        if not hit.empty:
            return hit
    return sub.iloc[0:0]


def _disease_for(name, street, base, target_date):
    """病种：优先取总库同姓名记录；其次同街道记录；最后取当日总库众数。"""
    if base is None or base.empty or C.COL_DISEASE not in base.columns:
        return ''
    t = pd.to_datetime(base[C.COL_TIME], errors='coerce').dt.date
    day = base[t == target_date]
    if C.COL_CASE_NAME in day.columns:
        hit = day[day[C.COL_CASE_NAME].astype(str).str.strip() == name]
        if not hit.empty:
            return _s(hit[C.COL_DISEASE].iloc[0])
    if street:
        hit = day[day['街道'].astype(str) == street]
        if not hit.empty:
            return _s(hit[C.COL_DISEASE].iloc[0])
    if day.empty:
        return ''
    vc = day[C.COL_DISEASE].astype(str).value_counts()
    return _s(vc.index[0]) if len(vc) else ''


def build_case_report(cases, ql, base, target_date, mask_name):
    """D90：由病例信息生成「报卡信息表」+「情况说明」。

    返回 (报卡表 DataFrame（列同 sweep.RAW_COLS + _社区/_区县全）, 情况说明 DataFrame)。
    """
    from .sweep import RAW_COLS, HL_COLS, _fmt_md
    from . import config as C2
    out_rows, notes = [], []
    if cases is None or cases.empty:
        return (pd.DataFrame(columns=RAW_COLS + HL_COLS), pd.DataFrame(columns=['姓名', '住址', '订正终审日期', '说明']))

    for _, c in cases.iterrows():
        name = _s(c['姓名'])
        addr = _s(c['住址'])
        rdate = parse_case_date(c['订正终审日期'])
        parsed = parse_location(addr)
        city = parsed[0] if parsed else ''
        dist_raw = parsed[1] if parsed else ''
        street = street_of(addr)
        reason = None
        matched = _match_qingling(ql, city, dist_raw, street, target_date)
        source = '扫尾清零表'
        if matched is None or matched.empty:
            matched = _match_total(base, name, city, dist_raw, street, target_date)
            source = '总库'
        if matched is None or matched.empty:
            loc_txt = (city or '') + (street or '')
            if not loc_txt:                      # 住址无法解析出市/街道时，直接给出住址片段
                loc_txt = addr[:24] + ('…' if len(addr) > 24 else '')
            notes.append({'姓名': name, '住址': addr,
                          '订正终审日期': _s(c['订正终审日期']),
                          '说明': '未匹配到监测数据：扫尾清零表与总库在 %s 均无该住址（%s）的监测记录'
                                  % (target_date, loc_txt)})
            continue
        # 按监测区域分别汇总（核心区/警戒区各一行，取该区域 ADI/BI 最高值）
        if source == '扫尾清零表':
            grp = matched
            areas = list(dict.fromkeys(grp['监测区域']))
        else:
            grp = matched
            areas = list(dict.fromkeys(grp[C.COL_TYPE].astype(str)))
        for area in areas:
            if source == '扫尾清零表':
                sub = grp[grp['监测区域'] == area]
                adi = max([x for x in sub['ADI'].map(_num) if x is not None] or [None]) \
                    if len(sub) else None
                bi = max([x for x in sub['BI'].map(_num) if x is not None] or [None]) \
                    if len(sub) else None
                rate = sub['发放率'].iloc[0] if len(sub) else '/'
                light = sub['点燃率'].iloc[0] if len(sub) else '/'
                comm = _s(sub['社区'].iloc[0]) if len(sub) else ''
                d_city = _s(sub['地市'].iloc[0]) if len(sub) else city
                d_dist = _s(sub['区县'].iloc[0]) if len(sub) else '/'
                d_street = _s(sub['街道'].iloc[0]) if len(sub) else street
            else:
                sub = grp[grp[C.COL_TYPE].astype(str) == area]
                vals = pd.to_numeric(sub[C.COL_VALUE], errors='coerce')
                meth = sub[C.COL_METHOD].astype(str)
                adi_vals, bi_vals, ssi_vals = [], [], []
                for v, m in zip(vals, meth):
                    if pd.isna(v):
                        continue
                    if m == C2.METHOD_ADI:
                        adi_vals.append(float(v))
                    elif m == C2.METHOD_BI:
                        bi_vals.append(float(v))
                    elif m == C2.METHOD_SSI:
                        ssi_vals.append(float(v) * 2)
                adi = max(adi_vals) if adi_vals else None
                # BI 口径（D92，同主流程）：有 BI 行取 BI 最大值；SSI×2 ≥ 5 才参与取大者；
                # 无 BI 行时用 SSI×2 换算值
                if bi_vals:
                    bi = max(bi_vals)
                    if ssi_vals and max(ssi_vals) >= 5:
                        bi = max(bi, max(ssi_vals))
                else:
                    bi = max(ssi_vals) if ssi_vals else None
                rate, light = '/', '/'
                comm = _s(sub[C.COL_COMMUNITY].iloc[0]) if len(sub) else ''
                d_city = _s(sub['地市'].iloc[0]) if len(sub) else city
                d_dist = _s(sub['区县'].iloc[0]) if len(sub) else '-'
                d_dist = '-' if (not d_dist or d_dist == '市辖区') else (d_dist.rstrip('市县区') or '-')
                d_street = _s(sub['街道'].iloc[0]) if len(sub) else street
            rdate_eff = rdate
            if rdate_eff is None:
                # 订正终审日期缺失时退回：该病例记录的末例/首例病例报告时间
                sub_t = matched
                tcol = [x for x in (C.COL_LAST_CASE, C.COL_FIRST_CASE) if x in sub_t.columns]
                ref = None
                for tc in tcol:
                    vals = pd.to_datetime(sub_t[tc], errors='coerce').dropna()
                    if len(vals):
                        ref = vals.max().date()
                        break
                rdate_eff = ref
            if rdate_eff is None:
                md, n_day = '/', '/'
            else:
                md, n_day = _fmt_md(rdate_eff), (target_date - rdate_eff).days + 1
            out_rows.append({
                '个案病种': _disease_for(name, street, base, target_date),
                '个案姓名': mask_name(name),
                '感染地类别': '本地',
                '市': d_city, '区县': d_dist, '镇街': d_street, '监测区域': area,
                '报卡日期': md, '报卡后第N天': n_day,
                'ADI': _r1(adi), 'BI': _r1(bi),
                '灭蚊烟片发放率（%）': rate, '灭蚊烟片点燃率（%）': light,
                '_社区': comm, '_区县全': dist_raw or '',
            })
    rep = pd.DataFrame(out_rows, columns=RAW_COLS + HL_COLS)
    note = pd.DataFrame(notes, columns=['姓名', '住址', '订正终审日期', '说明'])
    return rep, note
