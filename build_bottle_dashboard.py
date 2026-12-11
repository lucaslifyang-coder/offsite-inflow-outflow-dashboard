# -*- coding: utf-8 -*-
"""Build 2026 YTD 1-11 scan-rate dashboard HTML (bottle + case modes)."""
from __future__ import annotations

import json
import re
import shutil
import sqlite3
import tempfile
import time
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parent
DB = BASE / "扫码主档.db"
MAP_XLSX = BASE / "匹配" / "Mapping.xlsx"
SPEC_XLSX = BASE / "匹配" / "特殊规格 1码对应的最小包装数量.xlsx"
SO_XLSX = BASE / "2026 SCP Sell out.xlsx"
SO25_XLSX = BASE / "2025年扫码数据" / "2025 SCP Sell out.xlsx"
SCAN25_XLSX = BASE / "2025年扫码数据" / "2025 FY--精准度升级_箱码计数.xlsx"
SCAN24_XLSX = BASE / "2024年扫码数据" / "2024 FY.xlsx"
OUT = BASE / "本地异地扫码率看板_2026YTD1-11.html"
MISS_XLSX = BASE / "未匹配名单_2026YTD1-11.xlsx"
SRC_HTML = BASE / "本地异地扫码率看板.html"

EMPTY = "(空)"


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


def pulse(label, n, every=250_000):
    if n and n % every == 0:
        log(f"  {label} {n:,}")


def fnum(v, default=0.0):
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if not s or s.startswith("#"):
        return default
    try:
        return float(s)
    except ValueError:
        return default


def nz(v, default=EMPTY):
    if v is None:
        return default
    s = str(v).strip()
    return s if s else default


def box_ok(v):
    s = "" if v is None else str(v).strip()
    if s.startswith("'"):
        s = s[1:].strip()
    if not s or s == EMPTY:
        return ""
    return s


def mat_key(v):
    if v is None:
        return ""
    s = str(v).strip().replace("'", "").replace(",", "")
    if s.endswith(".0"):
        s = s[:-2]
    if s.replace(".", "", 1).isdigit():
        s = s.lstrip("0") or "0"
    return s


def short_prov(v):
    s = nz(v)
    if s == EMPTY:
        return s
    for suf in ("维吾尔自治区", "壮族自治区", "回族自治区", "特别行政区", "自治区", "省", "市"):
        if s.endswith(suf) and len(s) > len(suf):
            return s[: -len(suf)]
    return s


def spec_to_en(v):
    s = nz(v, "")
    if not s:
        return ""
    s = (
        s.replace("毫升", "ml")
        .replace("千克", "kg")
        .replace("公斤", "kg")
        .replace("千升", "KL")
        .replace("公升", "L")
        .replace("升", "L")
        .replace("克", "g")
    )
    s = s.replace(" ", "")
    return s


def spec_to_cn(v):
    s = nz(v, "")
    if not s:
        return EMPTY
    m = re.match(r"^([0-9.]+)\s*(ml|g|kg|l)\b", s, re.I)
    if not m:
        return s
    num, u = m.group(1), m.group(2).lower()
    try:
        f = float(num)
        num = str(int(f)) if f == int(f) else str(f)
    except ValueError:
        pass
    um = {"ml": "毫升", "g": "克", "kg": "千克", "l": "升"}
    return num + um.get(u, u)


def gfm_norm(v):
    s = nz(v, "")
    return "甲A" if s == "甲A" else EMPTY


def pick_map(rows, rg=None):
    """Mapping 第一行总价>0。总价为空或 0 视为没命中，交给产品+规格。不按 GTM 拆 Channel/G2M。"""
    if not rows:
        return None
    for r in rows:
        if r.get("price", 0) > 0:
            return r
    return None


def xlsx(path):
    try:
        return openpyxl.load_workbook(path, data_only=True)
    except PermissionError:
        dst = Path(tempfile.gettempdir()) / path.name
        shutil.copy2(path, dst)
        return openpyxl.load_workbook(dst, data_only=True)


def load_mapping():
    wb = xlsx(MAP_XLSX)
    ws = wb["Mapping"]
    by_mat = defaultdict(list)
    by_ps = defaultdict(list)
    by_ps_rec = defaultdict(list)
    for row in ws.iter_rows(min_row=2, values_only=True):
        mk = mat_key(row[1])
        rec = {
            "bu": nz(row[2], ""),
            "brand": nz(row[5]),
            "spec": nz(row[6]),
            "price": fnum(row[12]),
            "qty": fnum(row[17]),
            "gfm": gfm_norm(row[13]),
            "me": nz(row[14]),
        }
        if mk and rec["price"] > 0:
            by_mat[mk].append(rec)
        specs = [rec["spec"], nz(row[7], ""), nz(row[8], "")]
        seen = set()
        for raw_sp in specs:
            if not raw_sp or raw_sp == EMPTY or raw_sp in seen:
                continue
            seen.add(raw_sp)
            for sp in (raw_sp, spec_to_cn(raw_sp), spec_to_en(raw_sp)):
                if not sp or sp == EMPTY:
                    continue
                by_ps[(rec["brand"], sp)].append(rec["qty"])
                by_ps_rec[(rec["brand"], sp)].append(rec)
    rgmap = {}
    for row in wb["大区匹配"].iter_rows(min_row=2, values_only=True):
        en, cn = row[1], row[2]
        if en and cn:
            rgmap[str(en).strip()] = str(cn).strip()
    wb.close()
    ps_qty = {k: Counter(v).most_common(1)[0][0] for k, v in by_ps.items() if v}
    return by_mat, ps_qty, by_ps_rec, rgmap


def load_special():
    wb = xlsx(SPEC_XLSX)
    nmap = {}
    for row in wb.active.iter_rows(min_row=2, values_only=True):
        p, s, n = row[1], row[2], row[3]
        if p and s and n:
            nmap[(str(p).strip(), spec_to_en(s))] = float(n)
    wb.close()
    return nmap


def bottle_n(nmap, prod, spec):
    return nmap.get((prod, spec_to_en(spec)), 1.0)


def ot_norm(v):
    s = nz(v)
    return s if s in ("2026", "2025", "未扫码") else "未扫码"


def py_norm(v):
    s = "" if v is None else str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    if not s or s in (EMPTY, "None", "nan", "未知"):
        return EMPTY
    if s in ("是", "Y", "y", "1", "true", "True", "YES", "Yes"):
        return "是"
    if s in ("否", "N", "n", "0", "false", "False", "NO", "No"):
        return "否"
    return s


def pick_ps(by_ps_rec, prod, spec, rg):
    for key in ((prod, spec), (prod, spec_to_cn(spec)), (prod, spec_to_en(spec))):
        rows = by_ps_rec.get(key)
        if rows:
            return pick_map(rows, rg)
    return None


# ---- 产品性质：甲类 / 乙类 / 其他（按产品名+规格，不用 Mapping GFM）----
PN_JIA, PN_YI, PN_OTHER = "甲类", "乙类", "其他"
PN_LABELS = (PN_JIA, PN_YI, PN_OTHER)
PN_OTHER_SPECS = defaultdict(set)  # 银法利/拿敌稳/露娜森 图表外规格
_PN_CACHE = {}

_PN_JIA_ALL = {
    "福安稳", "露娜美", "好事达", "路富达", "路富达金标", "拜线危",
    "益立升", "赢露威", "好收美", "德沃清", "保得", "保速龙", "帕达速",
    "安必果", "安必花", "安必可", "安必能", "安必腾", "安必腾白标", "安必腾金标",
    "安必行", "安必壮", "安海乐", "安海龙", "安益收",
    "沃福星", "沃家润", "沃来旺", "沃茂荣", "沃兆",
}
_PN_YI_ALL = {
    "福满康",
    "稳腾", "安泰生", "康帅妥", "拜华腾", "金麦斯",
    "露娜清", "菜美",
    "安必神", "击活", "法利无霜",
    "敌杀死", "稳特", "亩速特", "帕瑞速", "极显", "艾美乐", "特速乐",
    "高巧", "丰可期", "卓润", "欧古德", "奥拜瑞", "西万通",
    "洁佑加", "垦多", "垦收", "心马", "爱玉优", "瑞丰荣", "除可盼", "麦友莱", "世玛",
    "拜田丰", "福达兴", "农思它",
    "农达", "达迈",
}
_PN_SPLIT_JIA = {
    "银法利": {"250ml", "900ml", "500ml", "750ml", "850ml", "800ml", "950ml", "10l"},
    "拿敌稳": {"500g", "200g", "150g", "160g", "1kg", "5kg", "10kg"},
    "露娜森": {"40ml", "50ml", "80ml", "90ml", "30ml", "500ml", "5l"},
    "露娜润": {"50ml", "80ml", "100ml", "500ml", "1l", "5l"},
    "亩旺特": {"1l"},
}
_PN_SPLIT_YI = {
    "银法利": {"25ml", "100ml", "1l", "5l"},
    "拿敌稳": {"5g", "100g"},
    "露娜森": {"10ml", "100ml"},
    "露娜润": {"10ml", "4l", "10l"},
}
_PN_SPLIT_UNKNOWN_OTHER = {"银法利", "拿敌稳", "露娜森", "露娜润"}


def prod_nature_key(prod):
    s = nz(prod, "")
    if not s or s == EMPTY:
        return ""
    s = re.sub(r"[\s\u3000·・.。]", "", s)
    return s.translate(str.maketrans({
        "（": "", "）": "", "(": "", ")": "",
        "【": "", "】": "", "[": "", "]": "",
    }))


def spec_canon(spec):
    """规格归一：500ML/500毫升→500ml，1Kg/1千克→1kg，10L/10升→10l。解不出返回 None。"""
    raw = spec_to_en(spec)
    if not raw:
        return None
    m = re.match(r"^([0-9]+(?:\.[0-9]+)?)(ml|kg|g|l)", raw, re.I)
    if not m:
        return None
    num, u = m.group(1), m.group(2).lower()
    try:
        f = float(num)
        if f == int(f):
            num = str(int(f))
    except ValueError:
        pass
    return num + u


def prod_nature(prod, spec, track=True):
    """产品性质：甲类 / 乙类 / 其他。只看产品名+规格，不用 Mapping GFM/甲A。"""
    k = (prod, spec)
    hit = _PN_CACHE.get(k)
    if hit is not None:
        return hit
    nk = prod_nature_key(prod)
    if nk.startswith("路富达") or nk in _PN_JIA_ALL:
        val = PN_JIA
    elif nk in _PN_SPLIT_JIA:
        can = spec_canon(spec)
        if can and can in _PN_SPLIT_JIA[nk]:
            val = PN_JIA
        elif nk == "亩旺特":
            val = PN_YI
        elif can and can in _PN_SPLIT_YI.get(nk, ()):
            val = PN_YI
        else:
            val = PN_OTHER
            if track and nk in ("银法利", "拿敌稳", "露娜森"):
                PN_OTHER_SPECS[nk].add(nz(spec, ""))
    elif nk in _PN_YI_ALL or nk.startswith("艾美乐"):
        val = PN_YI
    else:
        val = PN_OTHER
    _PN_CACHE[k] = val
    return val


def pn_map_from_named(*rowlists):
    m = {}
    for rows in rowlists:
        for r in rows:
            p, s = r.get("p"), r.get("s")
            if p is None:
                continue
            m[f"{p}\t{s}"] = r.get("pn") or prod_nature(p, s)
    return m


def pn_map_from_encoded(*encs):
    m = {}
    for enc in encs:
        if not enc:
            continue
        d = enc.get("dict") or {}
        rows = enc.get("rows") or []
        if "p" not in d or "s" not in d:
            continue
        keys = [k for k in d.keys() if k != "scp"]
        try:
            pi, si = keys.index("p"), keys.index("s")
        except ValueError:
            continue
        for r in rows:
            p, s = d["p"][r[pi]], d["s"][r[si]]
            m[f"{p}\t{s}"] = prod_nature(p, s)
    return m


def log_pn_other_specs():
    if not PN_OTHER_SPECS:
        log("产品性质 银法利/拿敌稳/露娜森 无图表外规格")
        return
    for p, specs in sorted(PN_OTHER_SPECS.items()):
        log(f"产品性质 {p} 图表外规格→其他: {sorted(specs, key=str)}")


def check_prod_nature():
    cases = [
        ("银法利", "10L", PN_JIA), ("银法利", "250ml", PN_JIA), ("银法利", "500ML", PN_JIA),
        ("银法利", "25ml", PN_YI), ("银法利", "1L", PN_YI), ("银法利", "200ml", PN_OTHER),
        ("拿敌稳", "1Kg", PN_JIA), ("拿敌稳", "160G WG75", PN_JIA), ("拿敌稳", "5g", PN_YI),
        ("拿敌稳", "50g", PN_OTHER),
        ("露娜森", "500ml", PN_JIA), ("露娜森", "10ml", PN_YI), ("露娜森", "20ml", PN_OTHER),
        ("露娜润", "50ml", PN_JIA), ("露娜润", "10ml", PN_YI), ("露娜润", "4L", PN_YI),
        ("亩旺特", "1L", PN_JIA), ("亩旺特", "5L", PN_YI), ("亩旺特", "10ml", PN_YI),
        ("路富达金标", "100ML", PN_JIA), ("路富达（金标）", "4L", PN_JIA),
        ("安必腾（白标）", "1L", PN_JIA), ("福安稳", "1L", PN_JIA), ("赢露威", "1L", PN_JIA), ("保得", "1L", PN_JIA),
        ("福满康", "xxx", PN_YI), ("康帅妥", "1L", PN_YI), ("安必神", "1L", PN_YI),
        ("击活", "1L", PN_YI), ("帕瑞速", "1L", PN_YI), ("极显", "1L", PN_YI),
        ("卓润", "1L", PN_YI), ("西万通", "1L", PN_YI),
        ("菜美", "5L", PN_YI), ("菜美(富)", "500ML", PN_OTHER), ("金装菜美", "500ML", PN_OTHER),
        ("艾美乐 WG", "100G", PN_YI), ("洁佑加", "1L", PN_YI), ("洁佑加助剂", "1L", PN_OTHER),
        ("普力克", "20ml", PN_OTHER),
    ]
    bad = [(p, s, exp, prod_nature(p, s, track=False)) for p, s, exp in cases
           if prod_nature(p, s, track=False) != exp]
    if bad:
        raise SystemExit("prod_nature 自检失败: " + str(bad))
    PN_OTHER_SPECS.clear()
    log("prod_nature 自检通过")


def new_miss():
    return defaultdict(lambda: [0, 0.0])  # (mat, prod, spec) -> [记录数, 消耗件数]


def add_miss(miss, mat, prod, spec, pcs=0.0):
    if miss is None:
        return
    m = miss[(mat, prod, spec)]
    m[0] += 1
    m[1] += pcs


def miss_reason(by_ps_rec, mat, prod, spec):
    a = "无物料号" if not mat else "物料号不在Mapping或总价为0"
    hit = any(by_ps_rec.get(k) for k in ((prod, spec), (prod, spec_to_cn(spec)), (prod, spec_to_en(spec))))
    b = "产品+规格在Mapping但总价为0" if hit else "产品+规格不在Mapping"
    return a + "；" + b


def write_unmatched(sheets, by_ps_rec):
    """sheets: [(sheet名, miss, 记录单位, 是否消耗)]"""
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "汇总"
    ws0.append(["来源", "未匹配记录数", "未匹配品项数(物料号+产品+规格)", "未匹配消耗件数"])
    for name, miss, unit, is_cons in sheets:
        ws0.append([
            name, sum(v[0] for v in miss.values()), len(miss),
            round(sum(v[1] for v in miss.values()), 4) if is_cons else None,
        ])
        ws = wb.create_sheet(name)
        head = ["物料号", "产品名", "产品规格", "未匹配原因", f"未匹配记录数({unit})"]
        if is_cons:
            head.append("消耗件数")
        ws.append(head)
        for (mat, prod, spec), v in sorted(miss.items(), key=lambda kv: -kv[1][0]):
            r = [mat or EMPTY, prod, spec, miss_reason(by_ps_rec, mat, prod, spec), v[0]]
            if is_cons:
                r.append(round(v[1], 4))
            ws.append(r)
        ws.freeze_panes = "A2"
        for col, w in zip("ABCDEF", (14, 28, 14, 44, 18, 12)):
            ws.column_dimensions[col].width = w
    ws0.column_dimensions["A"].width = 16
    for col in "BCD":
        ws0.column_dimensions[col].width = 22
    out = MISS_XLSX
    try:
        wb.save(out)
    except PermissionError:
        out = MISS_XLSX.with_name(MISS_XLSX.stem + "_new.xlsx")
        wb.save(out)
    log(f"wrote unmatched {out}")


def xlsx_ro(path):
    try:
        return openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        dst = Path(tempfile.gettempdir()) / path.name
        shutil.copy2(path, dst)
        return openpyxl.load_workbook(dst, read_only=True, data_only=True)


def load_scan(by_mat, ps_qty, nmap, by_ps_rec=None, miss=None):
    con = sqlite3.connect(f"file:{DB.as_posix()}?mode=ro", uri=True)
    con.execute("PRAGMA temp_store=MEMORY")
    sql = """
    SELECT 条码, 箱码, 物料号, 产品名, 产品规格, SCP大区, SCP地区, 查询省,
           SCP出货年, 本地or异地, 报备情况, 微信ID情况, 是否上一年已出现
    FROM (
      SELECT 条码, 箱码, 物料号, 产品名, 产品规格, SCP大区, SCP地区, 查询省,
             SCP出货年, 本地or异地, 报备情况, 微信ID情况, 是否上一年已出现,
             ROW_NUMBER() OVER (
               PARTITION BY 条码, 本地or异地
               ORDER BY 查询日期, id
             ) rn
      FROM data_analysis
      WHERE 月份_分析>='2026-01' AND 月份_分析<='2026-11'
        AND IFNULL(SCP出货年,'')<>'2024'
        AND 条码 IS NOT NULL AND TRIM(条码)<>''
    ) WHERE rn=1
    """
    scan = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])  # loc, rem, locBot, remBot
    remote, local = [], []
    unmatched = 0
    n = 0
    loc_amt = rem_amt = 0.0
    loc_bot = rem_bot = 0
    uniq = set()
    log("  SQL 去重中（可能停几分钟，属正常）")
    for row in con.execute(sql):
        n += 1
        if n == 1:
            log("  已出第一行，正在汇总")
        pulse("已处理瓶", n)
        uniq.add(row[0])
        box, mat, prod, spec = nz(row[1], ""), mat_key(row[2]), nz(row[3]), nz(row[4])
        if box.startswith("'"):
            box = box[1:]
        rg, ar, pv = nz(row[5]), nz(row[6]), nz(row[7])
        ot = ot_norm(row[8])
        locflag = row[9] == "异地"
        ba = "有" if row[10] else "无"
        wx = "异常" if row[11] == "微信ID异常" else "正常"
        py = py_norm(row[12])
        rec = pick_map(by_mat.get(mat, []), rg) if mat else None
        if rec is None and by_ps_rec:
            rec = pick_ps(by_ps_rec, prod, spec, rg)
        qty = rec["qty"] if rec and rec["qty"] else ps_qty.get((prod, spec), 0)
        price = rec["price"] if rec else 0.0
        gfm = rec["gfm"] if rec else gfm_norm(None)
        nv = bottle_n(nmap, prod, spec)
        if not rec:
            unmatched += 1
            add_miss(miss, mat, prod, spec)
        unit_k = (price / qty / 1000.0 * nv) if qty else 0.0
        key = (rg, ar, pv, ot, gfm, prod, spec, ba, wx, py, "2026")
        codes = (qty / nv) if qty else None
        std = (codes * 0.1) if codes else None
        tup = (box, rg, ar, pv, ot, gfm, prod, spec, ba, wx, py, round(unit_k, 6), codes, std, "2026")
        if locflag:
            scan[key][1] += unit_k
            scan[key][3] += 1
            rem_amt += unit_k
            rem_bot += 1
            remote.append(tup)
        else:
            scan[key][0] += unit_k
            scan[key][2] += 1
            loc_amt += unit_k
            loc_bot += 1
            local.append(tup)
    con.close()
    rows = []
    for k, v in scan.items():
        rows.append({
            "rg": k[0], "ar": k[1], "pv": k[2], "ot": k[3], "gfm": k[4],
            "p": k[5], "s": k[6], "ba": k[7], "wx": k[8], "py": k[9], "sy": k[10],
            "loc": round(v[0], 6), "rem": round(v[1], 6),
            "locBot": v[2], "remBot": v[3],
        })
    meta = {
        "bottles": n, "unique": len(uniq), "unmatched": unmatched,
        "loc_amt": loc_amt, "rem_amt": rem_amt,
        "loc_bot": loc_bot, "rem_bot": rem_bot,
        "remote_n": len(remote), "local_n": len(local),
    }
    return rows, remote, local, meta


def pack_scan(scan):
    rows = []
    for k, v in scan.items():
        rows.append({
            "rg": k[0], "ar": k[1], "pv": k[2], "ot": k[3], "gfm": k[4],
            "p": k[5], "s": k[6], "ba": k[7], "wx": k[8], "py": k[9], "sy": k[10],
            "loc": round(v[0], 6), "rem": round(v[1], 6),
            "locBot": v[2], "remBot": v[3],
        })
    return rows


def load_scan_case(by_mat, ps_qty, nmap, by_ps_rec=None, miss=None):
    con = sqlite3.connect(f"file:{DB.as_posix()}?mode=ro", uri=True)
    con.execute("PRAGMA temp_store=MEMORY")
    sql = """
    WITH base AS (
      SELECT 条码, 箱码, 物料号, 产品名, 产品规格, SCP大区, SCP地区, 查询省,
             SCP出货年, 本地or异地, 报备情况, 微信ID情况, 是否上一年已出现, 查询日期, id
      FROM data_analysis
      WHERE 月份_分析>='2026-01' AND 月份_分析<='2026-11'
        AND IFNULL(SCP出货年,'')<>'2024'
        AND 箱码 IS NOT NULL AND TRIM(TRIM(箱码), '''')<>''
        AND 条码 IS NOT NULL AND TRIM(条码)<>''
    ),
    bots AS (
      SELECT 箱码, 本地or异地, COUNT(DISTINCT 条码) AS bots
      FROM base
      GROUP BY 箱码, 本地or异地
    )
    SELECT r.箱码, r.物料号, r.产品名, r.产品规格, r.SCP大区, r.SCP地区, r.查询省,
           r.SCP出货年, r.本地or异地, r.报备情况, r.微信ID情况, r.是否上一年已出现, b.bots
    FROM (
      SELECT 箱码, 物料号, 产品名, 产品规格, SCP大区, SCP地区, 查询省,
             SCP出货年, 本地or异地, 报备情况, 微信ID情况, 是否上一年已出现,
             ROW_NUMBER() OVER (
               PARTITION BY 箱码, 本地or异地
               ORDER BY 查询日期, id
             ) rn
      FROM base
    ) r
    JOIN bots b ON r.箱码=b.箱码 AND r.本地or异地=b.本地or异地
    WHERE r.rn=1
    """
    scan = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    remote, local = [], []
    unmatched = 0
    n = 0
    loc_amt = rem_amt = 0.0
    loc_bot = rem_bot = 0
    uniq = set()
    log("  SQL 按箱去重中（可能停几分钟，属正常）")
    for row in con.execute(sql):
        box = box_ok(row[0])
        if not box:
            continue
        n += 1
        if n == 1:
            log("  已出第一行，正在汇总")
        pulse("已处理箱", n)
        uniq.add(box)
        mat, prod, spec = mat_key(row[1]), nz(row[2]), nz(row[3])
        rg, ar, pv = nz(row[4]), nz(row[5]), nz(row[6])
        ot = ot_norm(row[7])
        locflag = row[8] == "异地"
        ba = "有" if row[9] else "无"
        wx = "异常" if row[10] == "微信ID异常" else "正常"
        py = py_norm(row[11])
        bots = int(row[12] or 0)
        rec = pick_map(by_mat.get(mat, []), rg) if mat else None
        if rec is None and by_ps_rec:
            rec = pick_ps(by_ps_rec, prod, spec, rg)
        qty = rec["qty"] if rec and rec["qty"] else ps_qty.get((prod, spec), 0)
        price = rec["price"] if rec else 0.0
        gfm = rec["gfm"] if rec else gfm_norm(None)
        nv = bottle_n(nmap, prod, spec)
        if not rec:
            unmatched += 1
            add_miss(miss, mat, prod, spec)
        unit_k = (price / 1000.0) if price else 0.0
        key = (rg, ar, pv, ot, gfm, prod, spec, ba, wx, py, "2026")
        codes = (qty / nv) if qty else None
        std = (codes * 0.1) if codes else None
        tup = (box, rg, ar, pv, ot, gfm, prod, spec, ba, wx, py, round(unit_k, 6), codes, std, "2026", bots)
        if locflag:
            scan[key][1] += unit_k
            scan[key][3] += 1
            rem_amt += unit_k
            rem_bot += 1
            remote.append(tup)
        else:
            scan[key][0] += unit_k
            scan[key][2] += 1
            loc_amt += unit_k
            loc_bot += 1
            local.append(tup)
    con.close()
    meta = {
        "cases": n, "unique": len(uniq), "unmatched": unmatched,
        "loc_amt": loc_amt, "rem_amt": rem_amt,
        "loc_bot": loc_bot, "rem_bot": rem_bot,
        "remote_n": len(remote), "local_n": len(local),
    }
    return pack_scan(scan), remote, local, meta


def load_scan_2025(by_ps_rec, nmap, miss=None, cmiss=None):
    wb = xlsx_ro(SCAN25_XLSX)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(it)]
    ix = {h: i for i, h in enumerate(header)}
    best = {}
    best_case = {}
    bots_case = defaultdict(set)
    raw_n = 0
    log("  读 2025 扫码 Excel")
    for row in it:
        raw_n += 1
        pulse("已读 2025 行", raw_n, 200_000)
        ot = nz(row[ix["SCP出货年"]], "")
        if ot == "2024":
            continue
        code = nz(row[ix["条码"]], "")
        if not code or code == EMPTY:
            continue
        loc = nz(row[ix["本地or异地"]])
        dt = str(row[ix["查询日期"]] or "")
        k = (code, loc)
        prev = best.get(k)
        if prev is None or dt < prev[0]:
            best[k] = (dt, row)
        box = box_ok(row[ix["箱码"]])
        if box:
            ck = (box, loc)
            prevc = best_case.get(ck)
            if prevc is None or dt < prevc[0]:
                best_case[ck] = (dt, row)
            bots_case[ck].add(code)
    wb.close()
    log(f"  2025 Excel {raw_n:,} 行读完，开始按瓶汇总")
    scan = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    remote, local = [], []
    unmatched = 0
    loc_amt = rem_amt = 0.0
    loc_bot = rem_bot = 0
    uniq = set()
    for (code, loc), (_dt, row) in best.items():
        uniq.add(code)
        box = nz(row[ix["箱码"]], "")
        if box.startswith("'"):
            box = box[1:]
        prod, spec = nz(row[ix["产品名"]]), nz(row[ix["产品规格"]])
        rg, ar, pv = nz(row[ix["SCP大区"]]), nz(row[ix["SCP地区"]]), nz(row[ix["查询省"]])
        ot = ot_norm(row[ix["SCP出货年"]])
        locflag = loc == "异地"
        py = py_norm(row[ix["是否上一年已出现"]]) if "是否上一年已出现" in ix else EMPTY
        rec = pick_ps(by_ps_rec, prod, spec, rg)
        qty = rec["qty"] if rec and rec["qty"] else 0
        price = rec["price"] if rec else 0.0
        gfm = rec["gfm"] if rec else EMPTY
        nv = bottle_n(nmap, prod, spec)
        if not rec:
            unmatched += 1
            add_miss(miss, "", prod, spec)
        unit_k = (price / qty / 1000.0 * nv) if qty else 0.0
        key = (rg, ar, pv, ot, gfm, prod, spec, "无", "正常", py, "2025")
        codes = (qty / nv) if qty else None
        std = (codes * 0.1) if codes else None
        tup = (box, rg, ar, pv, ot, gfm, prod, spec, "无", "正常", py, round(unit_k, 6), codes, std, "2025")
        if locflag:
            scan[key][1] += unit_k
            scan[key][3] += 1
            rem_amt += unit_k
            rem_bot += 1
            remote.append(tup)
        else:
            scan[key][0] += unit_k
            scan[key][2] += 1
            loc_amt += unit_k
            loc_bot += 1
            local.append(tup)
    rows = []
    for k, v in scan.items():
        rows.append({
            "rg": k[0], "ar": k[1], "pv": k[2], "ot": k[3], "gfm": k[4],
            "p": k[5], "s": k[6], "ba": k[7], "wx": k[8], "py": k[9], "sy": k[10],
            "loc": round(v[0], 6), "rem": round(v[1], 6),
            "locBot": v[2], "remBot": v[3],
        })
    meta = {
        "raw": raw_n, "bottles": len(best), "unique": len(uniq), "unmatched": unmatched,
        "loc_amt": loc_amt, "rem_amt": rem_amt, "loc_bot": loc_bot, "rem_bot": rem_bot,
        "remote_n": len(remote), "local_n": len(local),
    }
    log("  开始按件汇总 2025")
    cscan = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    cremote, clocal = [], []
    cunmatched = 0
    cloc_amt = crem_amt = 0.0
    cloc_bot = crem_bot = 0
    cuniq = set()
    for (box, loc), (_dt, row) in best_case.items():
        cuniq.add(box)
        prod, spec = nz(row[ix["产品名"]]), nz(row[ix["产品规格"]])
        rg, ar, pv = nz(row[ix["SCP大区"]]), nz(row[ix["SCP地区"]]), nz(row[ix["查询省"]])
        ot = ot_norm(row[ix["SCP出货年"]])
        locflag = loc == "异地"
        py = py_norm(row[ix["是否上一年已出现"]]) if "是否上一年已出现" in ix else EMPTY
        rec = pick_ps(by_ps_rec, prod, spec, rg)
        qty = rec["qty"] if rec and rec["qty"] else 0
        price = rec["price"] if rec else 0.0
        gfm = rec["gfm"] if rec else EMPTY
        nv = bottle_n(nmap, prod, spec)
        if not rec:
            cunmatched += 1
            add_miss(cmiss, "", prod, spec)
        unit_k = (price / 1000.0) if price else 0.0
        bots = len(bots_case[(box, loc)])
        key = (rg, ar, pv, ot, gfm, prod, spec, "无", "正常", py, "2025")
        codes = (qty / nv) if qty else None
        std = (codes * 0.1) if codes else None
        tup = (box, rg, ar, pv, ot, gfm, prod, spec, "无", "正常", py, round(unit_k, 6), codes, std, "2025", bots)
        if locflag:
            cscan[key][1] += unit_k
            cscan[key][3] += 1
            crem_amt += unit_k
            crem_bot += 1
            cremote.append(tup)
        else:
            cscan[key][0] += unit_k
            cscan[key][2] += 1
            cloc_amt += unit_k
            cloc_bot += 1
            clocal.append(tup)
    cmeta = {
        "cases": len(best_case), "unique": len(cuniq), "unmatched": cunmatched,
        "loc_amt": cloc_amt, "rem_amt": crem_amt, "loc_bot": cloc_bot, "rem_bot": crem_bot,
        "remote_n": len(cremote), "local_n": len(clocal),
    }
    return rows, remote, local, meta, pack_scan(cscan), cremote, clocal, cmeta


def load_cons(path, sheet, year, by_mat, rgmap, by_ps_rec=None, miss=None):
    wb = xlsx_ro(path)
    ws = wb[sheet]
    agg = defaultdict(lambda: [0.0, 0.0])
    unmatched = 0
    fallback = 0
    n = 0
    log(f"  读消耗 {path.name} / {sheet}")
    for row in ws.iter_rows(min_row=2, values_only=True):
        n += 1
        pulse(f"消耗 {year}", n, 50_000)
        rg = rgmap.get(nz(row[7], ""), nz(row[7]))
        ar, pv = nz(row[8]), short_prov(row[10])
        prod, spec, mat = nz(row[18]), nz(row[23]), mat_key(row[20])
        pcs = fnum(row[28])
        rec = pick_map(by_mat.get(mat, []), rg) if mat else None
        if rec is None and by_ps_rec:
            rec = pick_ps(by_ps_rec, prod, spec, rg)
            if rec:
                fallback += 1
        price = rec["price"] if rec else 0.0
        gfm = rec["gfm"] if rec else EMPTY
        if not rec:
            unmatched += 1
            add_miss(miss, mat, prod, spec, pcs)
        agg[(rg, ar, pv, gfm, prod, spec)][0] += price * pcs / 1000.0
        agg[(rg, ar, pv, gfm, prod, spec)][1] += pcs
    wb.close()
    rows = []
    for k, v in agg.items():
        rows.append({
            "rg": k[0], "ar": k[1], "pv": k[2], "gfm": k[3],
            "p": k[4], "s": k[5], "cy": year,
            "cons": round(v[0], 6), "pcs": v[1],
        })
    return rows, {
        "year": year, "rows": n, "unmatched": unmatched, "fallback_ps": fallback,
        "amt": sum(r["cons"] for r in rows),
    }


def extract_css():
    text = SRC_HTML.read_text(encoding="utf-8", errors="ignore")
    i = text.find("<style>")
    j = text.find("</style>")
    css = text[i:j + 8]
    css = css.replace(
        ".slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:10px 12px}",
        ".slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px 12px}",
        1,
    )
    css = css.replace(
        ".lvx .slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:10px 12px}",
        ".lvx .slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px 12px}",
        1,
    )
    css = css.replace(
        "</style>",
        ".dd-name{cursor:pointer;flex:1}.dd-name:hover{color:var(--bayer-blue)}"
        ".time-bar{display:flex;flex-wrap:wrap;align-items:center;gap:8px 14px;padding:8px 16px;background:#F7FBFD;border-bottom:1px solid var(--line)}"
        ".time-bar .lab{font-size:11px;font-weight:700;color:var(--bayer-mid-blue)}"
        ".time-bar .chips{display:inline-flex;flex-wrap:wrap;gap:6px}"
        "#lv1 .kpis,#x4_viewCount .kpis{grid-template-columns:repeat(4,minmax(0,1fr))}"
        "@media(max-width:720px){#lv1 .kpis,#x4_viewCount .kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}"
        ".kpi.cnt{border-top-color:var(--bayer-blue)}"
        ".kpi-drill-cnt{margin-top:7px;width:100%;border:1px solid var(--bayer-blue);background:#fff;color:var(--bayer-mid-blue);"
        "border-radius:4px;padding:4px 8px;font-size:11px;font-weight:700;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:5px}"
        ".kpi-drill-cnt:hover{background:var(--bayer-blue);color:#fff}"
        ".bkt-stack{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;align-items:start}"
        "@media(max-width:1200px){.bkt-stack{grid-template-columns:1fr}}"
        "#x4_viewCount .bkt-stack .tbl-wrap.short{max-height:none}"
        "#x4_viewCount .bkt-stack .xt{table-layout:fixed;width:100%;font-size:11px}"
        "#x4_viewCount .bkt-stack .xt th,#x4_viewCount .bkt-stack .xt td{padding:4px 4px}"
        "#x4_viewCount .bkt-stack .xt th:first-child,#x4_viewCount .bkt-stack .xt td:first-child{width:64px}"
        "#x4_viewCount .stage > .note{border:1px solid var(--line);border-radius:4px}"
        ".panel.bkt-all .panel-h{background:linear-gradient(90deg,#E8F6FC,#F3F8F0)}"
        ".panel.bkt-rem .panel-h{background:linear-gradient(90deg,#FDE8F4,#F7FBFD)}"
        ".panel.bkt-loc .panel-h{background:linear-gradient(90deg,#EAF6EA,#F7FBFD)}"
        "#tbl tr.par{cursor:pointer}"
        "#tbl tr.par:hover td{background:#F3F8F0}"
        "#tbl .gift-tag{display:inline-block;margin-left:6px;padding:1px 6px;border-radius:3px;font-size:10px;font-weight:700;letter-spacing:.04em;color:#2E7D32;background:#E3F4E4;vertical-align:middle;white-space:nowrap}"
        "#tbl .exp{border:0;background:transparent;color:var(--bayer-blue);width:16px;padding:0;margin-right:4px;font-size:11px;cursor:pointer;display:inline-block}"
        "#tbl tr.kid td{background:#F7FBFD}"
        "#tbl tr.kid td.kid-pv{padding-left:22px;color:var(--bayer-mid-blue);font-weight:600}"
        ".lvx .panel-h{justify-content:flex-start}"
        "#x3_viewDetail .panel>.panel-h,#x4_viewCount .panel>.panel-h{cursor:pointer;user-select:none;justify-content:flex-start}"
        "#x3_viewDetail .panel>.panel-h::before,#x4_viewCount .panel>.panel-h::before{content:'▾';margin-right:6px;color:var(--bayer-blue);font-size:10px}"
        "#x3_viewDetail .panel.folded>.panel-h::before,#x4_viewCount .panel.folded>.panel-h::before{content:'▸'}"
        "#x3_viewDetail .panel.folded>:not(.panel-h),#x4_viewCount .panel.folded>:not(.panel-h){display:none}"
        "#x3_tblSku{font-size:11px}"
        "#x3_tblSku th,#x3_tblSku td{padding:4px 6px}"
        "#x3_tblSku td.sku-sh{background:rgba(208,10,72,var(--sh))}"
        "#x3_tblSku tbody tr:hover td.sku-sh{background:rgba(208,10,72,var(--sh))}"
        "#x3_stageBot.off,#x3_stagePv.off,#x3_filterBkt.off,#x3_cyWrap.off{display:none!important}"
        "#x3_filterBkt{display:flex;flex-wrap:wrap;align-items:center;gap:8px 18px;flex:1;min-width:0}"
        ".lvx .fg{display:inline-flex;align-items:center;gap:8px;flex-wrap:wrap}"
        ".lvx .fg .chips{display:inline-flex;flex-wrap:wrap}"
        ".lvx .sl-field.dim-off{opacity:.35;pointer-events:none}"
        ".lvx .topbar{align-items:center}"
        ".lvx .topbar h1{min-width:0}"
        ".lvx .meta{white-space:nowrap;line-height:1.45}"
        "#x3_stagePv .tbl-wrap{max-height:min(640px,calc(100vh - 280px))}"
        "#x3_tblPv{font-size:12px;table-layout:fixed;width:100%}"
        "#x3_tblPv th,#x3_tblPv td{padding:6px 8px;overflow:hidden;text-overflow:ellipsis;text-align:center}"
        "#x3_tblPv thead tr:first-child th{position:sticky;top:0;z-index:3}"
        "#x3_tblPv thead tr:last-child th{position:sticky;top:26px;z-index:3;font-weight:600;font-size:11px}"
        "#x3_tblPv col.c-pv{width:68px}#x3_tblPv col.c-p{width:100px}#x3_tblPv col.c-s{width:72px}"
        "#x3_tblPv .num{font-variant-numeric:tabular-nums;text-align:center}"
        "#x3_kpisPv .kpi .lab{white-space:nowrap}"
        "#x3_tblPv tr.pv-row{cursor:pointer}"
        "#x3_tblPv td.pv-name{font-weight:700;white-space:nowrap}"
        "#x3_tblPv tr.lv-d td.pv-name{font-weight:600}"
        "#x3_tblPv .pv-caret{display:inline-block;width:14px;color:var(--bayer-blue);font-style:normal;font-size:10px}"
        "#x3_tblPv .pv-empty{color:#B7C4CC;font-weight:400}"
        "#x3_tblPv tfoot td{font-weight:700}"
        "#x3_kpisPv{grid-template-columns:repeat(5,minmax(0,1fr))}"
        "@media(max-width:900px){#x3_kpisPv{grid-template-columns:repeat(2,minmax(0,1fr))}}"
        "</style>",
    )
    return css


APP_JS = r"""
const DIMS=["rg","ar","pv","gfm","p","s","ba","wx","py"];
const DIM_LAB={rg:"大区",ar:"地区",pv:"查询省",gfm:"GFM分类",p:"产品",s:"规格",ba:"报备情况",wx:"微信ID",py:"是否上一年已出现"};
const CONS_DIMS=["rg","ar","pv","gfm","p","s"];
function specNorm(s){
  return String(s||"").trim().toLowerCase()
    .replace(/毫升/g,"ml").replace(/千克/g,"kg").replace(/公斤/g,"kg")
    .replace(/公升/g,"l").replace(/升/g,"l").replace(/克/g,"g")
    .replace(/[\s·・.。()（）]/g,"");
}
function prodNorm(s){return String(s||"").trim().replace(/[\s·・]/g,"");}
const GIFT=new Set();
function giftAdd(p,s){GIFT.add(prodNorm(p)+"\t"+specNorm(s));}
[["安必可","1L"],["安必腾","1L"],["安泰生","1KG"],
 ["奥拜瑞","1L"],["奥拜瑞","250ML"],["奥拜瑞","25L"],["奥拜瑞","50ML"],["奥拜瑞","5L"],
 ["拜田丰","1L"],["拜线危","1L"],["拜线危","250ML"],["拜线危","50ML"],
 ["菜美","5L"],["菜美","80ML"],["菜美","80ML SC500"],["金装菜美","500ML"],
 ["除可盼","1L"],["氟菌戊唑醇","500ML SC400"],["氟菌戊唑醇","80ML SC400"],
 ["福安稳","400ML"],["福安稳","40ML"],["福安稳","500ML"],
 ["好力克","100ML"],["好力克","500ML"],["好事达","500ML"],
 ["垦收","200ML"],["垦收","60ML"],
 ["路富达","100ML"],["路富达","1L"],["路富达","500ML"],["路富达","5L"],
 ["路富达金标","100ML"],["路富达金标","4L"],
 ["露娜清","100ML"],["露娜清","500ML"],
 ["露娜润","100ML"],["露娜润","10L"],["露娜润","1L"],["露娜润","4L"],["露娜润","500ML"],["露娜润","50ML"],["露娜润","5L"],["露娜润","80ML"],
 ["露娜森","100ML"],["露娜森","30ML"],["露娜森","40ML"],["露娜森","500ML"],["露娜森","50ML"],["露娜森","5L"],["露娜森","80ML"],["露娜森","90ML"],
 ["亩旺特","100ML"],["亩旺特","1L"],["亩旺特","450ML"],["亩旺特","5L"],
 ["拿敌稳","100G"],["拿敌稳","160G WG75"],["拿敌稳","1KG"],["拿敌稳","200G"],["拿敌稳","500G"],["拿敌稳","5G"],["拿敌稳","5KG"],
 ["特速乐","600ML"],["脱吐隆","250ML"],
 ["稳特","100ML"],["稳特","1L"],
 ["稳腾","1L"],["稳腾","40ML"],["稳腾","500ML"],["稳腾","5L"],
 ["心马","100ML"],["心马","250ML"],["心马","50ML"],
 ["银法利","100ML"],["银法利","1L"],["银法利","250ML"],["银法利","25ML"],["银法利","500ML"],["银法利","5L"],
 ["银法利","750ML"],["银法利","800ML"],["银法利","850ML"],["银法利","900ML"],["银法利","950ML"]
].forEach(([p,s])=>giftAdd(p,s));
const GIFT_GAOQIAO=new Set(["10ml","1l","30ml","50ml"]);
function isGift(p,s){
  const pn=prodNorm(p), sn=specNorm(s);
  if(pn==="高巧"){const m=sn.match(/^(\d+(?:\.\d+)?)(ml|l|g|kg)/); if(m&&GIFT_GAOQIAO.has(m[1]+m[2])) return true;}
  if(GIFT.has(pn+"\t"+sn)) return true;
  if(pn==="路富达" && sn.includes("金标")){
    const m=sn.match(/^(\d+(?:\.\d+)?)(ml|l|g|kg)/);
    if(m && GIFT.has("路富达金标\t"+m[1]+m[2])) return true;
  }
  return false;
}
const GIFT_AMT=new Map();
function giftAmtAdd(p,s,yuan){const k=prodNorm(p)+"\t"+specNorm(s);GIFT_AMT.set(k,(GIFT_AMT.get(k)||0)+yuan/1000);}
[["亩旺特","100ML",328968],["亩旺特","1L",12544980],["亩旺特","450ML",1642599],["亩旺特","5L",129150],["垦收","200ML",1025440],["垦收","60ML",31236],["奥拜瑞","1L",243600],["奥拜瑞","250ML",72420],["奥拜瑞","25L",1446500],["奥拜瑞","50ML",183715.95],["奥拜瑞","5L",1719975],["好事达","500ML",197800],["好力克","100ML",28473.07],["好力克","500ML",251756.68],["安必可","1L",102060],["安必腾","1L",90790],["安泰生","1KG",985586],["心马","100ML",152480],["心马","250ML",4328600],["心马","50ML",2163972.5],["拜田丰","1L",990770],["拜线危","1L",1439440],["拜线危","250ML",2210630],["拜线危","50ML",660652],["拿敌稳","100G",1208160],["拿敌稳","160G WG75",107848],["拿敌稳","1KG",4293250],["拿敌稳","200G",1147640],["拿敌稳","500G",42879850],["拿敌稳","5G",78516],["拿敌稳","5KG",26688700],["氟菌戊唑醇","500ML",39100],["氟菌戊唑醇","80ML",7560],["特速乐","600ML",744840],["福安稳","400ML",868560],["福安稳","40ML",56575.4],["福安稳","500ML",1411292.5],["稳特","100ML",18374.76],["稳特","1L",80886],["稳腾","1L",3594795],["稳腾","40ML",158211.2],["稳腾","500ML",947402.5],["稳腾","5L",219300],["脱吐隆","250ML",7725402],["菜美","5L",2231450],["菜美","80ML",346752],["菜美","80ML SC500",531648],["路富达","100ML",8780710],["路富达","1L",3809500],["路富达","500ML",5135275],["路富达","5L",16749800],["路富达金标","100ML",10203030],["路富达金标","4L",18504880],["金装菜美","500ML",654075],["银法利","100ML",255285],["银法利","1L",312260],["银法利","250ML",113014],["银法利","25ML",1078],["银法利","500ML",1836525],["银法利","5L",19434000],["银法利","750ML",754526.25],["银法利","800ML",5116984],["银法利","850ML",2484690.25],["银法利","900ML",40009666.5],["银法利","950ML",139084.75],["除可盼","1L",405900],["露娜森","100ML",416765],["露娜森","30ML",109297.5],["露娜森","40ML",30134],["露娜森","500ML",19951120],["露娜森","50ML",521882.5],["露娜森","5L",4148000],["露娜森","80ML",3880028],["露娜森","90ML",1812942],["露娜润","100ML",154494],["露娜润","10L",318200],["露娜润","1L",3083080],["露娜润","4L",457520],["露娜润","500ML",6862960],["露娜润","50ML",15579],["露娜润","5L",6450],["露娜润","80ML",417312],["露娜清","100ML",66904.5],["露娜清","500ML",752150],["高巧","10ML",14094],["高巧","1L",803520],["高巧","30ML",562682.4],["高巧","50ML",9518.25]
].forEach(([p,s,y])=>giftAmtAdd(p,s,y));
function giftAmt(p,s){
  const pn=prodNorm(p), sn=specNorm(s);
  if(GIFT_AMT.has(pn+"\t"+sn)) return GIFT_AMT.get(pn+"\t"+sn);
  if(pn==="高巧"){const m=sn.match(/^(\d+(?:\.\d+)?)(ml|l|g|kg)/); if(m) return GIFT_AMT.get(pn+"\t"+m[1]+m[2])||0;}
  if(pn==="拿敌稳" && sn==="160g") return GIFT_AMT.get(pn+"\t160gwg75")||0;
  return 0;
}
const RG_ORDER=["东区","西区","南区","中区","北区","西北区","GTM","未知","(空)"];
const PY_ORDER=["否","是","(空)"];
const SY_LIST=["2026","2025"];
const CY_LIST=["2026","2025"];
const OT_LIST=["2026","2025","未扫码"];
const BKT=["1瓶","2瓶","3-5瓶","6-10瓶","11瓶+"];
const OKL=["达标","未达标","无箱规"];
const state={sel:Object.fromEntries(DIMS.map(d=>[d,new Set()])),q:"",sortKey:"scan",sortDir:"desc",expanded:new Set(),exGift:false};
const sySel=new Set(["2026"]), cySel=new Set(["2026"]), otSel=new Set();
let mode="bottle";
const xst={gm:"bot",sel:Object.fromEntries(DIMS.map(d=>[d,new Set()])),sy:new Set(["2026"]),cy:new Set(["2026"]),ot:new Set(),bkt:new Set(),okf:new Set(),q:"",histMode:"amt",dtKey:"amt",dtDir:"desc",dtLimit:500,pvKey:"amt",pvDir:"desc",pvOpen:new Set(),skuKey:"g0",skuDir:"desc"};
const cst={gm:"bot",sel:Object.fromEntries(DIMS.map(d=>[d,new Set()])),sy:new Set(["2026"]),ot:new Set(),bkt:new Set(),okf:new Set(),q:""};
const modeLab=()=>mode==="case"?"按件计":"按瓶计";
const unitLab=()=>mode==="case"?"箱数":"瓶数";
const scanSrc=()=>mode==="case"?SCANC:SCAN;
const l2pack=()=>mode==="case"?L2C:L2;
const cntpack=()=>mode==="case"?CNTC:CNT;
const fmt=(n,d=1)=>n==null||Number.isNaN(n)?"—":Number(n).toLocaleString("zh-CN",{maximumFractionDigits:d});
const pct=n=>n==null||Number.isNaN(n)||!isFinite(n)?"—":(n*100).toFixed(2)+"%";
const rate=(a,b)=>b==null||Math.abs(b)<1e-9?null:a/b;
const rateClass=r=>r==null?"rate-lo":r>=0.15?"rate-hi":r>=0.05?"rate-mid":"rate-lo";
const esc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const int=n=>Number(n).toLocaleString("zh-CN");
function bktOf(n){return n<=1?0:n===2?1:n<=5?2:n<=10?3:4}
const CNT_BKT=["1瓶","2瓶","3瓶","4瓶","5瓶","6瓶","7瓶","8瓶","9瓶","10瓶","11瓶+"];
function cntBktOf(n){return n<=1?0:n>=11?10:n-1}
function okOf(bots,std){return std==null?2:bots>=std?0:1}
function toggleSet(set,v){set.has(v)?set.delete(v):set.add(v);}
function winLab(set){
  if(!set.size) return "2025全年+2026的1–11";
  return [...set].sort().map(y=>y==="2026"?"2026的1–11":y==="2025"?"2025全年":y).join("+");
}
function bothYears(set){return !set.size || (set.has("2025")&&set.has("2026"));}
function yearHint(){
  const syL=winLab(sySel), cyL=winLab(cySel);
  const ot25=otSel.size===1&&otSel.has("2025");
  const ot26=otSel.size===1&&otSel.has("2026");
  const otUn=otSel.size===1&&otSel.has("未扫码");
  const cy25=cySel.size===1&&cySel.has("2025");
  const cy26=cySel.size===1&&cySel.has("2026");
  if(otUn) return `⚠ 出库年=未扫码，对不上消耗年 · 查询窗 ${syL} ÷ ${cyL}`;
  if(bothYears(sySel)&&ot25&&cy25) return "2025出库货 · 查询窗 2025全年+2026的1–11 ÷ 2025消耗";
  if(bothYears(sySel)&&ot26&&cy26) return "2026出库货 · 查询窗 2025全年+2026的1–11 ÷ 2026消耗";
  if(ot25&&cy25) return `2025出库货 · 查询窗 ${syL} ÷ 2025消耗`;
  if(ot26&&cy26) return `2026出库货 · 查询窗 ${syL} ÷ 2026消耗`;
  const syEff=sySel.size?sySel:new Set(SY_LIST), cyEff=cySel.size?cySel:new Set(CY_LIST);
  let same=syEff.size===cyEff.size; if(same) for(const x of syEff) if(!cyEff.has(x)) same=false;
  if(same) return `${syL} ÷ ${cyL}`;
  return `⚠ ${syL} ÷ ${cyL}（扫码年与消耗年未对齐，率仅供参考）`;
}
function matchScan(r,ex){
  if(sySel.size&&!sySel.has(r.sy)) return false;
  if(otSel.size&&!otSel.has(r.ot)) return false;
  for(const d of DIMS){if(ex&&d===ex)continue;const set=state.sel[d];if(set.size&&!set.has(r[d]))return false;}
  if(state.q){const hay=(r.rg+" "+r.ar+" "+r.pv+" "+r.ot+" "+r.gfm+" "+r.p+" "+r.s+" "+r.ba+" "+r.wx+" "+(r.py||"")).toLowerCase();if(!hay.includes(state.q))return false;}
  return true;
}
function matchCons(r,ex){
  if(cySel.size&&!cySel.has(r.cy)) return false;
  for(const d of CONS_DIMS){if(ex&&d===ex)continue;const set=state.sel[d];if(set.size&&!set.has(r[d]))return false;}
  if(state.q){const hay=(r.rg+" "+r.ar+" "+r.pv+" "+r.gfm+" "+r.p+" "+r.s).toLowerCase();if(!hay.includes(state.q))return false;}
  return true;
}
const fScan=ex=>scanSrc().filter(r=>matchScan(r,ex));
const fCons=ex=>CONS.filter(r=>matchCons(r,ex));
function optionsFor(dim){
  const map=new Map();
  fScan(dim).forEach(r=>{const v=r[dim],c=map.get(v)||{v,scan:0,n:0};c.scan+=(r.loc||0)+(r.rem||0);c.n++;map.set(v,c);});
  if(CONS_DIMS.includes(dim)) fCons(dim).forEach(r=>{if(!map.has(r[dim])) map.set(r[dim],{v:r[dim],scan:0,n:0});});
  let arr=[...map.values()];
  const order=dim==="rg"?RG_ORDER:dim==="py"?PY_ORDER:null;
  if(order) arr.sort((a,b)=>(order.indexOf(a.v)<0?99:order.indexOf(a.v))-(order.indexOf(b.v)<0?99:order.indexOf(b.v)));
  else arr.sort((a,b)=>b.scan-a.scan||String(a.v).localeCompare(String(b.v),"zh"));
  return arr;
}
function renderDd(dim){
  const dd=document.getElementById("dd-"+dim), list=dd.querySelector(".dd-list"), btn=dd.querySelector(".dd-btn");
  const set=state.sel[dim], opts=optionsFor(dim);
  list.innerHTML=opts.map(o=>{const on=!set.size||set.has(o.v);return `<div class="dd-item" data-t="${esc(String(o.v).toLowerCase())}" data-v="${esc(o.v)}"><input type="checkbox" data-v="${esc(o.v)}" ${on?"checked":""}/><span class="dd-name">${esc(o.v)}</span><span style="margin-left:auto;color:#94a3b8;font-size:10px">${fmt(o.scan,0)}</span></div>`;}).join("");
  const cnt=btn.querySelector(".cnt");
  if(!set.size){btn.firstChild.textContent="全部 ";cnt.textContent=`${opts.length}`;cnt.className="cnt";}
  else {btn.firstChild.textContent="";cnt.textContent=`已选 ${set.size}/${opts.length}`;cnt.className="cnt on";}
}
function bindDd(dim){
  const dd=document.getElementById("dd-"+dim);
  dd.querySelector(".dd-btn").addEventListener("click",e=>{e.stopPropagation();document.querySelectorAll(".dd.open").forEach(x=>{if(x!==dd)x.classList.remove("open");});dd.classList.toggle("open");});
  dd.querySelector(".dd-panel").addEventListener("click",e=>e.stopPropagation());
  dd.querySelector(".dd-list").addEventListener("change",e=>{
    const box=e.target; if(!box.matches("input")) return;
    const set=state.sel[dim], checks=[...dd.querySelectorAll("input")];
    set.clear(); checks.forEach(c=>{if(c.checked) set.add(c.dataset.v);});
    if(set.size===checks.length) set.clear();
    renderAll();
  });
  dd.querySelector(".dd-list").addEventListener("click",e=>{
    const name=e.target.closest(".dd-name"); if(!name) return;
    e.preventDefault(); e.stopPropagation();
    const v=name.parentElement.dataset.v;
    state.sel[dim].clear(); state.sel[dim].add(v);
    dd.classList.remove("open");
    renderAll();
  });
  const search=dd.querySelector(".dd-search");
  search.addEventListener("input",e=>{
    const v=e.target.value.trim().toLowerCase();
    dd.querySelectorAll(".dd-item").forEach(it=>it.classList.toggle("hide",!!v&&!it.dataset.t.includes(v)));
  });
  search.addEventListener("keydown",e=>{
    if(e.key!=="Enter") return;
    e.preventDefault();
    const vis=[...dd.querySelectorAll(".dd-item")].filter(it=>!it.classList.contains("hide"));
    if(!vis.length) return;
    const v=vis[0].dataset.v;
    state.sel[dim].clear(); state.sel[dim].add(v);
    dd.classList.remove("open");
    renderAll();
  });
  dd.closest(".sl-field").querySelectorAll("[data-act]").forEach(b=>b.addEventListener("click",()=>{
    if(b.dataset.act==="clear") state.sel[dim].clear();
    else optionsFor(dim).forEach(o=>state.sel[dim].add(o.v));
    renderAll();
  }));
}
function withRates(r){
  r.scan=(r.loc||0)+(r.rem||0);
  r.locRate=rate(r.loc,r.cons);r.remRate=rate(r.rem,r.cons);r.rate=rate(r.scan,r.cons);
  return r;
}
function bumpPS(map,k,p,s,pv){
  let c=map.get(k);
  if(!c){c={p,s,pv,loc:0,rem:0,locBot:0,remBot:0,cons:0};map.set(k,c);}
  return c;
}
function aggregateRows(){
  const sm=new Map(), pm=new Map();
  fScan().forEach(r=>{
    const c=bumpPS(sm,r.p+"\t"+r.s,r.p,r.s,null);
    c.loc+=r.loc||0;c.rem+=r.rem||0;c.locBot+=r.locBot||0;c.remBot+=r.remBot||0;
    const d=bumpPS(pm,r.p+"\t"+r.s+"\t"+(r.pv||"(空)"),r.p,r.s,r.pv||"(空)");
    d.loc+=r.loc||0;d.rem+=r.rem||0;d.locBot+=r.locBot||0;d.remBot+=r.remBot||0;
  });
  fCons().forEach(r=>{
    bumpPS(sm,r.p+"\t"+r.s,r.p,r.s,null).cons+=r.cons||0;
    bumpPS(pm,r.p+"\t"+r.s+"\t"+(r.pv||"(空)"),r.p,r.s,r.pv||"(空)").cons+=r.cons||0;
  });
  const kids=new Map();
  for(const d of pm.values()){
    withRates(d);
    const k=d.p+"\t"+d.s;
    if(!kids.has(k)) kids.set(k,[]);
    kids.get(k).push(d);
  }
  return [...sm.values()].map(r=>{withRates(r);r.kids=kids.get(r.p+"\t"+r.s)||[];return r;});
}
function cutGiftRows(rows){
  if(!state.exGift) return rows;
  return rows.map(r=>{
    const kids=(r.kids||[]).map(d=>Object.assign({},d));
    const o=Object.assign({},r,{kids});
    const cut=giftAmt(o.p,o.s);
    if(cut){
      const old=o.loc||0;
      o.loc=Math.max(0, old-cut);
      const f=old>1e-9?o.loc/old:0;
      o.kids.forEach(d=>{d.loc=(d.loc||0)*f; withRates(d);});
    }
    return withRates(o);
  });
}
function rowKey(r,k){return (k==="p" && r.pv!=null) ? r.pv : r[k];}
function cmpRows(a,b){
  const k=state.sortKey, dir=state.sortDir==="asc"?1:-1;
  const va=rowKey(a,k), vb=rowKey(b,k);
  const num=!(typeof va==="string"||typeof vb==="string");
  if(num){
    const na=va==null||Number.isNaN(va), nb=vb==null||Number.isNaN(vb);
    if(na||nb){ if(na&&nb) return String(a.pv||"").localeCompare(String(b.pv||""),"zh"); return na?1:-1; }
    const c=(va-vb)*dir; if(c) return c;
  }else{
    const c=String(va??"").localeCompare(String(vb??""),"zh")*dir; if(c) return c;
  }
  if(a.pv!=null && b.pv!=null) return String(a.pv).localeCompare(String(b.pv),"zh");
  return 0;
}
function sorted(rows){return [...rows].sort(cmpRows);}
function renderKpis(rows){
  const loc=rows.reduce((s,r)=>s+(r.loc||0),0), rem=rows.reduce((s,r)=>s+(r.rem||0),0), scan=loc+rem;
  const cons=rows.reduce((s,r)=>s+(r.cons||0),0);
  const locBot=rows.reduce((s,r)=>s+(r.locBot||0),0), remBot=rows.reduce((s,r)=>s+(r.remBot||0),0);
  document.getElementById("kpis").innerHTML=`
    <div class="kpi loc"><div class="lab">本地扫码金额</div><div class="val">${fmt(loc,0)}</div><div class="sub">K · ${unitLab()} ${fmt(locBot,0)} · 当前切片</div></div>
    <div class="kpi rem"><div class="lab">异地扫码金额</div><div class="val">${fmt(rem,0)}</div><div class="sub">K · ${unitLab()} ${fmt(remBot,0)} · 当前切片</div><button type="button" class="kpi-drill" id="btnRemoteDetailB">查看箱码明细（${modeLab()}） <span class="arw">→</span></button></div>
    <div class="kpi scan"><div class="lab">扫码金额（合计）</div><div class="val">${fmt(scan,0)}</div><div class="sub">K · ${unitLab()} ${fmt(locBot+remBot,0)}</div></div>
    <div class="kpi"><div class="lab">消耗金额</div><div class="val">${fmt(cons,0)}</div><div class="sub">K · 当前切片</div></div>
    <div class="kpi rate"><div class="lab">本地扫码率</div><div class="val">${pct(rate(loc,cons))}</div><div class="sub">${yearHint()}</div></div>
    <div class="kpi rate"><div class="lab">异地扫码率</div><div class="val">${pct(rate(rem,cons))}</div><div class="sub">异地 ÷ 消耗</div></div>
    <div class="kpi rate"><div class="lab">扫码率</div><div class="val">${pct(rate(scan,cons))}</div><div class="sub">合计 ÷ 消耗</div></div>
    <div class="kpi cnt"><div class="lab">总 / 异地 / 本地分层对比</div><div class="val">计数</div><div class="sub">无金额 · 三表对比箱码分层</div><button type="button" class="kpi-drill-cnt" id="btnCountDetail">查看分层对比（${modeLab()}） <span class="arw">→</span></button></div>`;
  document.getElementById("btnRemoteDetailB").onclick=openL2;
  document.getElementById("btnCountDetail").onclick=openCnt;
}
function renderComp(rows){
  const loc=rows.reduce((s,r)=>s+(r.loc||0),0), rem=rows.reduce((s,r)=>s+(r.rem||0),0), total=loc+rem;
  const lp=total?loc/total*100:0, rp=total?rem/total*100:0;
  document.getElementById("chartComp").innerHTML=`
    <div class="comp-row"><div class="comp-lab">扫码合计</div><div class="comp-track"><div class="comp-seg loc" style="width:${lp.toFixed(2)}%">${lp>=12?pct(lp/100):""}</div><div class="comp-seg rem" style="width:${rp.toFixed(2)}%">${rp>=12?pct(rp/100):""}</div></div><div class="comp-val">${fmt(total,0)}</div></div>
    <div class="comp-row"><div class="comp-lab">本地</div><div class="comp-track"><div class="comp-seg loc" style="width:${lp.toFixed(2)}%"></div></div><div class="comp-val">${fmt(loc,0)}</div></div>
    <div class="comp-row"><div class="comp-lab">异地</div><div class="comp-track"><div class="comp-seg rem" style="width:${rp.toFixed(2)}%"></div></div><div class="comp-val">${fmt(rem,0)}</div></div>
    <div style="margin-top:8px;font-size:11px;color:var(--muted)">本地占比 <strong style="color:var(--bayer-mid-green)">${pct(total?loc/total:null)}</strong> · 异地占比 <strong style="color:var(--bayer-raspberry)">${pct(total?rem/total:null)}</strong></div>`;
}
function renderBars(rows){
  const topS=[...rows].filter(r=>r.scan>0).sort((a,b)=>b.scan-a.scan).slice(0,12);
  const maxS=Math.max(...topS.map(r=>r.scan),1);
  document.getElementById("chartScan").innerHTML=topS.map(r=>{const lab=r.p+" "+r.s;return `<div class="bar-row" title="${esc(lab)}"><div class="bar-lab">${esc(lab)}</div><div class="bar-track"><div class="bar-fill loc" style="width:${(r.loc/maxS*100).toFixed(1)}%"></div><div class="bar-fill rem" style="width:${(r.rem/maxS*100).toFixed(1)}%"></div></div><div class="bar-val">${fmt(r.scan,0)}</div></div>`;}).join("")||'<div style="color:#94a3b8">无数据</div>';
  const topR=[...rows].filter(r=>r.rate!=null&&r.cons>=1000).sort((a,b)=>b.rate-a.rate).slice(0,12);
  const maxR=Math.max(...topR.map(r=>r.rate),0.01);
  document.getElementById("chartRate").innerHTML=topR.map(r=>{const lab=r.p+" "+r.s;return `<div class="bar-row" title="${esc(lab)}"><div class="bar-lab">${esc(lab)}</div><div class="bar-track"><div class="bar-fill rate" style="width:${(r.rate/maxR*100).toFixed(1)}%"></div></div><div class="bar-val">${pct(r.rate)}</div></div>`;}).join("")||'<div style="color:#94a3b8">无数据</div>';
}
function metricTds(r){
  return `<td class="num">${fmt(r.loc,1)}</td><td class="num">${fmt(r.rem,1)}</td><td class="num">${fmt(r.scan,1)}</td><td class="num">${fmt(r.cons,1)}</td><td class="num ${rateClass(r.locRate)}">${pct(r.locRate)}</td><td class="num ${rateClass(r.remRate)}">${pct(r.remRate)}</td><td class="num ${rateClass(r.rate)}">${pct(r.rate)}</td>`;
}
function renderTable(rows){
  const sr=sorted(cutGiftRows(rows));
  const eg=document.getElementById("btnExGift"); if(eg) eg.classList.toggle("on", !!state.exGift);
  const nGift=sr.filter(r=>isGift(r.p,r.s)).length;
  document.getElementById("rowCap").textContent=` · 当前 ${sr.length} 个产品规格 · 码上有礼 ${nGift}`;
  document.getElementById("tbody").innerHTML=sr.map((r,i)=>{
    const k=r.p+"\t"+r.s, open=state.expanded.has(k), n=r.kids.length, gift=isGift(r.p,r.s);
    const caret=n?`<span class="exp">${open?"▾":"▸"}</span>`:`<span class="exp" style="visibility:hidden">▸</span>`;
    const spec=esc(r.s)+(gift?`<span class="gift-tag">码上有礼</span>`:"");
    let html=`<tr class="par${open?" open":""}" data-k="${esc(k)}"><td class="seq">${i+1}</td><td>${caret}${esc(r.p)}</td><td>${spec}</td>${metricTds(r)}</tr>`;
    if(open) sorted(r.kids).forEach(d=>{html+=`<tr class="kid"><td class="seq"></td><td class="kid-pv">└ ${esc(d.pv)}</td><td>${esc(d.s)}</td>${metricTds(d)}</tr>`;});
    return html;
  }).join("");
}
function renderChips(){
  const map=new Map(); fScan().forEach(r=>map.set(r.p,(map.get(r.p)||0)+(r.loc||0)+(r.rem||0)));
  const tops=[...map.entries()].sort((a,b)=>b[1]-a[1]).slice(0,12).map(x=>x[0]);
  document.getElementById("prodChips").innerHTML=tops.map(p=>`<button type="button" class="chip${state.sel.p.has(p)?" on":""}" data-prod="${esc(p)}">${esc(p)}</button>`).join("");
}
function renderTimeChips(){
  function bar(id, list, set, lab){
    const host=document.getElementById(id);
    host.innerHTML=list.map(v=>{
      const t=lab?lab(v):v;
      return `<button type="button" class="chip${set.has(v)?" on":""}" data-v="${v}">${t}</button>`;
    }).join("");
  }
  const ylab=v=>v==="2026"?"2026 (1–11)":v==="2025"?"2025 (全年)":v;
  bar("syChips",SY_LIST,sySel,ylab); bar("cyChips",CY_LIST,cySel,ylab); bar("otChips",OT_LIST,otSel,null);
  const sb=document.getElementById("btnSyBoth"), cb=document.getElementById("btnCyBoth");
  if(sb) sb.classList.toggle("on", bothYears(sySel));
  if(cb) cb.classList.toggle("on", bothYears(cySel));
  const el=document.getElementById("yearHintLine"); if(el) el.textContent=yearHint();
}
function renderAll(){
  renderTimeChips();
  DIMS.forEach(renderDd); renderChips();
  const rows=aggregateRows(); renderKpis(rows); renderComp(rows); renderBars(rows); renderTable(rows);
  document.querySelectorAll("#lv1 th.sortable").forEach(th=>{th.classList.toggle("sort-asc",th.dataset.k===state.sortKey&&state.sortDir==="asc");th.classList.toggle("sort-desc",th.dataset.k===state.sortKey&&state.sortDir==="desc");});
}

/* ===== L2 remote boxes ===== */
function xmatch(r,ex,ignore){
  const D=l2pack().dict;
  const map={rg:1,ar:2,pv:3,gfm:5,p:6,s:7,ba:8,wx:9,py:10};
  if(xst.sy.size&&!xst.sy.has(D.sy[r[14]])) return false;
  if(xst.ot.size&&!xst.ot.has(D.ot[r[4]])) return false;
  for(const d of DIMS){if(ex&&d===ex)continue;const set=xst.sel[d];if(!set.size)continue;if(!set.has(r[map[d]]))return false;}
  if(xst.q){const hay=(D.box[r[0]]+" "+D.rg[r[1]]+" "+D.ar[r[2]]+" "+D.pv[r[3]]+" "+D.ot[r[4]]+" "+D.gfm[r[5]]+" "+D.p[r[6]]+" "+D.s[r[7]]+" "+(D.py[r[10]]||"")).toLowerCase();if(!hay.includes(xst.q))return false;}
  return true;
}
function boxesOf(ex,ignore){
  const pack=l2pack(), D=pack.dict, L2R=pack.rows;
  const m=new Map();
  for(const r of L2R){
    if(!xmatch(r,ex,ignore)) continue;
    const key=r[0]+"|"+r[14];
    if(mode==="case"){
      if(m.has(key)) continue;
      m.set(key,{box:D.box[r[0]],rg:D.rg[r[1]],ar:D.ar[r[2]],pv:D.pv[r[3]],ot:D.ot[r[4]],gfm:D.gfm[r[5]],p:D.p[r[6]],s:D.s[r[7]],ba:D.ba[r[8]],wx:D.wx[r[9]],py:D.py[r[10]],bots:r[15]||0,amt:r[11],codes:r[12],std:r[13]});
      continue;
    }
    let b=m.get(key);
    if(!b){b={box:D.box[r[0]],rg:D.rg[r[1]],ar:D.ar[r[2]],pv:D.pv[r[3]],ot:D.ot[r[4]],gfm:D.gfm[r[5]],p:D.p[r[6]],s:D.s[r[7]],ba:D.ba[r[8]],wx:D.wx[r[9]],py:D.py[r[10]],bots:0,amt:0,codes:r[12],std:r[13]};m.set(key,b);}
    b.bots+=1; b.amt+=r[11];
  }
  const arr=[...m.values()];
  arr.forEach(b=>{b.bi=bktOf(b.bots);b.ok=okOf(b.bots,b.std);b.ach=b.std?b.bots/b.std:null;});
  return arr.filter(b=>{
    if(ignore!=="bkt"&&xst.bkt.size&&!xst.bkt.has(b.bi)) return false;
    if(ignore!=="ok"&&xst.okf.size&&!xst.okf.has(b.ok)) return false;
    return true;
  });
}
function xopt(dim){
  const pack=l2pack(), D=pack.dict, L2R=pack.rows;
  const ix={rg:1,ar:2,pv:3,gfm:5,p:6,s:7,ba:8,wx:9,py:10};
  const map=new Map();
  for(const r of L2R){if(!xmatch(r,dim))continue;const v=r[ix[dim]];const c=map.get(v)||{v:D[dim][v],amt:0};c.amt+=r[11];map.set(v,c);}
  let arr=[...map.values()];
  arr.sort((a,b)=>b.amt-a.amt||String(a.v).localeCompare(String(b.v),"zh"));
  return arr;
}
function renderXSlicers(){
  const host=document.getElementById("x3_slicerBody");
  host.innerHTML=DIMS.map(d=>`<div class="sl-field" data-dim="${d}"><div class="sl-lab">${DIM_LAB[d]}<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div><div class="dd" id="x3_dd-${d}"><button type="button" class="dd-btn">全部 <span class="cnt"></span></button><div class="dd-panel"><input class="dd-search" placeholder="搜索${DIM_LAB[d]}…"/><div class="dd-list"></div></div></div></div>`).join("");
  DIMS.forEach(d=>{
    const dd=document.getElementById("x3_dd-"+d);
    dd.querySelector(".dd-btn").addEventListener("click",e=>{e.stopPropagation();document.querySelectorAll("#x3_viewDetail .dd.open").forEach(x=>{if(x!==dd)x.classList.remove("open");});dd.classList.toggle("open");});
    dd.querySelector(".dd-panel").addEventListener("click",e=>e.stopPropagation());
    const search=dd.querySelector(".dd-search");
    search.addEventListener("input",e=>{const v=e.target.value.trim().toLowerCase();dd.querySelectorAll(".dd-item").forEach(it=>it.classList.toggle("hide",!!v&&!it.dataset.t.includes(v)));});
    search.addEventListener("keydown",e=>{
      if(e.key!=="Enter") return;
      e.preventDefault();
      const vis=[...dd.querySelectorAll(".dd-item")].filter(it=>!it.classList.contains("hide"));
      if(!vis.length) return;
      xst.sel[d].clear(); xst.sel[d].add(+vis[0].dataset.idx);
      dd.classList.remove("open"); renderL2();
    });
    dd.querySelector(".dd-list").addEventListener("change",e=>{
      const box=e.target; if(!box.matches("input"))return;
      const set=xst.sel[d], checks=[...dd.querySelectorAll("input")];
      set.clear(); checks.forEach(c=>{if(c.checked) set.add(+c.dataset.v);});
      if(set.size===checks.length) set.clear();
      renderL2();
    });
    dd.querySelector(".dd-list").addEventListener("click",e=>{
      const name=e.target.closest(".dd-name"); if(!name) return;
      e.preventDefault(); e.stopPropagation();
      xst.sel[d].clear(); xst.sel[d].add(+name.parentElement.dataset.idx);
      dd.classList.remove("open"); renderL2();
    });
    dd.closest(".sl-field").querySelectorAll("[data-act]").forEach(b=>b.addEventListener("click",()=>{
      if(b.dataset.act==="clear") xst.sel[d].clear();
      else {const Dd=l2pack().dict; xopt(d).forEach(o=>{const idx=Dd[d].indexOf(o.v); if(idx>=0) xst.sel[d].add(idx);});}
      renderL2();
    }));
  });
}
function fillXSlicers(){
  DIMS.forEach(d=>{
    const dd=document.getElementById("x3_dd-"+d), list=dd.querySelector(".dd-list"), btn=dd.querySelector(".dd-btn"), set=xst.sel[d];
    const Dd=l2pack().dict, opts=xopt(d);
    list.innerHTML=opts.map(o=>{const idx=Dd[d].indexOf(o.v);const on=!set.size||set.has(idx);return `<div class="dd-item" data-t="${esc(String(o.v).toLowerCase())}" data-idx="${idx}"><input type="checkbox" data-v="${idx}" ${on?"checked":""}/><span class="dd-name">${esc(o.v)}</span><span class="m">${fmt(o.amt,1)}</span></div>`;}).join("");
    const cnt=btn.querySelector(".cnt");
    if(!set.size){btn.firstChild.textContent="全部 ";cnt.textContent=`${opts.length}`;cnt.className="cnt";}
    else {btn.firstChild.textContent="";cnt.textContent=`已选 ${set.size}/${opts.length}`;cnt.className="cnt on";}
  });
}
function renderL2Time(){
  const ylab=v=>v==="2026"?"2026 (1–11)":v==="2025"?"2025 (全年)":v;
  function bar(id,list,set,lab){const el=document.getElementById(id); if(!el) return; el.innerHTML=list.map(v=>`<button type="button" class="chip${set.has(v)?" on":""}" data-v="${v}">${lab?lab(v):v}</button>`).join("");}
  bar("x3_syChips",SY_LIST,xst.sy,ylab); bar("x3_otChips",OT_LIST,xst.ot,null); bar("x3_cyChips",CY_LIST,xst.cy,ylab);
  const sb=document.getElementById("x3_btnSyBoth"); if(sb) sb.classList.toggle("on", bothYears(xst.sy));
  const cb=document.getElementById("x3_btnCyBoth"); if(cb) cb.classList.toggle("on", bothYears(xst.cy));
}
function xstVals(dim){
  const set=xst.sel[dim]; if(!set.size) return null;
  return new Set([...set].map(i=>l2pack().dict[dim][i]));
}
function matchInflowScan(r){
  if(xst.sy.size&&!xst.sy.has(r.sy)) return false;
  if(xst.ot.size&&!xst.ot.has(r.ot)) return false;
  for(const d of DIMS){ if(d==="pv") continue; const vs=xstVals(d); if(vs&&!vs.has(r[d])) return false; }
  if(xst.q){ const hay=(r.pv+" "+r.p+" "+r.s+" "+r.rg+" "+r.ar+" "+(r.gfm||"")).toLowerCase(); if(!hay.includes(xst.q)) return false; }
  return true;
}
function matchInflowCons(r){
  if(xst.cy.size&&!xst.cy.has(r.cy)) return false;
  for(const d of CONS_DIMS){ if(d==="pv") continue; const vs=xstVals(d); if(vs&&!vs.has(r[d])) return false; }
  if(xst.q){ const hay=(r.pv+" "+r.p+" "+r.s+" "+r.rg+" "+r.ar+" "+(r.gfm||"")).toLowerCase(); if(!hay.includes(xst.q)) return false; }
  return true;
}
function pvBlank(){return {remB:0,remC:0,botB:0,botC:0,cons:0};}
function pvAdd(o,p){o.remB+=p.remB||0;o.remC+=p.remC||0;o.botB+=p.botB||0;o.botC+=p.botC||0;o.cons+=p.cons||0;}
function buildPvTree(){
  const root=new Map();
  function node(map,k){let n=map.get(k); if(!n){n={k,...pvBlank(),ch:new Map()}; map.set(k,n);} return n;}
  function bump(pv,p,s,part){
    pv=pv||"(空)"; p=p||"(空)"; s=s||"(空)";
    const a=node(root,pv), b=node(a.ch,p), c=node(b.ch,s);
    pvAdd(a,part); pvAdd(b,part); pvAdd(c,part);
  }
  SCAN.forEach(r=>{if(matchInflowScan(r)) bump(r.pv,r.p,r.s,{remB:r.rem||0,botB:r.remBot||0});});
  SCANC.forEach(r=>{if(matchInflowScan(r)) bump(r.pv,r.p,r.s,{remC:r.rem||0,botC:r.remBot||0});});
  CONS.forEach(r=>{if(matchInflowCons(r)) bump(r.pv,r.p,r.s,{cons:r.cons||0});});
  const sortN=(a,b)=>b.remB-a.remB||b.cons-a.cons||String(a.k).localeCompare(b.k,"zh");
  const provs=[...root.values()].sort(sortN);
  provs.forEach(pv=>{pv.list=[...pv.ch.values()].sort(sortN); pv.list.forEach(p=>{p.list=[...p.ch.values()].sort(sortN);});});
  return provs;
}
function pvRateTd(a,b){
  const r=rate(a,b);
  return `<td class="num${r==null?"":" "+rateClass(r)}">${pct(r)}</td>`;
}
function pvTds(n){
  return `<td class="num">${fmt(n.remB,1)}</td><td class="num">${fmt(n.remC,1)}</td><td class="num">${fmt(n.cons,1)}</td>${pvRateTd(n.remB,n.cons)}${pvRateTd(n.remC,n.cons)}<td class="num">${int(n.botB)}</td><td class="num">${int(n.botC)}</td>`;
}
function renderPvOverview(){
  const tree=buildPvTree();
  const tot=pvBlank(); tree.forEach(p=>pvAdd(tot,p));
  const kpi=document.getElementById("x3_kpisPv");
  if(kpi) kpi.innerHTML=`
    <div class="kpi rem"><div class="lab">异地流入K · 按瓶</div><div class="val">${fmt(tot.remB,1)}</div><div class="sub">${int(tot.botB)} 瓶</div></div>
    <div class="kpi rem"><div class="lab">异地流入K · 按件</div><div class="val">${fmt(tot.remC,1)}</div><div class="sub">${int(tot.botC)} 件</div></div>
    <div class="kpi tot"><div class="lab">消耗金额K</div><div class="val">${fmt(tot.cons,1)}</div><div class="sub">${int(tree.length)} 个查询省</div></div>
    <div class="kpi g"><div class="lab">流入/消耗 · 按瓶</div><div class="val">${pct(rate(tot.remB,tot.cons))}</div><div class="sub">仅异地</div></div>
    <div class="kpi g"><div class="lab">流入/消耗 · 按件</div><div class="val">${pct(rate(tot.remC,tot.cons))}</div><div class="sub">仅异地</div></div>`;
  const open=xst.pvOpen, empty='<td class="pv-empty">—</td>'; let html="";
  tree.forEach(pv=>{
    const pk=pv.k, pop=open.has(pk);
    html+=`<tr class="pv-row lv-p" data-k="${esc(pk)}"><td class="pv-name"><i class="pv-caret">${pop?"▾":"▸"}</i>${esc(pv.k)}</td>${empty}${empty}${pvTds(pv)}</tr>`;
    if(!pop) return;
    pv.list.forEach(p=>{
      const dk=pk+"\t"+p.k, dop=open.has(dk);
      html+=`<tr class="pv-row lv-d" data-k="${esc(dk)}">${empty}<td class="pv-name"><i class="pv-caret">${dop?"▾":"▸"}</i>${esc(p.k)}</td>${empty}${pvTds(p)}</tr>`;
      if(!dop) return;
      p.list.forEach(s=>{ html+=`<tr class="lv-s">${empty}${empty}<td>${esc(s.k)}</td>${pvTds(s)}</tr>`; });
    });
  });
  document.getElementById("x3_tbodyPv").innerHTML=html||`<tr><td colspan="10" class="pv-empty">无数据</td></tr>`;
  document.getElementById("x3_tfootPv").innerHTML=`<tr><td colspan="3">合计</td>${pvTds(tot)}</tr>`;
  const cap=document.getElementById("x3_capPvTree"); if(cap) cap.textContent=`${tree.length} 个查询省`;
}
function renderL2(){
  const ml=modeLab();
  const pvMode=xst.gm==="pv";
  const bc=document.querySelector("#x3_viewDetail .bc b");
  const h1=document.querySelector("#x3_viewDetail h1");
  const meta=document.querySelector("#x3_viewDetail .topbar .meta");
  renderL2Time();
  fillXSlicers();
  const stageBot=document.getElementById("x3_stageBot"), stagePv=document.getElementById("x3_stagePv");
  if(stageBot) stageBot.classList.toggle("off", pvMode);
  if(stagePv) stagePv.classList.toggle("off", !pvMode);
  const fb=document.getElementById("x3_filterBkt"); if(fb) fb.classList.toggle("off", pvMode);
  const cw=document.getElementById("x3_cyWrap"); if(cw) cw.classList.toggle("off", !pvMode);
  const pf=document.querySelector('#x3_slicerBody [data-dim="pv"]'); if(pf) pf.classList.toggle("dim-off", pvMode);
  if(pvMode){
    if(bc) bc.textContent="异地流入 · 查询省总览";
    if(h1) h1.innerHTML=`查询省总览 · 仅异地流入<span class="unit">金额单位：K</span>`;
    if(meta) meta.textContent="流入＝该查询省异地扫码（本地不计）· 消耗＝该省消耗 · 点省看产品，点产品看规格 · 查询省切片已忽略";
    renderPvOverview();
    return;
  }
  if(bc) bc.textContent=`异地扫码金额（${ml}）· 箱码分层明细`;
  if(h1) h1.innerHTML=`异地扫码金额（${ml}）· 箱码分层看板<span class="unit">金额单位：K</span>`;
  if(meta) meta.textContent=mode==="case"?"下钻带入总览切片 · 每个箱码记整箱总价，与瓶数无关":"下钻带入总览切片 · 箱码由过滤后的去重瓶再汇总";
  const boxes=boxesOf();
  const tot={cases:boxes.length,bots:boxes.reduce((s,b)=>s+b.bots,0),amt:boxes.reduce((s,b)=>s+b.amt,0)};
  const one=boxes.filter(b=>b.bots===1), multi=boxes.filter(b=>b.bots>=2);
  const so=[0,1,2].map(i=>boxes.filter(b=>b.ok===i));
  const sum=(arr,k)=>arr.reduce((s,b)=>s+b[k],0);
  const kpi=document.getElementById("x3_kpis");
  if(xst.gm==="bot"){
    kpi.innerHTML=`
      <div class="kpi tot"><div class="lab">异地扫码金额K（${ml}）</div><div class="val">${fmt(tot.amt,2)}</div><div class="sub">箱码 ${int(tot.cases)} · 去重瓶码 ${int(tot.bots)}</div></div>
      <div class="kpi g"><div class="lab">箱均瓶码数</div><div class="val">${tot.cases?(tot.bots/tot.cases).toFixed(2):"—"}</div><div class="sub">箱均金额 ${tot.cases?(tot.amt/tot.cases).toFixed(3):"—"}K</div></div>
      <div class="kpi one"><div class="lab">单瓶箱码金额K</div><div class="val">${fmt(sum(one,"amt"),1)}</div><div class="sub">${pct(tot.amt?sum(one,"amt")/tot.amt:null)} · ${int(one.length)} 箱</div></div>
      <div class="kpi multi"><div class="lab">多瓶箱码金额K（≥2）</div><div class="val">${fmt(sum(multi,"amt"),1)}</div><div class="sub">${pct(tot.amt?sum(multi,"amt")/tot.amt:null)} · ${int(multi.length)} 箱</div></div>
      <div class="kpi g"><div class="lab">达标金额K</div><div class="val">${fmt(sum(so[0],"amt"),1)}</div><div class="sub">${pct(tot.amt?sum(so[0],"amt")/tot.amt:null)} · ${int(so[0].length)} 箱</div></div>
      <div class="kpi multi"><div class="lab">未达标金额K</div><div class="val">${fmt(sum(so[1],"amt"),1)}</div><div class="sub">${pct(tot.amt?sum(so[1],"amt")/tot.amt:null)} · ${int(so[1].length)} 箱</div></div>
      <div class="kpi tot"><div class="lab">无箱规金额K</div><div class="val">${fmt(sum(so[2],"amt"),1)}</div><div class="sub">${int(so[2].length)} 箱</div></div>`;
  } else {
    kpi.innerHTML=`
      <div class="kpi tot"><div class="lab">异地扫码金额K（${ml}）</div><div class="val">${fmt(tot.amt,2)}</div><div class="sub">箱码 ${int(tot.cases)} · 去重瓶码 ${int(tot.bots)}</div></div>
      <div class="kpi g"><div class="lab">达标金额K</div><div class="val">${fmt(sum(so[0],"amt"),1)}</div><div class="sub">${pct(tot.amt?sum(so[0],"amt")/tot.amt:null)} · ${int(so[0].length)} 箱</div></div>
      <div class="kpi multi"><div class="lab">未达标金额K</div><div class="val">${fmt(sum(so[1],"amt"),1)}</div><div class="sub">${pct(tot.amt?sum(so[1],"amt")/tot.amt:null)} · ${int(so[1].length)} 箱</div></div>
      <div class="kpi tot"><div class="lab">无箱规金额K</div><div class="val">${fmt(sum(so[2],"amt"),1)}</div><div class="sub">${int(so[2].length)} 箱</div></div>
      <div class="kpi one"><div class="lab">单瓶箱码金额K</div><div class="val">${fmt(sum(one,"amt"),1)}</div><div class="sub">${int(one.length)} 箱</div></div>
      <div class="kpi multi"><div class="lab">多瓶箱码金额K</div><div class="val">${fmt(sum(multi,"amt"),1)}</div><div class="sub">${int(multi.length)} 箱</div></div>
      <div class="kpi g"><div class="lab">箱均瓶码数</div><div class="val">${tot.cases?(tot.bots/tot.cases).toFixed(2):"—"}</div><div class="sub"></div></div>`;
  }
  const labs=xst.gm==="bot"?BKT:OKL, idx=b=>xst.gm==="bot"?b.bi:b.ok;
  const groups=labs.map((lab,i)=>{const arr=boxes.filter(b=>idx(b)===i);return {lab,cases:arr.length,bots:sum(arr,"bots"),amt:sum(arr,"amt")};});
  document.getElementById("x3_tBkt").textContent=xst.gm==="bot"?"分层汇总 · 按箱码内去重瓶码数":"分层汇总 · 按 10% 标准";
  document.getElementById("x3_tbodyBkt").innerHTML=groups.map(g=>`<tr><td>${g.lab}</td><td class="num">${int(g.cases)}</td><td class="num">${pct(tot.cases?g.cases/tot.cases:null)}</td><td class="num">${int(g.bots)}</td><td class="num">${fmt(g.amt,2)}</td><td class="num">${pct(tot.amt?g.amt/tot.amt:null)}</td><td class="num">${g.cases?(g.bots/g.cases).toFixed(2):"—"}</td><td class="num">${g.cases?(g.amt/g.cases).toFixed(3):"—"}</td><td class="num">${g.bots?(g.amt/g.bots).toFixed(4):"—"}</td></tr>`).join("");
  document.getElementById("x3_tfootBkt").innerHTML=`<tr><td>合计</td><td class="num">${int(tot.cases)}</td><td class="num">100%</td><td class="num">${int(tot.bots)}</td><td class="num">${fmt(tot.amt,2)}</td><td class="num">100%</td><td class="num">${tot.cases?(tot.bots/tot.cases).toFixed(2):"—"}</td><td class="num">${tot.cases?(tot.amt/tot.cases).toFixed(3):"—"}</td><td class="num">${tot.bots?(tot.amt/tot.bots).toFixed(4):"—"}</td></tr>`;
  document.getElementById("x3_noteBkt").innerHTML=xst.gm==="bot"
    ?(mode==="case"?'<strong>单瓶箱码</strong>＝该箱只命中 1 个去重瓶码，按件计仍记整箱总价，是金额放大主因。':'<strong>单瓶箱码</strong>＝该箱码只命中 1 个去重瓶码；<strong>多瓶箱码</strong>＝≥2 个瓶码。按瓶计按下钻切片后的瓶再汇总。')
    :'达标＝实际码数 ≥ 箱规码数 × 10%（不取整）。';
  const amtNote=document.getElementById("x3_amtNote");
  if(amtNote) amtNote.innerHTML=mode==="case"
    ?'<strong>金额口径：</strong>按件计，每个箱码记 Mapping 整箱总价÷1000，与码数无关。分层只改变归类，不改变总额。10% 标准＝箱规码数×10%，不取整。'
    :'<strong>金额口径：</strong>按瓶计，箱码金额＝箱内过滤后去重瓶的单瓶金额合计。10% 标准＝箱规码数×10%，不取整。';
  const hist=Array.from({length:21},(_,i)=>({n:0,amt:0,ok:[0,0,0]}));
  boxes.forEach(b=>{const i=Math.min(b.bots,21)-1; if(i>=0){hist[i].n++;hist[i].amt+=b.amt;hist[i].ok[b.ok]++;}});
  const hmax=Math.max(...hist.map(h=>xst.histMode==="amt"?h.amt:h.n),1);
  document.getElementById("x3_lgHist").innerHTML='<span><i class="s0"></i>达标</span><span><i class="s1"></i>未达标</span><span><i class="s2"></i>无箱规</span>';
  document.getElementById("x3_hist").innerHTML=hist.map((h,i)=>{
    const v=xst.histMode==="amt"?h.amt:h.n, ht=Math.max(2,v/hmax*170);
    const t=h.ok.reduce((a,b)=>a+b,0)||1;
    return `<div class="hb" title="${i+1}${i===20?"+":""}瓶"><div class="stk" style="height:${ht}px"><i class="s0" style="height:${h.ok[0]/t*100}%"></i><i class="s1" style="height:${h.ok[1]/t*100}%"></i><i class="s2" style="height:${h.ok[2]/t*100}%"></i></div><div class="t">${i===20?"21+":i+1}</div></div>`;
  }).join("");
  const cross=BKT.map((lab,i)=>{const arr=boxes.filter(b=>b.bi===i);const g=[0,1,2].map(o=>arr.filter(b=>b.ok===o));return {lab,g,tot:arr};});
  document.getElementById("x3_tbodyX").innerHTML=cross.map(c=>{
    const a=c.g.map(x=>({n:x.length,amt:sum(x,"amt")})), t=c.tot.length, ta=sum(c.tot,"amt");
    const okRate=t?(a[0].n/(a[0].n+a[1].n||1)):null;
    return `<tr><td>${c.lab}</td><td class="num">${int(a[0].n)}</td><td class="num">${fmt(a[0].amt,1)}</td><td class="num">${pct(ta?a[0].amt/ta:null)}</td><td class="num">${int(a[1].n)}</td><td class="num">${fmt(a[1].amt,1)}</td><td class="num">${pct(ta?a[1].amt/ta:null)}</td><td class="num">${int(a[2].n)}</td><td class="num">${fmt(a[2].amt,1)}</td><td class="num">${int(t)}</td><td class="num">${fmt(ta,1)}</td><td class="num rate">${pct(t?(a[0].n/(a[0].n+a[1].n)):null)}</td></tr>`;
  }).join("");
  const allOk=[0,1,2].map(i=>boxes.filter(b=>b.ok===i));
  document.getElementById("x3_tfootX").innerHTML=`<tr><td>合计</td><td class="num">${int(allOk[0].length)}</td><td class="num">${fmt(sum(allOk[0],"amt"),1)}</td><td></td><td class="num">${int(allOk[1].length)}</td><td class="num">${fmt(sum(allOk[1],"amt"),1)}</td><td></td><td class="num">${int(allOk[2].length)}</td><td class="num">${fmt(sum(allOk[2],"amt"),1)}</td><td class="num">${int(tot.cases)}</td><td class="num">${fmt(tot.amt,1)}</td><td class="num rate">${pct(tot.cases?(allOk[0].length/(allOk[0].length+allOk[1].length||1)):null)}</td></tr>`;
  function stackBars(host, items, labFn){
    const max=Math.max(...items.map(x=>x.amt),1);
    host.innerHTML=items.map(it=>{
      const segs=labs.map((lab,i)=>{const a=it.g[i]||0;return `<div class="bar-fill ${xst.gm==="bot"?"b"+i:"s"+i}" style="width:${it.amt?(a/it.amt*100):0}%"></div>`;}).join("");
      return `<div class="bar-row"><div class="bar-lab">${esc(labFn(it))}</div><div class="bar-track">${segs}</div><div class="bar-val">${fmt(it.amt,1)}</div></div>`;
    }).join("")||'<div style="color:#94a3b8">无数据</div>';
  }
  const byRg=new Map();
  boxes.forEach(b=>{const c=byRg.get(b.rg)||{rg:b.rg,amt:0,g:labs.map(()=>0)};c.amt+=b.amt;c.g[idx(b)]+=b.amt;byRg.set(b.rg,c);});
  document.getElementById("x3_lg1").innerHTML=labs.map((l,i)=>`<span><i class="${xst.gm==="bot"?"b"+i:"s"+i}"></i>${l}</span>`).join("");
  stackBars(document.getElementById("x3_chartRg"), [...byRg.values()].sort((a,b)=>b.amt-a.amt), x=>x.rg);
  const byP=new Map();
  boxes.forEach(b=>{const c=byP.get(b.p)||{p:b.p,amt:0,g:labs.map(()=>0)};c.amt+=b.amt;c.g[idx(b)]+=b.amt;byP.set(b.p,c);});
  stackBars(document.getElementById("x3_chartP"), [...byP.values()].sort((a,b)=>b.amt-a.amt).slice(0,12), x=>x.p);
  const focus=xst.gm==="bot"?boxes.filter(b=>b.bots===1):boxes.filter(b=>b.ok===1);
  const byF=new Map();
  focus.forEach(b=>{const k=b.p+" "+b.s;const c=byF.get(k)||{k,amt:0};c.amt+=b.amt;byF.set(k,c);});
  document.getElementById("x3_tFocus").textContent=(xst.gm==="bot"?"单瓶箱码":"未达标箱码")+"金额 Top12";
  const farr=[...byF.values()].sort((a,b)=>b.amt-a.amt).slice(0,12); const fmax=Math.max(...farr.map(x=>x.amt),1);
  document.getElementById("x3_chartFocus").innerHTML=farr.map(x=>`<div class="bar-row"><div class="bar-lab">${esc(x.k)}</div><div class="bar-track"><div class="bar-fill ${xst.gm==="bot"?"b0":"s1"}" style="width:${x.amt/fmax*100}%"></div></div><div class="bar-val">${fmt(x.amt,1)}</div></div>`).join("")||'<div style="color:#94a3b8">无数据</div>';
  const pv=new Map();
  boxes.forEach(b=>{const k=b.p+"\t"+b.s;const c=pv.get(k)||{p:b.p,s:b.s,cases:0,bots:0,amt:0,g:labs.map(()=>0),codes:b.codes,std:b.std,okN:0,okD:0};c.cases++;c.bots+=b.bots;c.amt+=b.amt;c.g[idx(b)]+=b.amt;if(b.ok!==2){c.okD++;if(b.ok===0)c.okN++;}pv.set(k,c);});
  let pvRows=[...pv.values()].map(r=>{r.okRate=r.okD?r.okN/r.okD:null;r.avgBot=r.cases?r.bots/r.cases:0;r.focusShare=r.amt?r.g[xst.gm==="bot"?0:1]/r.amt:0;return r;});
  const pk=xst.pvKey, pd=xst.pvDir==="asc"?1:-1;
  pvRows.sort((a,b)=>((a[pk]??-1)-(b[pk]??-1))*pd || String(a.p).localeCompare(b.p,"zh"));
  document.getElementById("x3_pvHead").innerHTML=["#","产品","规格","箱码数","瓶码数","金额K",...labs.map(l=>l+"K"),xst.gm==="bot"?"单瓶金额占比":"未达标金额占比","箱规码数","10%标准","箱码达标率","箱均瓶数"].map((h,i)=>`<th class="${i>=3?"num":""}">${h}</th>`).join("");
  document.getElementById("x3_tbodyPivot").innerHTML=pvRows.map((r,i)=>`<tr><td class="seq">${i+1}</td><td>${esc(r.p)}</td><td>${esc(r.s)}</td><td class="num">${int(r.cases)}</td><td class="num">${int(r.bots)}</td><td class="num">${fmt(r.amt,2)}</td>${r.g.map(v=>`<td class="num">${fmt(v,2)}</td>`).join("")}<td class="num">${pct(r.focusShare)}</td><td class="num">${r.codes==null?"—":fmt(r.codes,1)}</td><td class="num">${r.std==null?"—":fmt(r.std,2)}</td><td class="num">${pct(r.okRate)}</td><td class="num">${r.avgBot.toFixed(2)}</td></tr>`).join("");
  document.getElementById("x3_capPivot").textContent=`共 ${pvRows.length} 组`;
  const sku=new Map();
  boxes.forEach(b=>{
    const k=b.p+"\t"+b.s;
    let r=sku.get(k);
    if(!r){r={p:b.p,s:b.s,cases:0,amt:0,g:Array(CNT_BKT.length).fill(0)};sku.set(k,r);}
    r.cases++; r.amt+=b.amt; r.g[cntBktOf(b.bots)]++;
  });
  const skuCols=[{k:"p",lab:"产品"},{k:"s",lab:"规格"},{k:"cases",lab:"总数",num:1},...CNT_BKT.flatMap((_,i)=>[{k:"g"+i,lab:i<10?(i+1)+"瓶/1件":"11瓶+/1件",num:1},{k:"sh"+i,lab:"占比",num:1}])];
  const sk=xst.skuKey, sd=xst.skuDir==="asc"?1:-1;
  function skuVal(r){
    if(sk==="p") return r.p; if(sk==="s") return r.s; if(sk==="cases") return r.cases;
    if(sk.startsWith("g")) return r.g[+sk.slice(1)]||0;
    if(sk.startsWith("sh")){const i=+sk.slice(2); return r.cases?r.g[i]/r.cases:null;}
    return r.amt;
  }
  const skuRows=[...sku.values()].sort((a,b)=>{
    const va=skuVal(a), vb=skuVal(b);
    const str=typeof va==="string"||typeof vb==="string";
    let c=0;
    if(str) c=String(va??"").localeCompare(String(vb??""),"zh")*sd;
    else {
      const na=va==null||Number.isNaN(va), nb=vb==null||Number.isNaN(vb);
      if(na||nb) c=na&&nb?0:(na?1:-1); else c=(va-vb)*sd;
    }
    return c||String(a.p).localeCompare(b.p,"zh")||String(a.s).localeCompare(b.s,"zh");
  });
  document.getElementById("x3_skuHead").innerHTML=skuCols.map(c=>`<th class="sortable${c.num?" num":""}" data-k="${c.k}">${c.lab}<span class="sort-ind">↕</span></th>`).join("");
  document.querySelectorAll("#x3_tblSku th.sortable").forEach(th=>{th.classList.toggle("sort-asc",th.dataset.k===sk&&xst.skuDir==="asc");th.classList.toggle("sort-desc",th.dataset.k===sk&&xst.skuDir==="desc");});
  function skuShareTd(n,cases){
    const r=cases?n/cases:null;
    const a=r>0?Math.min(0.35,r*0.35):0;
    return a?`<td class="num sku-sh" style="--sh:${a.toFixed(3)}">${pct(r)}</td>`:`<td class="num">${pct(r)}</td>`;
  }
  document.getElementById("x3_tbodySku").innerHTML=skuRows.map(r=>`<tr><td>${esc(r.p)}</td><td>${esc(r.s)}</td><td class="num">${int(r.cases)}</td>${r.g.map(n=>`<td class="num">${int(n)}</td>${skuShareTd(n,r.cases)}`).join("")}</tr>`).join("");
  document.getElementById("x3_capSku").textContent=`共 ${skuRows.length} 组`;
  const noteSku=document.getElementById("x3_noteSku");
  if(noteSku) noteSku.innerHTML='<strong>口径：</strong>总数＝该产品规格箱码合计，等于各档之和。「n瓶/1件」＝去重瓶码数=n 的箱码数；11瓶+＝≥11。「占比」＝该档箱码数÷总数，空档记 0。按去重瓶码数分层，不随「按 10% 标准」切换。';
  document.getElementById("x3_bktChips").innerHTML=BKT.map((l,i)=>`<button type="button" class="chip${xst.bkt.has(i)?" on":""}" data-bkt="${i}">${l}</button>`).join("");
  document.getElementById("x3_okChips").innerHTML=OKL.map((l,i)=>`<button type="button" class="chip${xst.okf.has(i)?" on":""}" data-ok="${i}">${l}</button>`).join("");
}

function copySel(){const D=l2pack().dict; DIMS.forEach(d=>{xst.sel[d]=new Set(); const vals=[...state.sel[d]]; if(!vals.length)return; vals.forEach(v=>{const i=D[d].indexOf(v); if(i>=0) xst.sel[d].add(i);});}); xst.sy=new Set(sySel); xst.cy=new Set(cySel); xst.ot=new Set(otSel); xst.q=state.q; document.getElementById("x3_q").value=state.q;}
function openL2(){copySel(); document.getElementById("lv1").classList.add("off"); document.getElementById("x3_viewDetail").classList.add("on"); renderL2();}
function closeL2(){document.getElementById("x3_viewDetail").classList.remove("on"); document.getElementById("lv1").classList.remove("off");}

function cmatch(r,ex){
  const D=cntpack().dict;
  const map={rg:1,ar:2,pv:3,gfm:5,p:6,s:7,ba:8,wx:9,py:10};
  if(cst.sy.size&&!cst.sy.has(D.sy[r[11]])) return false;
  if(cst.ot.size&&!cst.ot.has(D.ot[r[4]])) return false;
  for(const d of DIMS){if(ex&&d===ex)continue;const set=cst.sel[d];if(!set.size)continue;if(!set.has(r[map[d]]))return false;}
  if(cst.q){const hay=(D.box[r[0]]+" "+D.rg[r[1]]+" "+D.ar[r[2]]+" "+D.pv[r[3]]+" "+D.ot[r[4]]+" "+D.gfm[r[5]]+" "+D.p[r[6]]+" "+D.s[r[7]]+" "+(D.py[r[10]]||"")).toLowerCase();if(!hay.includes(cst.q))return false;}
  return true;
}
function boxesCnt(kind,ex,ignore){
  const pack=cntpack(), D=pack.dict;
  const m=new Map();
  for(const r of pack.rows){
    if(kind==="loc"&&r[12]!==0) continue;
    if(kind==="rem"&&r[12]!==1) continue;
    if(!cmatch(r,ex)) continue;
    const key=r[0]+"|"+r[11]+"|"+r[12];
    let b=m.get(key);
    if(!b){
      b={rg:D.rg[r[1]],ar:D.ar[r[2]],pv:D.pv[r[3]],ot:D.ot[r[4]],gfm:D.gfm[r[5]],p:D.p[r[6]],s:D.s[r[7]],ba:D.ba[r[8]],wx:D.wx[r[9]],py:D.py[r[10]],bots:0,codes:r[14],std:r[15],lf:r[12]};
      m.set(key,b);
    }
    b.bots+=r[13]||0;
  }
  const arr=[...m.values()];
  arr.forEach(b=>{b.bi=cntBktOf(b.bots);b.ok=okOf(b.bots,b.std);});
  return arr.filter(b=>{
    if(ignore!=="bkt"&&cst.bkt.size&&!cst.bkt.has(b.bi)) return false;
    if(ignore!=="ok"&&cst.okf.size&&!cst.okf.has(b.ok)) return false;
    return true;
  });
}
function copt(dim){
  const pack=cntpack(), D=pack.dict;
  const ix={rg:1,ar:2,pv:3,gfm:5,p:6,s:7,ba:8,wx:9,py:10};
  const map=new Map();
  for(const r of pack.rows){if(!cmatch(r,dim))continue;const v=r[ix[dim]];const c=map.get(v)||{v:D[dim][v],n:0};c.n+=r[13]||0;map.set(v,c);}
  let arr=[...map.values()];
  arr.sort((a,b)=>b.n-a.n||String(a.v).localeCompare(String(b.v),"zh"));
  return arr;
}
function renderCSlicers(){
  const host=document.getElementById("x4_slicerBody");
  host.innerHTML=DIMS.map(d=>`<div class="sl-field" data-dim="${d}"><div class="sl-lab">${DIM_LAB[d]}<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div><div class="dd" id="x4_dd-${d}"><button type="button" class="dd-btn">全部 <span class="cnt"></span></button><div class="dd-panel"><input class="dd-search" placeholder="搜索${DIM_LAB[d]}…"/><div class="dd-list"></div></div></div></div>`).join("");
  DIMS.forEach(d=>{
    const dd=document.getElementById("x4_dd-"+d);
    dd.querySelector(".dd-btn").addEventListener("click",e=>{e.stopPropagation();document.querySelectorAll("#x4_viewCount .dd.open").forEach(x=>{if(x!==dd)x.classList.remove("open");});dd.classList.toggle("open");});
    dd.querySelector(".dd-panel").addEventListener("click",e=>e.stopPropagation());
    const search=dd.querySelector(".dd-search");
    search.addEventListener("input",e=>{const v=e.target.value.trim().toLowerCase();dd.querySelectorAll(".dd-item").forEach(it=>it.classList.toggle("hide",!!v&&!it.dataset.t.includes(v)));});
    search.addEventListener("keydown",e=>{
      if(e.key!=="Enter") return;
      e.preventDefault();
      const vis=[...dd.querySelectorAll(".dd-item")].filter(it=>!it.classList.contains("hide"));
      if(!vis.length) return;
      cst.sel[d].clear(); cst.sel[d].add(+vis[0].dataset.idx);
      dd.classList.remove("open"); renderCnt();
    });
    dd.querySelector(".dd-list").addEventListener("change",e=>{
      const box=e.target; if(!box.matches("input"))return;
      const set=cst.sel[d], checks=[...dd.querySelectorAll("input")];
      set.clear(); checks.forEach(c=>{if(c.checked) set.add(+c.dataset.v);});
      if(set.size===checks.length) set.clear();
      renderCnt();
    });
    dd.querySelector(".dd-list").addEventListener("click",e=>{
      const name=e.target.closest(".dd-name"); if(!name) return;
      e.preventDefault(); e.stopPropagation();
      cst.sel[d].clear(); cst.sel[d].add(+name.parentElement.dataset.idx);
      dd.classList.remove("open"); renderCnt();
    });
    dd.closest(".sl-field").querySelectorAll("[data-act]").forEach(b=>b.addEventListener("click",()=>{
      if(b.dataset.act==="clear") cst.sel[d].clear();
      else {const Dd=cntpack().dict; copt(d).forEach(o=>{const idx=Dd[d].indexOf(o.v); if(idx>=0) cst.sel[d].add(idx);});}
      renderCnt();
    }));
  });
}
function fillCSlicers(){
  DIMS.forEach(d=>{
    const dd=document.getElementById("x4_dd-"+d), list=dd.querySelector(".dd-list"), btn=dd.querySelector(".dd-btn"), set=cst.sel[d];
    const Dd=cntpack().dict, opts=copt(d);
    list.innerHTML=opts.map(o=>{const idx=Dd[d].indexOf(o.v);const on=!set.size||set.has(idx);return `<div class="dd-item" data-t="${esc(String(o.v).toLowerCase())}" data-idx="${idx}"><input type="checkbox" data-v="${idx}" ${on?"checked":""}/><span class="dd-name">${esc(o.v)}</span><span class="m">${int(o.n)}</span></div>`;}).join("");
    const cnt=btn.querySelector(".cnt");
    if(!set.size){btn.firstChild.textContent="全部 ";cnt.textContent=`${opts.length}`;cnt.className="cnt";}
    else {btn.firstChild.textContent="";cnt.textContent=`已选 ${set.size}/${opts.length}`;cnt.className="cnt on";}
  });
}
function renderCntTime(){
  const ylab=v=>v==="2026"?"2026 (1–11)":v==="2025"?"2025 (全年)":v;
  function bar(id,list,set,lab){document.getElementById(id).innerHTML=list.map(v=>`<button type="button" class="chip${set.has(v)?" on":""}" data-v="${v}">${lab?lab(v):v}</button>`).join("");}
  bar("x4_syChips",SY_LIST,cst.sy,ylab); bar("x4_otChips",OT_LIST,cst.ot,null);
  const sb=document.getElementById("x4_btnSyBoth"); if(sb) sb.classList.toggle("on", bothYears(cst.sy));
}
function bktHtml(groups, tot){
  const body=groups.map(g=>`<tr><td>${g.lab}</td><td class="num">${int(g.cases)}</td><td class="num">${pct(tot.cases?g.cases/tot.cases:null)}</td><td class="num">${int(g.bots)}</td><td class="num">${pct(tot.bots?g.bots/tot.bots:null)}</td><td class="num">${g.cases?(g.bots/g.cases).toFixed(2):"—"}</td></tr>`).join("");
  const foot=`<tr><td>合计</td><td class="num">${int(tot.cases)}</td><td class="num">100%</td><td class="num">${int(tot.bots)}</td><td class="num">100%</td><td class="num">${tot.cases?(tot.bots/tot.cases).toFixed(2):"—"}</td></tr>`;
  return {body,foot};
}
function fillBktTable(prefix, boxes){
  const tot={cases:boxes.length,bots:boxes.reduce((s,b)=>s+b.bots,0)};
  const labs=cst.gm==="bot"?CNT_BKT:OKL, idx=b=>cst.gm==="bot"?b.bi:b.ok;
  const groups=labs.map((lab,i)=>{const arr=boxes.filter(b=>idx(b)===i);return {lab,cases:arr.length,bots:arr.reduce((s,b)=>s+b.bots,0)};});
  const h=bktHtml(groups, tot);
  document.getElementById(prefix+"_tbody").innerHTML=h.body;
  document.getElementById(prefix+"_tfoot").innerHTML=h.foot;
  return tot;
}
function renderCnt(){
  const ml=modeLab();
  const bc=document.querySelector("#x4_viewCount .bc b"); if(bc) bc.textContent=`总 / 异地 / 本地分层对比（${ml}）`;
  const h1=document.querySelector("#x4_viewCount h1"); if(h1) h1.innerHTML=`总 / 异地 / 本地分层对比（${ml}）<span class="unit">计数 · 无金额</span>`;
  const meta=document.querySelector("#x4_viewCount .topbar .meta"); if(meta) meta.textContent="总箱码＝本地箱单元＋异地箱单元（同一物理箱可计两次）· 占比＝该表内占比";
  renderCntTime();
  fillCSlicers();
  const all=boxesCnt("all"), loc=boxesCnt("loc"), rem=boxesCnt("rem");
  const tot={cases:all.length,bots:all.reduce((s,b)=>s+b.bots,0)};
  const one=all.filter(b=>b.bots===1), multi=all.filter(b=>b.bots>=2);
  const so=[0,1,2].map(i=>all.filter(b=>b.ok===i));
  const locN=loc.length, remN=rem.length;
  document.getElementById("x4_kpis").innerHTML=`
    <div class="kpi tot"><div class="lab">总箱码数</div><div class="val">${int(tot.cases)}</div><div class="sub">本地 ${int(locN)} · 异地 ${int(remN)} · 可重复计</div></div>
    <div class="kpi tot"><div class="lab">总瓶码数</div><div class="val">${int(tot.bots)}</div><div class="sub">本地 ${int(loc.reduce((s,b)=>s+b.bots,0))} · 异地 ${int(rem.reduce((s,b)=>s+b.bots,0))}</div></div>
    <div class="kpi g"><div class="lab">箱均瓶码数</div><div class="val">${tot.cases?(tot.bots/tot.cases).toFixed(2):"—"}</div><div class="sub">总口径</div></div>
    <div class="kpi one"><div class="lab">单瓶箱码数</div><div class="val">${int(one.length)}</div><div class="sub">${pct(tot.cases?one.length/tot.cases:null)} · ${int(one.reduce((s,b)=>s+b.bots,0))} 瓶</div></div>
    <div class="kpi multi"><div class="lab">多瓶箱码数（≥2）</div><div class="val">${int(multi.length)}</div><div class="sub">${pct(tot.cases?multi.length/tot.cases:null)} · ${int(multi.reduce((s,b)=>s+b.bots,0))} 瓶</div></div>
    <div class="kpi g"><div class="lab">达标箱码数</div><div class="val">${int(so[0].length)}</div><div class="sub">${pct(tot.cases?so[0].length/tot.cases:null)}</div></div>
    <div class="kpi multi"><div class="lab">未达标箱码数</div><div class="val">${int(so[1].length)}</div><div class="sub">${pct(tot.cases?so[1].length/tot.cases:null)}</div></div>
    <div class="kpi tot"><div class="lab">无箱规箱码数</div><div class="val">${int(so[2].length)}</div><div class="sub">${pct(tot.cases?so[2].length/tot.cases:null)}</div></div>`;
  const tLab=cst.gm==="bot"?"分层汇总 · 按箱码内去重瓶码数":"分层汇总 · 按 10% 标准";
  document.getElementById("x4_tAll").textContent="总";
  document.getElementById("x4_tRem").textContent="异地";
  document.getElementById("x4_tLoc").textContent="本地";
  document.querySelector("#x4_viewCount .bkt-stack .bkt-all .cap").textContent=tLab+" · 总＝本地＋异地";
  document.querySelector("#x4_viewCount .bkt-stack .bkt-rem .cap").textContent=tLab;
  document.querySelector("#x4_viewCount .bkt-stack .bkt-loc .cap").textContent=tLab;
  fillBktTable("x4_all", all);
  fillBktTable("x4_rem", rem);
  fillBktTable("x4_loc", loc);
  document.getElementById("x4_noteBkt").innerHTML=cst.gm==="bot"
    ?'<strong>口径</strong>＝与异地明细相同：先按切片滤瓶，再按箱码汇总。<strong>总</strong>＝本地箱单元＋异地箱单元，同一物理箱两边都有扫码会计两次。'
    :'达标＝实际码数 ≥ 箱规码数 × 10%（不取整）。总口径同上，可重复计。';
  document.getElementById("x4_bktChips").innerHTML=CNT_BKT.map((l,i)=>`<button type="button" class="chip${cst.bkt.has(i)?" on":""}" data-bkt="${i}">${l}</button>`).join("");
  document.getElementById("x4_okChips").innerHTML=OKL.map((l,i)=>`<button type="button" class="chip${cst.okf.has(i)?" on":""}" data-ok="${i}">${l}</button>`).join("");
}
function copySelCnt(){const D=cntpack().dict; DIMS.forEach(d=>{cst.sel[d]=new Set(); const vals=[...state.sel[d]]; if(!vals.length)return; vals.forEach(v=>{const i=D[d].indexOf(v); if(i>=0) cst.sel[d].add(i);});}); cst.sy=new Set(sySel); cst.ot=new Set(otSel); cst.q=state.q; document.getElementById("x4_q").value=state.q;}
function openCnt(){copySelCnt(); document.getElementById("lv1").classList.add("off"); document.getElementById("x4_viewCount").classList.add("on"); renderCnt();}
function closeCnt(){document.getElementById("x4_viewCount").classList.remove("on"); document.getElementById("lv1").classList.remove("off");}

function dl(name,text){const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+text],{type:"text/csv"}));a.download=name;a.click();}
function exportL1(){
  const rows=sorted(cutGiftRows(aggregateRows()));
  let out="产品,规格,本地扫码K,异地扫码K,扫码合计K,消耗金额K,本地扫码率,异地扫码率,扫码率\n";
  rows.forEach(r=>out+=[r.p,r.s,r.loc,r.rem,r.scan,r.cons,r.locRate,r.remRate,r.rate].join(",")+"\n");
  dl("本地异地扫码率_"+modeLab()+"_当前切片.csv",out);
}
function exportL2Agg(){
  if(xst.gm==="pv"){
    const tree=buildPvTree();
    let out="层级,查询省,产品,规格,流入金额K按瓶,流入金额K按件,消耗金额K,流入消耗比按瓶,流入消耗比按件,流入扫码瓶数,流入扫码件数\n";
    const line=(lv,pv,p,s,n)=>{out+=[lv,pv,p,s,n.remB,n.remC,n.cons,rate(n.remB,n.cons),rate(n.remC,n.cons),n.botB,n.botC].join(",")+"\n";};
    tree.forEach(pv=>{
      line("省",pv.k,"","",pv);
      pv.list.forEach(p=>{
        line("产品",pv.k,p.k,"",p);
        p.list.forEach(s=>line("规格",pv.k,p.k,s.k,s));
      });
    });
    dl("异地流入_查询省总览.csv",out);
    return;
  }
  const boxes=boxesOf();
  let out="分层,箱码数,瓶码数,金额K\n";
  const labs=xst.gm==="bot"?BKT:OKL; const ix=b=>xst.gm==="bot"?b.bi:b.ok;
  labs.forEach((l,i)=>{const arr=boxes.filter(b=>ix(b)===i);out+=[l,arr.length,arr.reduce((s,b)=>s+b.bots,0),arr.reduce((s,b)=>s+b.amt,0)].join(",")+"\n";});
  dl("异地"+modeLab()+"_分层汇总.csv",out);
}
function exportL2Det(){
  const boxes=boxesOf();
  let out="箱码,产品,规格,大区,地区,查询省,出库类型,GFM,报备,微信ID,上年已出现,实际码数,瓶码分层,箱规码数,10%标准,达成倍数,达标,金额K\n";
  boxes.forEach(b=>out+=[b.box,b.p,b.s,b.rg,b.ar,b.pv,b.ot,b.gfm,b.ba,b.wx,b.py,b.bots,BKT[b.bi],b.codes,b.std,b.ach,OKL[b.ok],b.amt].join(",")+"\n");
  dl("异地"+modeLab()+"_箱码明细.csv",out);
}

document.addEventListener("click",()=>document.querySelectorAll(".dd.open").forEach(x=>x.classList.remove("open")));
DIMS.forEach(bindDd);
document.getElementById("q").addEventListener("input",e=>{state.q=e.target.value.trim().toLowerCase();renderAll();});
document.getElementById("prodChips").addEventListener("click",e=>{const b=e.target.closest("[data-prod]");if(!b)return;const p=b.dataset.prod;state.sel.p.has(p)?state.sel.p.delete(p):state.sel.p.add(p);renderAll();});
function fillYears(set, list){set.clear(); list.forEach(v=>set.add(v));}
document.getElementById("syChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(sySel,b.dataset.v);renderAll();});
document.getElementById("cyChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(cySel,b.dataset.v);renderAll();});
document.getElementById("otChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(otSel,b.dataset.v);renderAll();});
document.getElementById("btnSyBoth").onclick=()=>{fillYears(sySel,SY_LIST);renderAll();};
document.getElementById("btnCyBoth").onclick=()=>{fillYears(cySel,CY_LIST);renderAll();};
document.getElementById("x3_syChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(xst.sy,b.dataset.v);renderL2();});
document.getElementById("x3_otChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(xst.ot,b.dataset.v);renderL2();});
document.getElementById("x3_cyChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(xst.cy,b.dataset.v);renderL2();});
document.getElementById("x3_btnSyBoth").onclick=()=>{fillYears(xst.sy,SY_LIST);renderL2();};
document.getElementById("x3_btnCyBoth").onclick=()=>{fillYears(xst.cy,CY_LIST);renderL2();};
document.getElementById("modeTabs").addEventListener("click",e=>{
  const b=e.target.closest("[data-mode]"); if(!b) return;
  mode=b.dataset.mode;
  document.querySelectorAll("#modeTabs .tab").forEach(t=>t.classList.toggle("on",t===b));
  const ut=document.getElementById("unitTag"); if(ut) ut.textContent=modeLab();
  const ft=document.getElementById("footL1"); if(ft) ft.textContent="本地 / 异地扫码率看板 · "+modeLab()+" · 切片含报备 / 微信ID / 上年已出现";
  renderAll();
});
document.getElementById("btnExGift").onclick=()=>{state.exGift=!state.exGift;renderTable(aggregateRows());};
document.getElementById("btnReset").onclick=()=>{DIMS.forEach(d=>state.sel[d].clear());sySel.clear();sySel.add("2026");cySel.clear();cySel.add("2026");otSel.clear();state.q="";state.expanded.clear();state.exGift=false;document.getElementById("q").value="";renderAll();};
document.getElementById("btnExport").onclick=exportL1;
document.querySelector("#lv1 #tbl thead").addEventListener("click",e=>{const th=e.target.closest("th.sortable");if(!th)return;const k=th.dataset.k;if(state.sortKey===k)state.sortDir=state.sortDir==="desc"?"asc":"desc";else {state.sortKey=k;state.sortDir="desc";}renderAll();});
document.getElementById("tbody").addEventListener("click",e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  const k=tr.dataset.k; if(!k) return;
  if(state.expanded.has(k)) state.expanded.delete(k); else state.expanded.add(k);
  renderTable(sorted(aggregateRows()));
});
renderXSlicers();
document.getElementById("x3_btnBack").onclick=closeL2;
document.getElementById("x3_btnReset").onclick=()=>{DIMS.forEach(d=>xst.sel[d].clear());xst.sy=new Set(["2026"]);xst.cy=new Set(["2026"]);xst.ot.clear();xst.bkt.clear();xst.okf.clear();xst.pvOpen.clear();xst.q="";document.getElementById("x3_q").value="";xst.dtLimit=500;renderL2();};
document.getElementById("x3_seg").addEventListener("click",e=>{const b=e.target.closest("[data-gm]");if(!b)return;xst.gm=b.dataset.gm;document.querySelectorAll("#x3_seg button").forEach(x=>x.classList.toggle("on",x===b));renderL2();});
document.getElementById("x3_q").addEventListener("input",e=>{xst.q=e.target.value.trim().toLowerCase();renderL2();});
document.getElementById("x3_bktChips").addEventListener("click",e=>{const b=e.target.closest("[data-bkt]");if(!b)return;const i=+b.dataset.bkt;xst.bkt.has(i)?xst.bkt.delete(i):xst.bkt.add(i);renderL2();});
document.getElementById("x3_okChips").addEventListener("click",e=>{const b=e.target.closest("[data-ok]");if(!b)return;const i=+b.dataset.ok;xst.okf.has(i)?xst.okf.delete(i):xst.okf.add(i);renderL2();});
document.querySelector("#x3_viewDetail .filter-extra").addEventListener("click",e=>{const b=e.target.closest("[data-quick]");if(!b)return;if(b.dataset.quick==="one"){xst.bkt.clear();xst.bkt.add(0);}else {xst.bkt.clear();[1,2,3,4].forEach(i=>xst.bkt.add(i));}renderL2();});
document.querySelector("#x3_viewDetail [data-m='amt']").addEventListener("click",()=>{xst.histMode="amt";document.querySelectorAll("#x3_viewDetail .panel-h [data-m]").forEach(x=>x.classList.toggle("on",x.dataset.m==="amt"));renderL2();});
document.querySelector("#x3_viewDetail [data-m='case']").addEventListener("click",()=>{xst.histMode="case";document.querySelectorAll("#x3_viewDetail .panel-h [data-m]").forEach(x=>x.classList.toggle("on",x.dataset.m==="case"));renderL2();});
document.getElementById("x3_btnExportAgg").onclick=exportL2Agg;
document.getElementById("x3_btnExportDet").onclick=exportL2Det;
document.querySelector("#x3_tblSku thead").addEventListener("click",e=>{
  const th=e.target.closest("th.sortable"); if(!th) return;
  const k=th.dataset.k; if(xst.skuKey===k) xst.skuDir=xst.skuDir==="desc"?"asc":"desc"; else {xst.skuKey=k;xst.skuDir="desc";}
  renderL2();
});
document.getElementById("x3_tbodyPv").addEventListener("click",e=>{
  const tr=e.target.closest("tr.pv-row"); if(!tr) return;
  const k=tr.dataset.k; if(!k) return;
  xst.pvOpen.has(k)?xst.pvOpen.delete(k):xst.pvOpen.add(k);
  renderPvOverview();
});
function bindPanelFold(root){
  if(!root) return;
  root.addEventListener("click",e=>{
    if(e.target.closest("button,a,input,.chip,.seg,.dd")) return;
    const h=e.target.closest(".panel-h"); if(!h||!root.contains(h)) return;
    const p=h.closest(".panel"); if(p) p.classList.toggle("folded");
  });
}
bindPanelFold(document.getElementById("x3_viewDetail"));
bindPanelFold(document.getElementById("x4_viewCount"));
renderCSlicers();
document.getElementById("x4_btnBack").onclick=closeCnt;
document.getElementById("x4_btnReset").onclick=()=>{DIMS.forEach(d=>cst.sel[d].clear());cst.sy=new Set(["2026"]);cst.ot.clear();cst.bkt.clear();cst.okf.clear();cst.q="";document.getElementById("x4_q").value="";renderCnt();};
document.getElementById("x4_seg").addEventListener("click",e=>{const b=e.target.closest("[data-gm]");if(!b)return;cst.gm=b.dataset.gm;document.querySelectorAll("#x4_seg button").forEach(x=>x.classList.toggle("on",x===b));renderCnt();});
document.getElementById("x4_q").addEventListener("input",e=>{cst.q=e.target.value.trim().toLowerCase();renderCnt();});
document.getElementById("x4_bktChips").addEventListener("click",e=>{const b=e.target.closest("[data-bkt]");if(!b)return;const i=+b.dataset.bkt;cst.bkt.has(i)?cst.bkt.delete(i):cst.bkt.add(i);renderCnt();});
document.getElementById("x4_okChips").addEventListener("click",e=>{const b=e.target.closest("[data-ok]");if(!b)return;const i=+b.dataset.ok;cst.okf.has(i)?cst.okf.delete(i):cst.okf.add(i);renderCnt();});
document.querySelector("#x4_viewCount .filter-extra").addEventListener("click",e=>{const b=e.target.closest("[data-quick]");if(!b)return;if(b.dataset.quick==="one"){cst.bkt.clear();cst.bkt.add(0);}else {cst.bkt.clear();[1,2,3,4,5,6,7,8,9,10].forEach(i=>cst.bkt.add(i));}renderCnt();});
document.getElementById("x4_syChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(cst.sy,b.dataset.v);renderCnt();});
document.getElementById("x4_otChips").addEventListener("click",e=>{const b=e.target.closest("[data-v]");if(!b)return;toggleSet(cst.ot,b.dataset.v);renderCnt();});
document.getElementById("x4_btnSyBoth").onclick=()=>{fillYears(cst.sy,SY_LIST);renderCnt();};
renderAll();
"""


def encode_l2(remote, with_bots=False):
    keys = ["box", "rg", "ar", "pv", "ot", "gfm", "p", "s", "ba", "wx", "py", "sy"]
    dicts = {k: [] for k in keys}
    idx = {k: {} for k in keys}

    def add(k, v):
        if v not in idx[k]:
            idx[k][v] = len(dicts[k])
            dicts[k].append(v)
        return idx[k][v]

    rows = []
    for t in remote:
        row = [
            add("box", t[0]), add("rg", t[1]), add("ar", t[2]), add("pv", t[3]),
            add("ot", t[4]), add("gfm", t[5]), add("p", t[6]), add("s", t[7]),
            add("ba", t[8]), add("wx", t[9]), add("py", t[10]),
            round(t[11], 6),
            None if t[12] is None else round(t[12], 4),
            None if t[13] is None else round(t[13], 4),
            add("sy", t[14]),
        ]
        if with_bots:
            row.append(int(t[15] or 0))
        rows.append(row)
    return {"dict": dicts, "rows": rows, "total": round(sum(t[11] for t in remote), 4)}


def encode_cnt(local_rows, remote_rows, with_bots=False):
    """Count pack: one row per (box, year, locflag, slicer dims). locflag 0=本地 1=异地.
    Frontend filters these units first, then merges by (box, year, locflag) — same as L2.
    """
    keys = ["box", "rg", "ar", "pv", "ot", "gfm", "p", "s", "ba", "wx", "py", "sy"]
    dicts = {k: [] for k in keys}
    idx = {k: {} for k in keys}

    def add(k, v):
        if v not in idx[k]:
            idx[k][v] = len(dicts[k])
            dicts[k].append(v)
        return idx[k][v]

    agg = {}
    for locflag, src in ((0, local_rows), (1, remote_rows)):
        for t in src:
            key = (t[0], t[14], locflag, t[1], t[2], t[3], t[4], t[5], t[6], t[7], t[8], t[9], t[10])
            rec = agg.get(key)
            if rec is None:
                agg[key] = [
                    t[0], t[1], t[2], t[3], t[4], t[5], t[6], t[7], t[8], t[9], t[10], t[14],
                    locflag, 0,
                    None if t[12] is None else round(t[12], 4),
                    None if t[13] is None else round(t[13], 4),
                ]
                rec = agg[key]
            if with_bots:
                rec[13] = int(t[15] or 0)
            else:
                rec[13] += 1
    rows = []
    for rec in agg.values():
        rows.append([
            add("box", rec[0]), add("rg", rec[1]), add("ar", rec[2]), add("pv", rec[3]),
            add("ot", rec[4]), add("gfm", rec[5]), add("p", rec[6]), add("s", rec[7]),
            add("ba", rec[8]), add("wx", rec[9]), add("py", rec[10]), add("sy", rec[11]),
            rec[12], rec[13], rec[14], rec[15],
        ])
    return {"dict": dicts, "rows": rows, "n": len(rows)}


def dumps(obj):
    return json.dumps(obj, ensure_ascii=False, separators=(",", ":"))


def slicer_html(prefix=""):
    fields = [
        ("rg", "大区"), ("ar", "地区"), ("pv", "查询省"),
        ("gfm", "GFM分类"), ("p", "产品"), ("s", "规格"),
        ("ba", "报备情况"), ("wx", "微信ID"), ("py", "是否上一年已出现"),
    ]
    parts = []
    for dim, lab in fields:
        did = f"{prefix}dd-{dim}" if prefix else f"dd-{dim}"
        parts.append(
            f'<div class="sl-field" data-dim="{dim}">'
            f'<div class="sl-lab">{lab}<span class="acts">'
            f'<button type="button" data-act="all">全选</button>'
            f'<button type="button" data-act="clear">清空</button></span></div>'
            f'<div class="dd" id="{did}"><button type="button" class="dd-btn">全部 <span class="cnt"></span></button>'
            f'<div class="dd-panel"><input class="dd-search" placeholder="搜索{lab}…"/><div class="dd-list"></div></div>'
            f"</div></div>"
        )
    return "\n".join(parts)


def write_html(scan, scanc, cons, l2, l2c, cnt, cntc, note):
    log("拼 HTML（体积大，会停一会儿）")
    css = extract_css()
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>本地 / 异地扫码率看板</title>
{css}
</head>
<body>
<div id="lv1">
<div class="topbar">
  <h1>本地 / 异地扫码率看板<span class="unit"><span id="unitTag">按瓶计</span> · 金额单位：K（千元）· 默认 2026 YTD 1–11</span></h1>
  <div class="meta">扫码率 = 扫码金额 ÷ 消耗金额 · 扫码年 / 消耗年 / 出库年独立 · 2025=全年 · 2026=1–11</div>
</div>
<div class="tabs" id="modeTabs">
  <button type="button" class="tab on" data-mode="bottle">按瓶计</button>
  <button type="button" class="tab" data-mode="case">按件计</button>
</div>
<div class="slicer-panel">
  <div class="time-bar">
    <span class="lab">扫码年</span><span class="chips" id="syChips"></span>
    <button type="button" class="chip" id="btnSyBoth">扫码两年</button>
    <span class="lab">消耗年</span><span class="chips" id="cyChips"></span>
    <button type="button" class="chip" id="btnCyBoth">消耗两年</button>
    <span class="lab">出库年</span><span class="chips" id="otChips"></span>
    <span class="hint" id="yearHintLine">默认 2026的1–11 ÷ 2026的1–11</span>
  </div>
  <div class="slicer-h">
    <span class="t">常规切片器</span>
    <span class="hint">点名称或搜索回车=单选 · 勾复选框=多选 · 报备/微信/上年已出现只滤扫码</span>
    <button type="button" class="btn" id="btnReset" style="margin-left:auto">重置切片</button>
    <button type="button" class="btn btn-primary" id="btnExport">导出 CSV</button>
  </div>
  <div class="slicer-body">{slicer_html()}</div>
  <div class="filter-extra">
    <input class="search" id="q" type="search" placeholder="搜索产品 / 规格 / 地区 / 查询省…"/>
    <span class="flab" style="font-size:11px;font-weight:700;color:var(--bayer-dark-blue)">热门产品</span>
    <div id="prodChips" style="display:flex;flex-wrap:wrap;gap:6px"></div>
  </div>
</div>
<div class="stage">
  <div class="kpis" id="kpis"></div>
  <div class="grid3">
    <div class="panel"><div class="panel-h">扫码金额构成<span class="cap">当前切片 · 本地 vs 异地</span></div>
      <div class="panel-b"><div class="stack-legend"><span><i style="background:var(--bayer-green)"></i>本地</span><span><i style="background:var(--bayer-fuchsia)"></i>异地</span></div><div class="comp" id="chartComp"></div></div></div>
    <div class="panel"><div class="panel-h">扫码金额 Top12<span class="cap">绿=本地 · 品红=异地</span></div>
      <div class="panel-b"><div class="stack-legend"><span><i style="background:var(--bayer-green)"></i>本地</span><span><i style="background:var(--bayer-fuchsia)"></i>异地</span></div><div id="chartScan"></div></div></div>
    <div class="panel"><div class="panel-h">合计扫码率 Top12<span class="cap">消耗≥1,000K</span></div>
      <div class="panel-b" id="chartRate"></div></div>
  </div>
  <div class="panel">
    <div class="panel-h"><span>产品 × 规格明细<span class="cap" id="rowCap"></span></span><span class="cap" style="display:flex;align-items:center;gap:10px"><button type="button" class="chip" id="btnExGift">去除码上有礼</button>绿标「码上有礼」· 点表头排序</span></div>
    <div class="tbl-wrap"><table class="xt" id="tbl"><thead><tr>
      <th class="seq">#</th>
      <th class="sortable" data-k="p">产品<span class="sort-ind">↕</span></th>
      <th class="sortable" data-k="s">规格<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="loc">本地扫码K<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="rem">异地扫码K<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="scan">扫码合计K<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="cons">消耗金额K<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="locRate">本地率<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="remRate">异地率<span class="sort-ind">↕</span></th>
      <th class="sortable num" data-k="rate">扫码率<span class="sort-ind">↕</span></th>
    </tr></thead><tbody id="tbody"></tbody></table></div>
    <div class="note" id="noteBox">{note}</div>
  </div>
</div>
<div class="foot" id="footL1">本地 / 异地扫码率看板 · 按瓶计 · 切片含报备 / 微信ID / 上年已出现</div>
</div>

<div class="lvx" id="x3_viewDetail">
<div class="backbar"><button type="button" class="btn-back" id="x3_btnBack">← 返回总览</button>
  <span class="bc">总览 / <b>异地扫码金额（按瓶计）· 箱码分层明细</b></span></div>
<div class="topbar">
  <h1>异地扫码金额（按瓶计）· 箱码分层看板<span class="unit">金额单位：K</span></h1>
  <div class="meta">下钻带入总览切片 · 箱码由过滤后的去重瓶再汇总</div>
</div>
<div class="slicer-panel">
  <div class="time-bar">
    <span class="lab">扫码年</span><span class="chips" id="x3_syChips"></span>
    <button type="button" class="chip" id="x3_btnSyBoth">扫码两年</button>
    <span class="lab">出库年</span><span class="chips" id="x3_otChips"></span>
    <span id="x3_cyWrap" class="off"><span class="lab">消耗年</span><span class="chips" id="x3_cyChips"></span>
    <button type="button" class="chip" id="x3_btnCyBoth">消耗两年</button></span>
  </div>
  <div class="slicer-h">
    <span class="t">常规切片器</span>
    <span class="seg-lab">分层方式</span>
    <span class="seg" id="x3_seg"><button type="button" data-gm="bot" class="on">按瓶码数</button><button type="button" data-gm="pv">查询省总览</button><button type="button" data-gm="std">按 10% 标准</button></span>
    <button type="button" class="btn" id="x3_btnReset" style="margin-left:auto">重置切片</button>
    <button type="button" class="btn btn-primary" id="x3_btnExportAgg">导出分层汇总</button>
    <button type="button" class="btn btn-primary" id="x3_btnExportDet">导出箱码明细</button>
  </div>
  <div class="slicer-body" id="x3_slicerBody"></div>
  <div class="filter-extra">
    <input class="search" id="x3_q" type="search" placeholder="搜索箱码 / 产品 / 规格 / 地区 / 查询省…"/>
    <div id="x3_filterBkt">
      <span class="fg"><span class="flab">瓶码数分层</span><span class="chips" id="x3_bktChips"></span></span>
      <span class="fg"><span class="flab">达标状态</span><span class="chips" id="x3_okChips"></span></span>
      <span class="fg"><span class="flab">快捷</span>
        <button type="button" class="chip" data-quick="one">仅单瓶箱码</button>
        <button type="button" class="chip" data-quick="multi">仅多瓶箱码（≥2）</button></span>
    </div>
  </div>
</div>
<div class="stage" id="x3_stageBot">
  <div class="kpis" id="x3_kpis"></div>
  <div class="grid2">
    <div class="panel"><div class="panel-h"><span id="x3_tBkt">分层汇总</span><span class="cap">占比＝当前切片内占比</span></div>
      <div class="tbl-wrap short"><table class="xt"><thead><tr>
        <th>分层</th><th class="num">箱码数</th><th class="num">箱码占比</th><th class="num">瓶码数</th>
        <th class="num">金额K</th><th class="num">金额占比</th><th class="num">箱均瓶数</th>
        <th class="num">箱均金额K</th><th class="num">瓶均金额K</th>
      </tr></thead><tbody id="x3_tbodyBkt"></tbody><tfoot id="x3_tfootBkt"></tfoot></table></div>
      <div class="note" id="x3_noteBkt"></div></div>
    <div class="panel"><div class="panel-h"><span>瓶码数分布<span class="cap">1–20 逐档，21+ 合并</span></span>
      <span><button type="button" class="chip on" data-m="amt">金额K</button> <button type="button" class="chip" data-m="case">箱码数</button></span></div>
      <div class="panel-b"><div class="legend" id="x3_lgHist"></div><div class="hist" id="x3_hist"></div></div></div>
  </div>
  <div class="panel"><div class="panel-h"><span>瓶码数分层 × 10% 标准 交叉表</span><span class="cap">达标＝实际码数 ≥ 箱规码数 × 10%</span></div>
    <div class="tbl-wrap short"><table class="xt"><thead>
      <tr class="grp"><th></th><th colspan="3">达标</th><th colspan="3">未达标</th><th colspan="2">无箱规</th><th colspan="3">合计</th></tr>
      <tr><th>瓶码数分层</th><th class="num">箱码数</th><th class="num">金额K</th><th class="num">金额占比</th>
        <th class="num">箱码数</th><th class="num">金额K</th><th class="num">金额占比</th>
        <th class="num">箱码数</th><th class="num">金额K</th>
        <th class="num">箱码数</th><th class="num">金额K</th><th class="num">箱码达标率</th></tr>
    </thead><tbody id="x3_tbodyX"></tbody><tfoot id="x3_tfootX"></tfoot></table></div></div>
  <div class="grid3">
    <div class="panel"><div class="panel-h"><span>大区 × 分层构成</span></div><div class="panel-b"><div class="legend" id="x3_lg1"></div><div id="x3_chartRg"></div></div></div>
    <div class="panel"><div class="panel-h"><span>产品 Top12 × 分层构成</span></div><div class="panel-b"><div id="x3_chartP"></div></div></div>
    <div class="panel"><div class="panel-h"><span id="x3_tFocus">单瓶箱码金额 Top12</span></div><div class="panel-b"><div id="x3_chartFocus"></div></div></div>
  </div>
  <div class="panel"><div class="panel-h"><span>产品 × 规格 分层交叉表<span class="cap" id="x3_capPivot"></span></span></div>
    <div class="tbl-wrap"><table class="xt" id="x3_tblPivot"><thead><tr id="x3_pvHead"></tr></thead><tbody id="x3_tbodyPivot"></tbody></table></div></div>
  <div class="panel"><div class="panel-h"><span>产品 × 规格 瓶数构成<span class="cap" id="x3_capSku"></span></span><span class="cap">占比＝该规格箱码构成 · 点标题折叠</span></div>
    <div class="tbl-wrap"><table class="xt" id="x3_tblSku"><thead><tr id="x3_skuHead"></tr></thead><tbody id="x3_tbodySku"></tbody></table></div>
    <div class="note" id="x3_noteSku"></div>
  </div>
  <div class="note" id="x3_amtNote"><strong>金额口径：</strong>按瓶计，箱码金额＝箱内过滤后去重瓶的单瓶金额合计。10% 标准＝箱规码数×10%，不取整。</div>
</div>
<div class="stage off" id="x3_stagePv">
  <div class="kpis" id="x3_kpisPv"></div>
  <div class="panel"><div class="panel-h"><span>查询省总览 · 仅异地流入<span class="cap" id="x3_capPvTree"></span></span><span class="cap">点省看产品，点产品看规格 · 查询省切片已忽略</span></div>
    <div class="tbl-wrap"><table class="xt" id="x3_tblPv">
      <colgroup><col class="c-pv"><col class="c-p"><col class="c-s"><col class="c-n"><col class="c-n"><col class="c-n"><col class="c-r"><col class="c-r"><col class="c-n"><col class="c-n"></colgroup>
      <thead>
      <tr class="grp"><th rowspan="2">查询省</th><th rowspan="2">产品</th><th rowspan="2">规格</th>
        <th colspan="2">流入金额K</th><th rowspan="2" class="num">消耗金额K</th>
        <th colspan="2">流入/消耗%</th><th colspan="2">流入扫码</th></tr>
      <tr><th class="num">按瓶</th><th class="num">按件</th><th class="num">按瓶</th><th class="num">按件</th>
        <th class="num">瓶数</th><th class="num">件数</th></tr>
      </thead><tbody id="x3_tbodyPv"></tbody><tfoot id="x3_tfootPv"></tfoot></table></div>
    <div class="note"><strong>口径：</strong>流入＝该查询省异地扫码（本地不计）。消耗＝该查询省消耗金额。比＝流入÷消耗，消耗为 0 记 —。瓶 / 件两套并排，不跟总览按瓶/按件切换。树默认收起。</div>
  </div>
</div>
<div class="foot">异地扫码金额（按瓶计）· 箱码分层看板</div>
</div>

<div class="lvx" id="x4_viewCount">
<div class="backbar"><button type="button" class="btn-back" id="x4_btnBack">← 返回总览</button>
  <span class="bc">总览 / <b>总 / 异地 / 本地分层对比（按瓶计）</b></span></div>
<div class="topbar">
  <h1>总 / 异地 / 本地分层对比（按瓶计）<span class="unit">计数 · 无金额</span></h1>
  <div class="meta">总箱码＝本地箱单元＋异地箱单元（同一物理箱可计两次）· 占比＝该表内占比</div>
</div>
<div class="slicer-panel">
  <div class="time-bar">
    <span class="lab">扫码年</span><span class="chips" id="x4_syChips"></span>
    <button type="button" class="chip" id="x4_btnSyBoth">扫码两年</button>
    <span class="lab">出库年</span><span class="chips" id="x4_otChips"></span>
  </div>
  <div class="slicer-h">
    <span class="t">常规切片器</span>
    <span class="seg-lab">分层方式</span>
    <span class="seg" id="x4_seg"><button type="button" data-gm="bot" class="on">按瓶码数</button><button type="button" data-gm="std">按 10% 标准</button></span>
    <button type="button" class="btn" id="x4_btnReset" style="margin-left:auto">重置切片</button>
  </div>
  <div class="slicer-body" id="x4_slicerBody"></div>
  <div class="filter-extra">
    <input class="search" id="x4_q" type="search" placeholder="搜索产品 / 规格 / 地区 / 查询省…"/>
    <span class="flab">瓶码数分层</span><div class="chips" id="x4_bktChips"></div>
    <span class="flab" style="margin-left:6px">达标状态</span><div class="chips" id="x4_okChips"></div>
    <span class="flab" style="margin-left:6px">快捷</span>
    <button type="button" class="chip" data-quick="one">仅单瓶箱码</button>
    <button type="button" class="chip" data-quick="multi">仅多瓶箱码（≥2）</button>
  </div>
</div>
<div class="stage">
  <div class="kpis" id="x4_kpis"></div>
  <div class="bkt-stack">
    <div class="panel bkt-all"><div class="panel-h"><span id="x4_tAll">总</span><span class="cap">占比＝本表内 · 总＝本地＋异地</span></div>
      <div class="tbl-wrap short"><table class="xt"><thead><tr>
        <th>分层</th><th class="num">箱数</th><th class="num">箱占比</th><th class="num">瓶数</th>
        <th class="num">瓶占比</th><th class="num">箱均</th>
      </tr></thead><tbody id="x4_all_tbody"></tbody><tfoot id="x4_all_tfoot"></tfoot></table></div></div>
    <div class="panel bkt-rem"><div class="panel-h"><span id="x4_tRem">异地</span><span class="cap">占比＝本表内</span></div>
      <div class="tbl-wrap short"><table class="xt"><thead><tr>
        <th>分层</th><th class="num">箱数</th><th class="num">箱占比</th><th class="num">瓶数</th>
        <th class="num">瓶占比</th><th class="num">箱均</th>
      </tr></thead><tbody id="x4_rem_tbody"></tbody><tfoot id="x4_rem_tfoot"></tfoot></table></div></div>
    <div class="panel bkt-loc"><div class="panel-h"><span id="x4_tLoc">本地</span><span class="cap">占比＝本表内</span></div>
      <div class="tbl-wrap short"><table class="xt"><thead><tr>
        <th>分层</th><th class="num">箱数</th><th class="num">箱占比</th><th class="num">瓶数</th>
        <th class="num">瓶占比</th><th class="num">箱均</th>
      </tr></thead><tbody id="x4_loc_tbody"></tbody><tfoot id="x4_loc_tfoot"></tfoot></table></div></div>
  </div>
  <div class="note" id="x4_noteBkt"></div>
</div>
<div class="foot">总 / 异地 / 本地分层对比 · 计数</div>
</div>
<script>
const SCAN={dumps(scan)};
const SCANC={dumps(scanc)};
const CONS={dumps(cons)};
const L2={dumps(l2)};
const L2C={dumps(l2c)};
const CNT={dumps(cnt)};
const CNTC={dumps(cntc)};
{APP_JS}
</script>
</body></html>
"""
    log("写文件")
    OUT.write_text(html, encoding="utf-8")
    log(f"wrote {OUT}  {round(OUT.stat().st_size / 1024 / 1024, 2)} mb")


def main():
    check_prod_nature()
    log("1/8 load mapping")
    by_mat, ps_qty, by_ps_rec, rgmap = load_mapping()
    nmap = load_special()
    log(f"mapping mats {len(by_mat)} special {nmap}")
    miss_s26, miss_c26, miss_s25, miss_c25, miss_k26, miss_k25 = (new_miss() for _ in range(6))
    log("2/8 scan 2026 bottle")
    scan26, rem26, loc26, m26 = load_scan(by_mat, ps_qty, nmap, by_ps_rec, miss_s26)
    log(f"scan 2026 bottle {len(scan26)} {m26}")
    log("3/8 scan 2026 case")
    case26, crem26, cloc26, cm26 = load_scan_case(by_mat, ps_qty, nmap, by_ps_rec, miss_c26)
    log(f"scan 2026 case {len(case26)} {cm26}")
    log("4/8 scan 2025")
    scan25, rem25, loc25, m25, case25, crem25, cloc25, cm25 = load_scan_2025(by_ps_rec, nmap, miss_s25, miss_c25)
    log(f"scan 2025 bottle {len(scan25)} {m25}")
    log(f"scan 2025 case {len(case25)} {cm25}")
    log("5/8 cons 2026")
    cons26, c26 = load_cons(SO_XLSX, "Sheet1", "2026", by_mat, rgmap, by_ps_rec, miss_k26)
    log(f"cons 2026 {len(cons26)} {c26}")
    log("6/8 cons 2025")
    cons25, c25 = load_cons(SO25_XLSX, "consume", "2025", by_mat, rgmap, by_ps_rec, miss_k25)
    log(f"cons 2025 {len(cons25)} {c25}")
    log("写未匹配名单")
    write_unmatched([
        ("2026扫码_按瓶", miss_s26, "瓶", False),
        ("2026扫码_按件", miss_c26, "箱", False),
        ("2025扫码_按瓶", miss_s25, "瓶", False),
        ("2025扫码_按件", miss_c25, "箱", False),
        ("2026消耗", miss_k26, "行", True),
        ("2025消耗", miss_k25, "行", True),
    ], by_ps_rec)
    log("7/8 encode L2 / CNT")
    scan = scan26 + scan25
    scanc = case26 + case25
    cons = cons26 + cons25
    l2 = encode_l2(rem26 + rem25)
    l2c = encode_l2(crem26 + crem25, with_bots=True)
    cnt = encode_cnt(loc26 + loc25, rem26 + rem25)
    cntc = encode_cnt(cloc26 + cloc25, crem26 + crem25, with_bots=True)
    log(f"l2 bottle rows {len(l2['rows'])} case rows {len(l2c['rows'])}")
    log(f"cnt bottle boxes {cnt['n']} case boxes {cntc['n']}")
    note = (
        "<strong>按瓶计：</strong>同一瓶本地、异地各留最早一次；金额=总价÷单件最小规格数量×N÷1000。"
        "<strong>按件计：</strong>同一箱本地、异地各留最早一次（按扫码年，不跨年）；金额=整箱总价÷1000；空箱码丢掉。"
        "取价与货物流向一致：物料号优先取 Mapping 该物料第一行总价（>0，不按 GTM 拆 Channel/G2M）。物料号为空或总价为 0 时，再按产品+规格（毫升/千克会收成 ml/kg）。"
        "消耗：总价×消耗件数÷1000。"
        "默认扫码年/消耗年=2026的1–11。出库年踢掉2024，空值=未扫码。"
        "2025 扫码无物料号按产品+规格，报备=无、微信=正常；2025 无「是否上一年已出现」列则记(空)。"
        "切片「是否上一年已出现」只滤扫码、不滤消耗；默认全选。"
        f" 2026瓶 {m26['unique']:,} / 2025瓶 {m25['unique']:,}；"
        f"2026箱 {cm26['unique']:,} / 2025箱 {cm25['unique']:,}。"
    )
    log("8/8 write html")
    write_html(scan, scanc, cons, l2, l2c, cnt, cntc, note)
    log(f"BOTTLE 2026 loc/rem {round(m26['loc_amt'],1)} {round(m26['rem_amt'],1)} cons {round(c26['amt'],1)}")
    log(f"CASE   2026 loc/rem {round(cm26['loc_amt'],1)} {round(cm26['rem_amt'],1)}")
    log(f"BOTTLE 2025 loc/rem {round(m25['loc_amt'],1)} {round(m25['rem_amt'],1)} cons {round(c25['amt'],1)}")
    log(f"CASE   2025 loc/rem {round(cm25['loc_amt'],1)} {round(cm25['rem_amt'],1)}")
    log("全部完成")


if __name__ == "__main__":
    main()
