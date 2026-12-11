# -*- coding: utf-8 -*-
"""异地流入流出总览 · 大区地区版。扫码=总览同一 SQL（踢2024）；消耗=Sell out 带 SCP 地区/大区/省。"""
from __future__ import annotations

import json
import sys
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent))
import build_bottle_dashboard as sr  # noqa: E402
import build_flow_overview as fo  # noqa: E402

OUT_HTML = ROOT / "异地流入流出总览_大区地区_2026YTD1-11.html"
CHINA_JSON = ROOT / "china.json"
SO24_XLSX = sr.BASE / "2024年扫码数据" / "SCP消耗明细报表20261130151725.xlsx"
YEAR, MONTH_LO, MONTH_HI = 2026, 1, 11
BASELINE_REM = fo.BASELINE_REM
NEED_GEO = [
    "SCP出货年", "本地or异地", "条码", "箱码", "查询日期",
    "产品名", "产品规格", "SCP大区", "SCP地区", "查询省",
]


def me_of(by_ps_rec, prod, spec):
    """ME 只按产品+规格，不用物料号。空=(空)。"""
    rec = sr.pick_ps(by_ps_rec, prod, spec, None)
    me = rec.get("me") if rec else ""
    if not me or me == sr.EMPTY:
        return sr.EMPTY
    return me


def build_me_of(by_ps_rec, *encoded) -> dict:
    pairs = set()
    for enc in encoded:
        if not enc:
            continue
        d, rows = enc.get("dict") or {}, enc.get("rows") or []
        if "p" not in d or "s" not in d:
            continue
        for r in rows:
            pairs.add((d["p"][r[3]], d["s"][r[4]]))
    out = {f"{p}\t{s}": me_of(by_ps_rec, p, s) for p, s in pairs}
    vals = sorted(set(out.values()))
    sr.log("ME " + ",".join(vals) + f"  keys={len(out)}")
    return out


def enrich_map(m: dict) -> dict:
    ar_rg = dict(m.get("arRg") or {})
    pv_to_ar = {k: list(v) for k, v in (m.get("pvToAr") or {}).items()}
    ar_to_pv = {k: list(v) for k, v in (m.get("arToPv") or {}).items()}
    pv_rg = {}
    for pv, ars in pv_to_ar.items():
        rgs = [ar_rg[a] for a in ars if a in ar_rg]
        pv_rg[pv] = rgs[0] if rgs else ""
    out = dict(m)
    out["pvToAr"] = pv_to_ar
    out["arToPv"] = ar_to_pv
    out["arRg"] = ar_rg
    out["pvRg"] = pv_rg
    out["clusters"] = {k: list(v) for k, v in fo.CLUSTERS.items()}
    return out


def fill_ar_rg_from_cons(m: dict, cons: dict) -> None:
    ars = cons["dict"]["ar"]
    rgs = cons["dict"]["rg"]
    for row in cons["rows"]:
        ar, rg = ars[row[0]], rgs[row[1]]
        if ar and ar not in m["arRg"]:
            m["arRg"][ar] = rg
    for pv, ars2 in m["pvToAr"].items():
        rgs2 = [m["arRg"][a] for a in ars2 if a in m["arRg"]]
        if rgs2:
            m["pvRg"][pv] = rgs2[0]


def load_china_geo() -> str:
    if CHINA_JSON.exists():
        return CHINA_JSON.read_text(encoding="utf-8").strip()
    if OUT_HTML.exists():
        text = OUT_HTML.read_text(encoding="utf-8")
        key = "const CHINA_GEO="
        i = text.find(key)
        if i >= 0:
            s = i + len(key)
            depth = 0
            in_str = esc = False
            end = None
            for k, ch in enumerate(text[s:], s):
                if in_str:
                    if esc:
                        esc = False
                    elif ch == "\\":
                        esc = True
                    elif ch == '"':
                        in_str = False
                    continue
                if ch == '"':
                    in_str = True
                    continue
                if ch == "{":
                    depth += 1
                elif ch == "}":
                    depth -= 1
                    if depth == 0:
                        end = k + 1
                        break
            if end:
                blob = text[s:end].strip()
                CHINA_JSON.write_text(blob, encoding="utf-8")
                sr.log(f"extracted china.json {round(len(blob)/1024,1)} kb")
                return blob
    raise FileNotFoundError("缺少 china.json，且现有大区地区 HTML 里也没有 CHINA_GEO")


def load_cons_geo(by_mat, rgmap, by_ps_rec):
    sr.log("消耗 2026 带 SCP 地区/大区/省")
    return encode_cons_file(sr.SO_XLSX, "2026", by_mat, rgmap, by_ps_rec)


def _cons_sheet(path: Path) -> str:
    wb = sr.xlsx_ro(path)
    names = wb.sheetnames
    wb.close()
    if "Sheet1" in names:
        return "Sheet1"
    if "consume" in names:
        return "consume"
    return names[0]


SKIP_ORG = {"机构代码", "区域:", "产品名称:", "日期:", "区域：", "产品名称：", "日期："}


def _scp_code(row) -> str:
    raw = row[0] if row else None
    s = "" if raw is None else str(raw).strip()
    if s.endswith(".0"):
        s = s[:-2]
    if not s or s in SKIP_ORG:
        return sr.EMPTY
    return s


def encode_cons_file(path: Path, year: str, by_mat, rgmap, by_ps_rec):
    """消耗按省×产品×规格×机构代码；si 指向 dict.scp，amt/n 仍在 r[5]/r[6]。"""
    empty = fo._encode([], ["ar", "rg", "pv", "p", "s"], ["amt", "n", "si"])
    empty["dict"]["scp"] = []
    if not path.exists():
        sr.log(f"未找到 {year} 消耗：{path}")
        return empty, 0.0, 0.0
    sheet = _cons_sheet(path)
    sr.log(f"消耗 {year} {path.name} / {sheet} +机构")
    wb = sr.xlsx_ro(path)
    ws = wb[sheet]
    agg = defaultdict(lambda: [0.0, 0.0])
    unmatched = fallback = n = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        n += 1
        sr.pulse(f"消耗 {year}", n, 50_000)
        rg = rgmap.get(sr.nz(row[7], ""), sr.nz(row[7]))
        ar, pv = sr.nz(row[8]), sr.short_prov(row[10])
        prod, spec, mat = sr.nz(row[18]), sr.nz(row[23]), sr.mat_key(row[20])
        pcs = sr.fnum(row[28])
        rec = sr.pick_map(by_mat.get(mat, []), rg) if mat else None
        if rec is None and by_ps_rec:
            rec = sr.pick_ps(by_ps_rec, prod, spec, rg)
            if rec:
                fallback += 1
        price = rec["price"] if rec else 0.0
        if not rec:
            unmatched += 1
        scp = _scp_code(row)
        agg[(rg, ar, pv, prod, spec, scp)][0] += price * pcs / 1000.0
        agg[(rg, ar, pv, prod, spec, scp)][1] += pcs
    wb.close()
    scp_list, scp_ix = [], {}

    def si(code):
        if code not in scp_ix:
            scp_ix[code] = len(scp_list)
            scp_list.append(code)
        return scp_ix[code]

    rows = []
    for (rg, ar, pv, prod, spec, scp), v in agg.items():
        if not v[0] and not v[1]:
            continue
        rows.append({
            "ar": ar, "rg": rg, "pv": pv, "p": prod, "s": spec,
            "amt": round(v[0], 4), "n": round(v[1], 4), "si": si(scp),
        })
    enc = fo._encode(rows, ["ar", "rg", "pv", "p", "s"], ["amt", "n", "si"])
    enc["dict"]["scp"] = scp_list
    amt = sum(r["amt"] for r in rows)
    pcs = sum(r["n"] for r in rows)
    sr.log(
        f"cons {year} keys={len(rows):,} scp={len(scp_list):,} "
        f"amt={amt:,.1f} pcs={pcs:,.0f} unmatched={unmatched} fallback={fallback}"
    )
    return enc, amt, pcs


def _ot_s(v) -> str:
    s = sr.nz(v, "")
    if s.endswith(".0"):
        s = s[:-2]
    return s


def load_hist_geo(path: Path, kick_ot: str, label: str, by_ps_rec):
    """全年异地按件。先筛异地再按查询日期取该箱最早一次。不用「第几次=1」。"""
    empty = {
        "tot": 0.0, "n": 0,
        "fact": fo._encode([], ["pv", "ar", "rg", "p", "s"], ["amt", "n"]),
    }
    if not path.exists():
        sr.log(f"未找到 {label} 扫码 Excel：{path}")
        return empty
    wb = sr.xlsx_ro(path)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(it)]
    ix = {h: i for i, h in enumerate(header)}
    miss = [c for c in NEED_GEO if c not in ix]
    if miss:
        wb.close()
        raise KeyError(f"{label} Excel 缺列 {miss}；现有 {list(ix)}")
    best = {}
    raw_n = 0
    kicked = 0
    sr.log(f"读 {label} 扫码 Excel 异地按件，踢出库年 {kick_ot}")
    for row in it:
        raw_n += 1
        sr.pulse(f"已读 {label} 行", raw_n, 200_000)
        if _ot_s(row[ix["SCP出货年"]]) == kick_ot:
            kicked += 1
            continue
        if sr.nz(row[ix["本地or异地"]]) != "异地":
            continue
        code = sr.nz(row[ix["条码"]], "")
        if not code or code == sr.EMPTY:
            continue
        box = sr.box_ok(row[ix["箱码"]])
        if not box:
            continue
        dt = str(row[ix["查询日期"]] or "")
        prev = best.get(box)
        if prev is None or dt < prev[0]:
            best[box] = (dt, row)
    wb.close()
    cache = {}
    agg = defaultdict(lambda: [0.0, 0])
    tot = 0.0
    for _dt, row in best.values():
        prod, spec = sr.nz(row[ix["产品名"]]), sr.nz(row[ix["产品规格"]])
        rg, ar, pv = sr.nz(row[ix["SCP大区"]]), sr.nz(row[ix["SCP地区"]]), sr.nz(row[ix["查询省"]])
        k = (prod, spec, rg)
        if k not in cache:
            rec = sr.pick_ps(by_ps_rec, prod, spec, rg)
            cache[k] = (rec["price"] / 1000.0) if rec and rec["price"] else 0.0
        amt = cache[k]
        tot += amt
        a = agg[(pv, ar, rg, prod, spec)]
        a[0] += amt
        a[1] += 1
    recs = [{
        "pv": pv, "ar": ar, "rg": rg, "p": p, "s": s,
        "amt": round(amt, 4), "n": n,
    } for (pv, ar, rg, p, s), (amt, n) in agg.items()]
    sr.log(
        f"{label} 异地按件 {len(best):,} 箱 tot {tot:.1f} keys={len(recs)}  "
        f"踢{kick_ot} {kicked:,}行 / 读{raw_n:,}行"
    )
    return {
        "tot": round(tot, 4), "n": len(best),
        "fact": fo._encode(recs, ["pv", "ar", "rg", "p", "s"], ["amt", "n"]),
    }


HTML_HEAD = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>异地流入流出总览 · 大区地区 · 2026 YTD 1–11</title>
<style>
:root{
  --bayer-fuchsia:#F82A5C;--bayer-raspberry:#D00A48;--bayer-mid-purple:#5E4A60;
  --bayer-dark-purple:#3C3040;--bayer-bright-green:#88D028;--bayer-green:#66B512;
  --bayer-mid-green:#2A6030;--bayer-dark-green:#004020;--bayer-bright-blue:#00B8F8;
  --bayer-blue:#0091DA;--bayer-mid-blue:#00667A;--bayer-dark-blue:#0F394F;
  --bg:#EEF5F9;--ink:var(--bayer-dark-blue);--muted:#5A6A7A;--line:#C5D8E4;--panel:#fff;
  --in:var(--bayer-fuchsia);--out:var(--bayer-blue);--cons:var(--bayer-green);
}
*{box-sizing:border-box}
body{margin:0;font-family:"Segoe UI","Microsoft YaHei",sans-serif;color:var(--ink);background:var(--bg);font-size:12px}
.topbar{background:linear-gradient(90deg,var(--bayer-dark-blue),var(--bayer-mid-blue) 55%,var(--bayer-blue));color:#fff;padding:14px 20px;display:flex;flex-wrap:wrap;align-items:baseline;justify-content:space-between;gap:8px 16px}
.topbar h1{margin:0;font-size:18px;font-weight:700}
.topbar .unit{font-size:11px;opacity:.9;margin-left:8px}
.meta{font-size:11px;opacity:.92}
.slicer-panel{background:var(--panel);border-bottom:1px solid var(--line)}
.slicer-h{display:flex;align-items:center;gap:10px;padding:7px 16px;background:linear-gradient(90deg,#E8F6FC,#F3F8F0);border-bottom:1px solid var(--line)}
.slicer-h .t{font-size:12px;font-weight:700}
.slicer-h .hint{font-size:11px;color:var(--muted)}
.slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px 10px}
@media(max-width:1100px){.slicer-body{grid-template-columns:repeat(3,minmax(0,1fr))}}
@media(max-width:700px){.slicer-body{grid-template-columns:repeat(2,minmax(0,1fr))}}
.sl-field{display:grid;gap:4px;min-width:0}
.sl-lab{font-size:11px;font-weight:700;color:var(--bayer-mid-blue);display:flex;justify-content:space-between;align-items:center}
.sl-lab .acts button{border:0;background:transparent;color:var(--muted);font-size:10px;cursor:pointer;text-decoration:underline;padding:0 3px}
.sl-lab .acts button:hover{color:var(--bayer-blue)}
.dd{position:relative}
.dd-btn{width:100%;border:1px solid var(--line);background:#fff;color:#345;border-radius:6px;padding:6px 8px;font-size:11px;cursor:pointer;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.dd-btn:hover,.dd.open .dd-btn{border-color:var(--bayer-blue);color:var(--bayer-blue)}
.dd-btn .cnt{color:var(--muted)}
.dd-btn .cnt.on{color:var(--bayer-blue);font-weight:600}
.dd-panel{display:none;position:absolute;top:calc(100% + 4px);left:0;z-index:50;width:100%;min-width:220px;max-height:300px;background:#fff;border:1px solid var(--line);border-radius:8px;padding:8px;flex-direction:column;gap:6px}
.dd.open .dd-panel{display:flex}
.dd-search{width:100%;border:1px solid #d5dee6;border-radius:4px;padding:5px 8px;font-size:11px}
.dd-list{overflow:auto;max-height:220px;display:flex;flex-direction:column;gap:1px}
.dd-item{display:flex;align-items:center;gap:6px;padding:3px 4px;border-radius:4px;font-size:11px;cursor:pointer}
.dd-item:hover{background:#E8F6FC}
.dd-item.hide{display:none}
.dd-item input{margin:0;accent-color:var(--bayer-blue)}
.stage{padding:14px 16px 28px;display:grid;gap:14px}
.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px}
@media(max-width:900px){.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}
.kpi{background:var(--panel);border:1px solid var(--line);border-radius:6px;padding:10px 12px;border-top:3px solid var(--bayer-bright-blue)}
.kpi .lab{font-size:10px;color:var(--muted)}
.kpi .val{font-size:20px;font-weight:800;margin-top:4px;font-variant-numeric:tabular-nums}
.kpi .sub{font-size:10px;color:var(--muted);margin-top:2px}
.kpi.in{border-top-color:var(--in)}.kpi.in .val{color:var(--bayer-raspberry)}
.kpi.out{border-top-color:var(--out)}.kpi.out .val{color:var(--bayer-blue)}
.kpi.cons{border-top-color:var(--cons)}.kpi.cons .val{color:var(--bayer-mid-green)}
.block{display:grid;gap:8px}
.block-h{font-size:14px;font-weight:700;padding:2px 2px 0;display:flex;justify-content:space-between;align-items:baseline;gap:8px}
.block-h .cap{font-weight:400;color:var(--muted);font-size:11px}
.grid3{display:grid;grid-template-columns:1.15fr 1.15fr 0.95fr;gap:8px;align-items:stretch}
@media(max-width:1200px){.grid3{grid-template-columns:1fr}}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:4px;overflow:hidden;min-width:0;display:flex;flex-direction:column}
.panel-h{background:linear-gradient(90deg,#E8F6FC,#F3F8F0);border-bottom:1px solid var(--line);padding:7px 10px;font-size:12px;font-weight:700;display:flex;justify-content:space-between;align-items:center;gap:8px;min-height:36px;flex-shrink:0}
.panel.out .panel-h{background:linear-gradient(90deg,#E8F3FA,#F3F8F0)}
.panel.cons .panel-h{background:linear-gradient(90deg,#F3F8F0,#E8F6FC)}
.panel.in .panel-h{background:linear-gradient(90deg,#FCE8EF,#F3F8F0)}
.panel-h .cap{font-weight:400;color:var(--muted);font-size:11px}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:4px;overflow:hidden;flex-shrink:0}
.seg button{border:0;background:#fff;padding:2px 8px;font-size:11px;cursor:pointer;color:#345}
.seg button.on{background:var(--bayer-blue);color:#fff}
.seg.cons button.on{background:var(--bayer-green);color:#fff}
.seg.in button.on{background:var(--bayer-raspberry);color:#fff}
.xt tr.pk td{background:#F3F8FC;font-weight:700}
.xt tr.pk.on td{background:#DCEFF8}
.xt tbody tr.pk{cursor:pointer}
.xt tbody tr.pk:hover td{background:#E8F3FA}
.xt tr.psk td{background:#F7FBFD;font-size:11px;font-weight:400}
.xt tr.psk td.nm{padding-left:16px;color:var(--bayer-mid-blue)}
.tbl-wrap{height:320px;overflow-x:hidden;overflow-y:auto;scrollbar-gutter:stable}
table.xt{width:100%;border-collapse:separate;border-spacing:0;font-size:12px;table-layout:fixed}
.xt th,.xt td{border-bottom:1px solid #E4EEF4;padding:6px 8px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;height:28px;box-sizing:border-box}
.xt thead th{position:sticky;top:0;background:#D9EEF8;z-index:2;font-weight:700;font-size:11px}
.panel.cons .xt thead th{background:#E4F3E0}
.panel.in .xt thead th{background:#F8E0E8}
.xt tfoot td{position:sticky;bottom:0;z-index:2;font-weight:700;background:#F5FAFC;border-top:1px solid var(--line)}
.xt .num{text-align:right;font-variant-numeric:tabular-nums}
.xt .seq{color:var(--muted);width:32px;text-align:center}
.xt tbody tr.par{cursor:pointer}
.xt tbody tr.par:hover td{background:#F3F8F0}
.xt tbody tr.par.on td{background:#DCEFF8}
.xt .nm{overflow:hidden;text-overflow:ellipsis}
.xt td.amt,.xt th.amt{overflow:hidden}
.xt .amt-in{display:flex;align-items:center;gap:8px;width:100%;min-width:0}
.xt .track{flex:1;min-width:16px;height:8px;background:#E8EEF2;border-radius:1px;overflow:hidden}
.xt .track .bar{display:block;height:100%;margin:0;border-radius:0}
.xt .av{width:58px;flex-shrink:0;text-align:left;font-variant-numeric:tabular-nums}
.xt .exp{display:inline-block;width:12px;color:var(--bayer-blue);font-size:10px;margin-right:4px}
.xt .bar.in{background:var(--in)}.xt .bar.out{background:var(--out)}.xt .bar.cons{background:var(--cons)}
.share{color:var(--muted);font-size:11px}
.note{font-size:11px;color:var(--muted);line-height:1.55;padding:8px 12px;background:#F5FAFC;border:1px solid var(--line);border-radius:4px}
.note strong{color:var(--ink)}
.foot{text-align:center;color:var(--muted);font-size:10px;padding:6px 0 14px}
.btn{border:1px solid var(--line);background:#fff;border-radius:4px;padding:4px 12px;font-size:11px;cursor:pointer;color:#345}
.btn:hover{border-color:var(--bayer-blue);color:var(--bayer-blue)}
.tabs{display:flex;gap:0;padding:0 16px;background:var(--panel);border-bottom:1px solid var(--line)}
.tabs button{border:0;border-bottom:2px solid transparent;background:transparent;padding:10px 16px;font-size:13px;font-weight:700;color:var(--muted);cursor:pointer}
.tabs button:hover{color:var(--bayer-blue)}
.tabs button.on{color:var(--bayer-dark-blue);border-bottom-color:var(--bayer-blue)}
.pane{display:none}.pane.on{display:block}
.map-stage{padding:14px 16px 28px}
.map-toolbar{display:flex;flex-wrap:wrap;align-items:center;gap:10px;margin-bottom:10px}
.map-toolbar .lab{font-size:12px;font-weight:700;color:var(--bayer-mid-blue)}
.map-grid{display:grid;grid-template-columns:1.4fr 0.9fr;gap:10px;min-height:560px}
@media(max-width:1100px){.map-grid{grid-template-columns:1fr}}
.map-card{background:var(--panel);border:1px solid var(--line);border-radius:4px;overflow:hidden;display:flex;flex-direction:column;min-height:520px}
.map-card .panel-h{flex-shrink:0}
#mapChart{flex:1;min-height:480px;width:100%}
.map-rank .tbl-wrap{height:480px}
.insight-stage{padding:14px 16px 28px;display:grid;gap:12px}
.insight-grid{display:grid;grid-template-columns:1fr;gap:10px}
.insight-card{background:var(--panel);border:1px solid var(--line);border-radius:4px;overflow:hidden}
.insight-card .panel-h{background:linear-gradient(90deg,#FFF5F7,#F3F8F0)}
.insight-card .cap-em{color:var(--bayer-raspberry);font-weight:700}
.insight-note{font-size:11px;color:var(--muted);line-height:1.5;padding:8px 12px}
.grid-years{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;align-items:stretch}
@media(max-width:1200px){.grid-years{grid-template-columns:1fr}}
.year-kpis{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:6px;padding:8px 8px 0}
.year-kpis .kpi{padding:7px 8px;border-radius:4px}
.year-kpis .val{font-size:15px;margin-top:2px}
.tbl-wrap.yr{height:360px;overflow-x:auto}
.tbl-wrap.yr table.xt{font-size:11px}
.tbl-wrap.yr .xt th,.tbl-wrap.yr .xt td{padding:4px 3px}
.panel.y24 .panel-h{background:linear-gradient(90deg,#EEF2F5,#F3F8F0)}
.panel.y25 .panel-h{background:linear-gradient(90deg,#E8F6EA,#F3F8F0)}
.xt th.cons,.xt td.cons{color:var(--bayer-mid-green)}
.xt th.in,.xt td.in{color:var(--bayer-raspberry)}
.xt th.out,.xt td.out{color:var(--bayer-blue)}
.xt th.sk{cursor:pointer;user-select:none}
.xt th.sk .arr{font-size:9px;opacity:.3;margin-left:1px;font-weight:400}
.xt th.sk.on .arr{opacity:1}
.xt th.sk:hover{filter:brightness(.93)}
.xt th.sk.dim{opacity:.4}
.block-h .right{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
</style>
</head>
<body>
<div class="topbar">
  <h1>异地流入流出总览 · 大区地区<span class="unit">按件 · 金额单位 K · 上：24/25全年 26的1–11 · v21</span></h1>
  <div class="meta">映射省份 / 大区 / 地区＝聚焦：点省消耗跟 SCP 省 · 点地区/大区消耗跟该地区 · 流入=查询省 · 流出=SCP</div>
</div>
<div class="slicer-panel">
  <div class="slicer-h"><span class="t">切片器</span><span class="hint">映射省份：流入=该省 · 流出=映射 SCP 地区 · 消耗=该省 Sell out · 产品/规格/ME/产品性质同时滤扫码与消耗</span>
    <button type="button" class="btn" id="btnReset" style="margin-left:auto">重置切片</button>
    <button type="button" class="btn" id="btnCsv">导出 CSV</button>
  </div>
  <div class="slicer-body">
    <div class="sl-field" data-dim="py"><div class="sl-lab">是否上一年出现<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-py"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="wx"><div class="sl-lab">微信ID异常<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-wx"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="ba"><div class="sl-lab">报备情况<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-ba"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="ot"><div class="sl-lab">SCP出库年<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-ot"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="mpv"><div class="sl-lab">映射省份<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-mpv"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="rg"><div class="sl-lab">大区<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-rg"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="ar"><div class="sl-lab">地区<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-ar"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="me"><div class="sl-lab">ME<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-me"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="pn"><div class="sl-lab">产品性质<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-pn"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="p"><div class="sl-lab">产品<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-p"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
    <div class="sl-field" data-dim="s"><div class="sl-lab">规格<span class="acts"><button type="button" data-act="all">全选</button><button type="button" data-act="clear">清空</button></span></div>
      <div class="dd" id="dd-s"><button type="button" class="dd-btn"><span class="lab">全部</span> <span class="cnt"></span></button>
        <div class="dd-panel"><input class="dd-search" placeholder="搜索…"/><div class="dd-list"></div></div></div></div>
  </div>
</div>
<div class="tabs" id="tabs">
  <button type="button" data-tab="overview" class="on">总览</button>
  <button type="button" data-tab="map">地图</button>
  <button type="button" data-tab="insight">省份洞察</button>
  <button type="button" data-tab="insightProd">省×产品</button>
</div>
<div class="pane on" id="pane-overview">
<div class="stage">
  <div class="block">
    <div class="block-h"><span>三年总览</span>
      <span class="right">
        <span class="seg" id="yearGrainSeg"><button type="button" data-g="pv" class="on">省份</button><button type="button" data-g="sku">产品规格</button></span>
        <span class="seg" id="yearSkuSeg" style="display:none"><button type="button" data-sm="sku" class="on">规格</button><button type="button" data-sm="prod">产品</button></span>
        <span class="seg" id="yearMergeSeg"><button type="button" data-m="1" class="on">合簇</button><button type="button" data-m="0">分省</button></span>
        <span class="cap" id="yearCap">合簇：京津冀/浙沪/黔渝/马圈各一行 · 流出不重复</span>
      </span>
    </div>
    <div class="grid-years">
      <div class="panel y24">
        <div class="panel-h"><span>2024 全年</span><span class="cap">踢出库年 2022</span></div>
        <div class="year-kpis" id="yk24"></div>
        <div class="tbl-wrap yr"><table class="xt"><colgroup><col style="width:22px"><col style="width:58px"><col style="width:48px"><col style="width:34px"><col style="width:44px"><col style="width:38px"><col style="width:44px"><col style="width:38px"></colgroup><thead><tr>
          <th class="seq">#</th><th class="sk" data-sk="k" title="点击排序">映射省<span class="arr"></span></th><th class="num cons sk" data-sk="cons" title="点击排序">消耗K<span class="arr"></span></th><th class="num cons sk" data-sk="scp" title="点击排序">SCP<span class="arr"></span></th><th class="num in sk" data-sk="inn" title="点击排序">流入K<span class="arr"></span></th><th class="num in sk" data-sk="inShare" title="点击排序">流入%<span class="arr"></span></th><th class="num out sk" data-sk="out" title="点击排序">流出K<span class="arr"></span></th><th class="num out sk" data-sk="outShare" title="点击排序">流出%<span class="arr"></span></th>
        </tr></thead><tbody id="y24Body"></tbody><tfoot id="y24Foot"></tfoot></table></div>
      </div>
      <div class="panel y25">
        <div class="panel-h"><span>2025 全年</span><span class="cap">踢出库年 2023</span></div>
        <div class="year-kpis" id="yk25"></div>
        <div class="tbl-wrap yr"><table class="xt"><colgroup><col style="width:22px"><col style="width:58px"><col style="width:48px"><col style="width:34px"><col style="width:44px"><col style="width:38px"><col style="width:44px"><col style="width:38px"></colgroup><thead><tr>
          <th class="seq">#</th><th class="sk" data-sk="k" title="点击排序">映射省<span class="arr"></span></th><th class="num cons sk" data-sk="cons" title="点击排序">消耗K<span class="arr"></span></th><th class="num cons sk" data-sk="scp" title="点击排序">SCP<span class="arr"></span></th><th class="num in sk" data-sk="inn" title="点击排序">流入K<span class="arr"></span></th><th class="num in sk" data-sk="inShare" title="点击排序">流入%<span class="arr"></span></th><th class="num out sk" data-sk="out" title="点击排序">流出K<span class="arr"></span></th><th class="num out sk" data-sk="outShare" title="点击排序">流出%<span class="arr"></span></th>
        </tr></thead><tbody id="y25Body"></tbody><tfoot id="y25Foot"></tfoot></table></div>
      </div>
      <div class="panel">
        <div class="panel-h"><span>2026 的 1–11</span><span class="cap">踢出库年 2024</span></div>
        <div class="year-kpis" id="yk26"></div>
        <div class="tbl-wrap yr"><table class="xt"><colgroup><col style="width:22px"><col style="width:58px"><col style="width:48px"><col style="width:34px"><col style="width:44px"><col style="width:38px"><col style="width:44px"><col style="width:38px"></colgroup><thead><tr>
          <th class="seq">#</th><th class="sk" data-sk="k" title="点击排序">映射省<span class="arr"></span></th><th class="num cons sk" data-sk="cons" title="点击排序">消耗K<span class="arr"></span></th><th class="num cons sk" data-sk="scp" title="点击排序">SCP<span class="arr"></span></th><th class="num in sk" data-sk="inn" title="点击排序">流入K<span class="arr"></span></th><th class="num in sk" data-sk="inShare" title="点击排序">流入%<span class="arr"></span></th><th class="num out sk" data-sk="out" title="点击排序">流出K<span class="arr"></span></th><th class="num out sk" data-sk="outShare" title="点击排序">流出%<span class="arr"></span></th>
        </tr></thead><tbody id="y26Body"></tbody><tfoot id="y26Foot"></tfoot></table></div>
      </div>
    </div>
  </div>
  <div class="kpis" id="kpis"></div>

  <div class="block">
    <div class="block-h"><span>消耗</span><span class="cap">2026 · Sell out · 按地区/大区 · 点行联动流出 SCP 与查询省</span></div>
    <div class="grid3">
      <div class="panel cons">
        <div class="panel-h"><span id="consGeoH">地区</span>
          <span class="seg cons" data-geo="cons"><button type="button" data-g="ar" class="on">地区</button><button type="button" data-g="rg">大区</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:100px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th id="consGeoTh">地区</th><th class="amt">消耗K</th><th class="num">占比</th><th class="num">件数</th>
        </tr></thead><tbody id="consGeoBody"></tbody><tfoot id="consGeoFoot"></tfoot></table></div>
      </div>
      <div class="panel cons">
        <div class="panel-h"><span id="consPH">产品规格</span>
          <span class="seg" data-prod="1"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:120px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">消耗K</th><th class="num">占比</th><th class="num">件数</th>
        </tr></thead><tbody id="consPBody"></tbody><tfoot id="consPFoot"></tfoot></table></div>
      </div>
      <div class="panel cons">
        <div class="panel-h"><span id="consSideH">SCP所在省</span><span class="cap">Sell out 省份</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>查询省</th><th class="amt">消耗K</th><th class="num">占比</th><th class="num">件数</th>
        </tr></thead><tbody id="consSideBody"></tbody><tfoot id="consSideFoot"></tfoot></table></div>
      </div>
    </div>
  </div>

  <div class="block">
    <div class="block-h"><span>流入</span><span class="cap">点选后看<strong>流入到该省</strong>（来自各地 SCP）· 与流出金额相互独立</span></div>
    <div class="grid3">
      <div class="panel in">
        <div class="panel-h"><span id="inGeoH">查询省</span>
          <span class="seg in" data-geo="in"><button type="button" data-g="pv" class="on">查询省</button><button type="button" data-g="rg">查询大区</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th id="inGeoTh">查询省</th><th class="amt">流入K</th><th class="num">占异地</th><th class="num">箱数</th>
        </tr></thead><tbody id="inBody"></tbody><tfoot id="inFoot"></tfoot></table></div>
      </div>
      <div class="panel in">
        <div class="panel-h"><span id="inPH">产品规格</span>
          <span class="seg" data-prod="1"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:120px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">流入K</th><th class="num">占消耗</th><th class="num">箱数</th>
        </tr></thead><tbody id="inPBody"></tbody><tfoot id="inPFoot"></tfoot></table></div>
      </div>
      <div class="panel in">
        <div class="panel-h"><span id="inSrcH">来源 SCP 地区</span><span class="cap">占该选</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>SCP 地区</th><th class="amt">流入K</th><th class="num">占比</th><th class="num">箱数</th>
        </tr></thead><tbody id="inSrcBody"></tbody><tfoot id="inSrcFoot"></tfoot></table></div>
      </div>
    </div>
  </div>

  <div class="block">
    <div class="block-h"><span>流出</span><span class="cap">点选后看<strong>从该 SCP 流出</strong>（去往各省）· 与流入金额相互独立</span></div>
    <div class="grid3">
      <div class="panel out">
        <div class="panel-h"><span id="outGeoH">SCP 地区</span>
          <span class="seg" data-geo="out"><button type="button" data-g="ar" class="on">地区</button><button type="button" data-g="rg">大区</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th id="outGeoTh">SCP 地区</th><th class="amt">流出K</th><th class="num">占异地</th><th class="num">箱数</th>
        </tr></thead><tbody id="outBody"></tbody><tfoot id="outFoot"></tfoot></table></div>
      </div>
      <div class="panel out">
        <div class="panel-h"><span id="outPH">产品规格</span>
          <span class="seg" data-prod="1"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:120px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">流出K</th><th class="num">占比</th><th class="num">箱数</th>
        </tr></thead><tbody id="outPBody"></tbody><tfoot id="outPFoot"></tfoot></table></div>
      </div>
      <div class="panel out">
        <div class="panel-h"><span id="outDstH">去向查询省</span><span class="cap">占该选</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>查询省</th><th class="amt">流出K</th><th class="num">占比</th><th class="num">箱数</th>
        </tr></thead><tbody id="outDstBody"></tbody><tfoot id="outDstFoot"></tfoot></table></div>
      </div>
    </div>
  </div>

  <div class="note"><strong>口径：</strong>扫码只取「本地or异地＝异地」，按件取该箱在异地里最早一次（不是整表第几次=1），金额＝Mapping 整箱总价÷1000。消耗＝Sell out 全部行。  ME 按产品+规格贴 Mapping，不用物料号；产品/规格/ME/产品性质同时滤扫码与消耗。
  <strong>三年总览：</strong>跟顶栏切片（映射省/大区/地区/产品/规格/ME/产品性质）。2026 另跟报备/微信/上年/出库年；24/25 扫码无这四列，跟不了。省份可合簇。产品规格列＝消耗 / SCP / 流入 / 流出；点映射省后流入≠流出。SCP＝机构代码去重。2024/2025＝全年，2026＝1–11，不可同比。
  <strong>映射省份：</strong>流入=所选查询省；流出=MAP 映射的 SCP 地区（山东→鲁东/鲁西南/鲁西北）；消耗=Sell out「省份」=该省（不因流出表缺行而裁掉）。与大区/地区聚焦互斥。
  <strong>点地区/大区：</strong>消耗跟该 SCP 地区/大区。电商 / EKA / GTM 进全国表与切片，点省时若省份命中则计入该省。地图需同目录 echarts.min.js。</div>
</div>
</div>
<div class="pane" id="pane-map">
  <div class="map-stage">
    <div class="map-toolbar">
      <span class="lab">地图指标</span>
      <span class="seg" id="mapMetric">
        <button type="button" data-mm="in" class="on">流入</button>
        <button type="button" data-mm="out">流出</button>
        <button type="button" data-mm="cons">消耗</button>
        <button type="button" data-mm="net">净流入</button>
      </span>
      <span class="hint" style="color:var(--muted);font-size:11px">跟产品/规格/ME/产品性质 · 点击省份聚焦映射省份 · 马圈等非标准省名不绘入地图</span>
    </div>
    <div class="map-grid">
      <div class="map-card">
        <div class="panel-h"><span id="mapTitle">映射省份 · 流入</span><span class="cap" id="mapCap">单位 K</span></div>
        <div id="mapChart"></div>
      </div>
      <div class="map-card map-rank">
        <div class="panel-h"><span id="mapRankH">省份排名</span><span class="cap">点行同聚焦</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:72px"><col><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>映射省</th><th class="amt" id="mapRankAmt">流入K</th><th class="num">箱/件</th>
        </tr></thead><tbody id="mapRankBody"></tbody><tfoot id="mapRankFoot"></tfoot></table></div>
      </div>
    </div>
  </div>
</div>
<div class="pane" id="pane-insight">
  <div class="insight-stage">
    <div class="insight-note">规则（随当前切片变化）：<strong>① 流入/消耗比偏高</strong>（流入≥1000K 且 比≥中位×2 与 0.08 的较大值）；<strong>② 排名错位</strong>（流入 Top15 且 消耗排名落后流入排名≥8）；马圈省名已排除。消耗按 Sell out「SCP所在省/省份」实汇总。</div>
    <div class="insight-grid">
      <div class="insight-card">
        <div class="panel-h"><span>省份：流入偏高 / 消耗相对不多</span><span class="cap">点行聚焦映射省份</span></div>
        <div class="tbl-wrap" style="height:auto;max-height:520px"><table class="xt"><colgroup><col style="width:32px"><col style="width:72px"><col style="width:70px"><col style="width:70px"><col style="width:56px"><col style="width:52px"><col style="width:52px"><col></colgroup><thead><tr>
          <th class="seq">#</th><th>映射省</th><th class="num">流入K</th><th class="num">消耗K</th><th class="num">流入/消耗</th><th class="num">流入#</th><th class="num">消耗#</th><th>标记</th>
        </tr></thead><tbody id="insightBody"></tbody></table></div>
      </div>
    </div>
  </div>
</div>
<div class="pane" id="pane-insightProd">
  <div class="insight-stage">
    <div class="insight-note">按<strong>映射省份 × 产品</strong>汇总。标记规则：流入≥300K，且（流入/消耗≥阈值 或 流入≥800K且比≥0.35）；阈值=max(中位×2, 0.35)。点行会聚焦该省并单选该产品，便于回总览下钻。</div>
    <div class="insight-grid">
      <div class="insight-card">
        <div class="panel-h"><span>省×产品：流入偏高 / 消耗相对不多</span><span class="cap" id="insightProdCap">点行聚焦省+产品</span></div>
        <div class="tbl-wrap" style="height:auto;max-height:560px"><table class="xt"><colgroup><col style="width:32px"><col style="width:64px"><col style="width:100px"><col style="width:70px"><col style="width:70px"><col style="width:56px"><col style="width:48px"><col></colgroup><thead><tr>
          <th class="seq">#</th><th>映射省</th><th>产品</th><th class="num">流入K</th><th class="num">消耗K</th><th class="num">流入/消耗</th><th class="num">箱数</th><th>标记</th>
        </tr></thead><tbody id="insightProdBody"></tbody></table></div>
      </div>
    </div>
  </div>
</div>
<div class="foot">异地流入流出总览 · 大区地区版 · 2026 YTD 1–11</div>
<script src="echarts.min.js"></script>
<script>
"""

JS = r"""
const F=DATA.fact, D=F.dict, R=F.rows, C=DATA.cons, CD=C.dict, CR=C.rows, MAP=DATA.map;
const Y24=DATA.y24||{fact:{dict:{pv:[],ar:[],rg:[],p:[],s:[]},rows:[]},cons:{dict:{ar:[],rg:[],pv:[],p:[],s:[],scp:[]},rows:[]},tot:0,n:0,consAmt:0,consN:0};
const Y25=DATA.y25||{fact:{dict:{pv:[],ar:[],rg:[],p:[],s:[]},rows:[]},cons:{dict:{ar:[],rg:[],pv:[],p:[],s:[],scp:[]},rows:[]},tot:0,n:0,consAmt:0,consN:0};
// 扫码切片不含映射省/大区/地区：三者只做「聚焦」，同时驱动消耗·流入·流出
const SCAN_DIMS=["py","wx","ba","ot","me","pn","p","s"], FOCUS_DIMS=["mpv","rg","ar"], GEO_DIMS=["rg","ar"];
const DIMS=[...SCAN_DIMS.slice(0,4),...FOCUS_DIMS,...SCAN_DIMS.slice(4)];
const DIX={py:7,wx:6,ba:5,ot:8,rg:2,ar:1,p:3,s:4};
const ORDER={py:["是","否","(空)"],wx:["异常","正常"],ba:["有","无"],ot:["2026","2025","未扫码"],pn:["甲类","乙类","其他"],rg:["东区","南区","西区","中区","北区","西北区","GTM"]};
function skipGeoAr(ar){ return !ar; }
function skipGeoRg(rg){ return !rg; }
function meOf(p,s){ return (MAP.meOf||{})[p+"\t"+s] || "(空)"; }
function pnOf(p,s){ return (MAP.pnOf||DATA.pnMap||{})[p+"\t"+s] || "其他"; }
function passPSEx(p,s,ex){
  if(ex!=="p" && sel.p.size && !sel.p.has(p)) return false;
  if(ex!=="s" && sel.s.size && !sel.s.has(s)) return false;
  if(ex!=="me" && sel.me.size && !sel.me.has(meOf(p,s))) return false;
  if(ex!=="pn" && sel.pn.size && !sel.pn.has(pnOf(p,s))) return false;
  return true;
}
function passPS(p,s){ return passPSEx(p,s,null); }
function addHistOpts(map, dim, ex){
  for(const pack of [Y24,Y25]){
    const fd=pack.fact&&pack.fact.dict, fr=(pack.fact&&pack.fact.rows)||[];
    if(fd){
      for(const r of fr){
        const p=fd.p[r[3]], s=fd.s[r[4]];
        if(!passPSEx(p,s,ex)) continue;
        const v=dim==="me"?meOf(p,s):dim==="pn"?pnOf(p,s):dim==="p"?p:s;
        const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[5]; c.n+=r[6]; map.set(v,c);
      }
    }
    const cd=pack.cons&&pack.cons.dict, cr=(pack.cons&&pack.cons.rows)||[];
    if(cd){
      for(const r of cr){
        const p=cd.p[r[3]], s=cd.s[r[4]];
        if(!passPSEx(p,s,ex)) continue;
        const v=dim==="me"?meOf(p,s):dim==="pn"?pnOf(p,s):dim==="p"?p:s;
        const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[5]; map.set(v,c);
      }
    }
  }
}
const sel={py:new Set(["否"]),wx:new Set(["正常"]),ba:new Set(["无"]),ot:new Set(),mpv:new Set(),rg:new Set(),ar:new Set(),me:new Set(),pn:new Set(),p:new Set(),s:new Set()};
const selIn=new Set(), selOut=new Set(), selCons=new Set();
const openInP=new Set(), openOutP=new Set(), openConsP=new Set();
let prodMode="sku", consGeo="ar", inGeo="pv", outGeo="ar", mapMetric="in", activeTab="overview";
let mapChart=null, geoFocus=null;
const MAP_PROVINCES=new Set((typeof CHINA_GEO!=="undefined"&&CHINA_GEO.features||[]).map(f=>f.properties.name));
function fmt(v,d){if(v==null||Number.isNaN(v))return "—";const n=Number(v);const s=n.toLocaleString("zh-CN",{minimumFractionDigits:d,maximumFractionDigits:d});return d?s:s.replace(/\.0+$/,"");}
function pct(v){return v==null?"—":(v*100).toFixed(1)+"%";}
function esc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function mx(rows){return Math.max(1e-9,...rows.map(r=>r.amt));}
function amtCell(amt,max,cls){
  const p=Math.max(0,Math.min(100,amt/max*100)).toFixed(1);
  return `<td class="amt"><div class="amt-in"><span class="av">${fmt(amt,1)}</span><span class="track"><span class="bar ${cls}" style="width:${p}%"></span></span></div></td>`;
}
function amtFoot(v){return `<td class="amt"><div class="amt-in"><span class="av">${fmt(v,1)}</span></div></td>`;}
function passEx(r,ex){
  for(const d of SCAN_DIMS){
    if(d===ex) continue;
    const set=sel[d]; if(!set.size) continue;
    const v=d==="me"?meOf(D.p[r[3]], D.s[r[4]]):d==="pn"?pnOf(D.p[r[3]], D.s[r[4]]):D[d][r[DIX[d]]];
    if(!set.has(v)) return false;
  }
  return true;
}
function optionsFor(dim){
  const map=new Map();
  if(dim==="mpv"){
    for(const r of R){
      if(!passEx(r,null)) continue;
      const v=D.pv[r[0]];
      if(!v) continue;
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[9]; c.n++; map.set(v,c);
    }
    // 补上仅有映射、无流入的省
    Object.keys(MAP.pvToAr||{}).forEach(pv=>{
      if(!pv || map.has(pv)) return;
      map.set(pv,{v:pv,amt:0,n:0});
    });
  } else if(GEO_DIMS.includes(dim)){
    const ix=DIX[dim];
    for(const r of R){
      if(!passEx(r,null)) continue;
      const v=D[dim][r[ix]];
      if(dim==="ar" && skipGeoAr(v)) continue;
      if(dim==="rg" && skipGeoRg(v)) continue;
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[9]; c.n++; map.set(v,c);
    }
    const cix=dim==="rg"?1:0;
    for(const r of CR){
      if(!passConsEx(r,dim)) continue;
      const v=CD[dim][r[cix]];
      if(dim==="ar" && skipGeoAr(v)) continue;
      if(dim==="rg" && skipGeoRg(v)) continue;
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[5]; map.set(v,c);
    }
  } else if(dim==="me"||dim==="pn"){
    const of=dim==="me"?meOf:pnOf;
    for(const r of R){
      if(!passEx(r,dim)) continue;
      const v=of(D.p[r[3]], D.s[r[4]]);
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[9]; c.n++; map.set(v,c);
    }
    for(const r of CR){
      if(!passConsEx(r,dim)) continue;
      const v=of(CD.p[r[3]], CD.s[r[4]]);
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[5]; map.set(v,c);
    }
    addHistOpts(map, dim, dim);
  } else {
    const ix=DIX[dim];
    for(const r of R){
      if(!passEx(r,dim)) continue;
      const v=D[dim][r[ix]];
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[9]; c.n++; map.set(v,c);
    }
    if(dim==="p"||dim==="s"){
      const cix=dim==="p"?3:4;
      for(const r of CR){
        if(!passConsEx(r,dim)) continue;
        const v=CD[dim][r[cix]];
        const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[5]; map.set(v,c);
      }
      addHistOpts(map, dim, dim);
    }
  }
  let arr=[...map.values()];
  const ord=ORDER[dim];
  if(ord) arr.sort((a,b)=>(ord.indexOf(a.v)<0?99:ord.indexOf(a.v))-(ord.indexOf(b.v)<0?99:ord.indexOf(b.v)));
  else arr.sort((a,b)=>b.amt-a.amt);
  return arr;
}
function passConsEx(r,ex){
  const checks=[["p",3],["s",4]];
  for(const [d,ix] of checks){
    if(d===ex) continue;
    const set=sel[d]; if(set.size&&!set.has(CD[d][r[ix]])) return false;
  }
  if(ex!=="me" && sel.me.size){
    if(!sel.me.has(meOf(CD.p[r[3]], CD.s[r[4]]))) return false;
  }
  if(ex!=="pn" && sel.pn.size){
    if(!sel.pn.has(pnOf(CD.p[r[3]], CD.s[r[4]]))) return false;
  }
  return true;
}
function renderDd(dim){
  const dd=document.getElementById("dd-"+dim), list=dd.querySelector(".dd-list"), btn=dd.querySelector(".dd-btn");
  const set=sel[dim], opts=optionsFor(dim);
  list.innerHTML=opts.map(o=>{
    const on=!set.size||set.has(o.v);
    return `<div class="dd-item" data-t="${esc(String(o.v).toLowerCase())}" data-v="${esc(o.v)}"><input type="checkbox" data-v="${esc(o.v)}" ${on?"checked":""}/><span class="dd-name">${esc(o.v)}</span><span style="margin-left:auto;color:#94a3b8;font-size:10px">${fmt(o.amt,0)}</span></div>`;
  }).join("");
  const lab=btn.querySelector(".lab"), cnt=btn.querySelector(".cnt");
  if(!set.size){lab.textContent="全部";cnt.textContent=String(opts.length);cnt.className="cnt";}
  else {lab.textContent="";cnt.textContent=`已选 ${set.size}/${opts.length}`;cnt.className="cnt on";}
}
function bindDd(dim){
  const dd=document.getElementById("dd-"+dim);
  dd.querySelector(".dd-btn").addEventListener("click",e=>{e.stopPropagation();document.querySelectorAll(".dd.open").forEach(x=>{if(x!==dd)x.classList.remove("open");});dd.classList.toggle("open");});
  dd.querySelector(".dd-panel").addEventListener("click",e=>e.stopPropagation());
  dd.querySelector(".dd-search").addEventListener("input",e=>{
    const q=e.target.value.trim().toLowerCase();
    dd.querySelectorAll(".dd-item").forEach(it=>it.classList.toggle("hide",q&&!it.dataset.t.includes(q)));
  });
  dd.querySelector(".dd-list").addEventListener("change",e=>{
    const box=e.target; if(!box.matches("input")) return;
    const set=sel[dim], checks=[...dd.querySelectorAll("input")];
    set.clear(); checks.forEach(c=>{if(c.checked) set.add(c.dataset.v);});
    if(set.size===checks.length) set.clear();
    if(FOCUS_DIMS.includes(dim)) applyFocusFromSlicer(dim);
    drawAll();
  });
  dd.querySelector(".dd-list").addEventListener("click",e=>{
    const name=e.target.closest(".dd-name"); if(!name) return;
    e.preventDefault(); e.stopPropagation();
    const v=name.parentElement.dataset.v;
    sel[dim].clear(); sel[dim].add(v);
    if(FOCUS_DIMS.includes(dim)) applyFocusFromSlicer(dim);
    drawAll();
  });
}
document.addEventListener("click",()=>document.querySelectorAll(".dd.open").forEach(x=>x.classList.remove("open")));
document.querySelectorAll(".sl-field").forEach(f=>{
  const dim=f.dataset.dim;
  f.querySelector('[data-act="all"]').onclick=()=>{
    sel[dim].clear();
    if(FOCUS_DIMS.includes(dim)) applyFocusFromSlicer(dim);
    drawAll();
  };
  f.querySelector('[data-act="clear"]').onclick=()=>{
    sel[dim].clear(); sel[dim].add("__none__");
    if(FOCUS_DIMS.includes(dim)) applyFocusFromSlicer(dim);
    drawAll();
  };
});
document.getElementById("btnReset").onclick=()=>{
  DIMS.forEach(d=>sel[d].clear());
  sel.py.add("否"); sel.wx.add("正常"); sel.ba.add("无");
  selIn.clear();selOut.clear();selCons.clear();
  consGeo="ar"; inGeo="pv"; outGeo="ar"; prodMode="sku"; geoFocus=null;
  openInP.clear(); openOutP.clear(); openConsP.clear();
  document.querySelectorAll(".seg[data-geo]").forEach(seg=>{
    const def=seg.dataset.geo==="in"?"pv":"ar";
    seg.querySelectorAll("button").forEach(b=>b.classList.toggle("on",b.dataset.g===def));
  });
  document.querySelectorAll(".seg[data-prod] button").forEach(b=>b.classList.toggle("on",b.dataset.m==="sku"));
  drawAll();
};
function hasFocusSel(set){ return set.size && ![...set].includes("__none__"); }
function applyFocusFromSlicer(src){
  selCons.clear(); selOut.clear(); selIn.clear();
  if(src==="mpv"){
    sel.rg.clear(); sel.ar.clear();
    geoFocus=null;
    if(hasFocusSel(sel.mpv)){
      geoFocus="pv";
      sel.mpv.forEach(pv=>{
        if(pv==="__none__") return;
        selIn.add(pv);
        (MAP.pvToAr[pv]||[]).forEach(a=>{ if(a) selOut.add(a); });
      });
    }
    return;
  }
  if(src==="rg"){ sel.mpv.clear(); sel.ar.clear(); }
  if(src==="ar"){ sel.mpv.clear(); sel.rg.clear(); }
  if(hasFocusSel(sel.ar)){
    geoFocus="ar";
    sel.ar.forEach(a=>{ if(a!=="__none__" && a) selOut.add(a); });
  } else if(hasFocusSel(sel.rg)){
    geoFocus="rg";
    Object.entries(MAP.arRg||{}).forEach(([a,rg])=>{
      if(sel.rg.has(rg) && a && rg) selOut.add(a);
    });
  } else {
    geoFocus=null;
  }
  [...selOut].forEach(a=>(MAP.arToPv[a]||[]).forEach(p=>selIn.add(p)));
  sel.mpv.clear();
  selIn.forEach(pv=>sel.mpv.add(pv));
}

function fillParent(bodyId,footId,rows,cls,tot,onSet,nameKey){
  const nk=nameKey||"k";
  const m=mx(rows.length?rows:[{amt:1}]);
  document.getElementById(bodyId).innerHTML=rows.map((r,i)=>`<tr class="par${onSet.has(r.k)?" on":""}" data-k="${esc(r.k)}"><td class="seq">${i+1}</td>
    <td class="nm">${esc(r[nk]||r.k)}${r.sub?`<span class="share"> ${esc(r.sub)}</span>`:""}</td>
    ${amtCell(r.amt,m,cls)}
    <td class="num share">${pct(tot?r.amt/tot:null)}</td>
    <td class="num">${fmt(r.n,0)}</td></tr>`).join("");
  const picked=onSet&&onSet.size?rows.filter(r=>onSet.has(r.k)):rows;
  const sumN=picked.reduce((s,r)=>s+r.n,0), sumA=picked.reduce((s,r)=>s+r.amt,0);
  const lab=onSet&&onSet.size?"所选合计":"合计";
  const shareLab=onSet&&onSet.size?pct(tot?sumA/tot:null):"100%";
  document.getElementById(footId).innerHTML=`<tr><td></td><td>${lab}</td>${amtFoot(sumA)}<td class="num">${shareLab}</td><td class="num">${fmt(sumN,0)}</td></tr>`;
}
function fillSide(bodyId,footId,titleId,title,rows,parentAmt,cls){
  if(titleId) document.getElementById(titleId).textContent=title;
  const list=rows||[];
  const m=mx(list.length?list:[{amt:1}]);
  document.getElementById(bodyId).innerHTML=list.map((r,i)=>`<tr><td class="seq">${i+1}</td>
    <td class="nm" title="${esc(r.k)}${r.sub?" "+r.sub:""}">${esc(r.k)}${r.sub?`<span class="share"> ${esc(r.sub)}</span>`:""}</td>
    ${amtCell(r.amt,m,cls)}
    <td class="num share">${pct(parentAmt?r.amt/parentAmt:null)}</td>
    <td class="num">${fmt(r.n,0)}</td></tr>`).join("");
  const sumA=list.reduce((s,r)=>s+r.amt,0), sumN=list.reduce((s,r)=>s+r.n,0);
  document.getElementById(footId).innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">${pct(parentAmt?sumA/parentAmt:null)}</td><td class="num">${fmt(sumN,0)}</td></tr>`;
}
function groupByProd(rows){
  const m=new Map();
  for(const r of rows||[]){
    const p=r.prod||r.k;
    if(!m.has(p)) m.set(p,{k:p,amt:0,n:0,kids:[]});
    const g=m.get(p); g.amt+=r.amt; g.n+=r.n;
    g.kids.push({k:r.spec||"",amt:r.amt,n:r.n});
  }
  const out=[...m.values()].sort((a,b)=>b.amt-a.amt);
  out.forEach(g=>g.kids.sort((a,b)=>b.amt-a.amt));
  return out;
}
function normSpec(s){
  return String(s??"").replace(/毫升/g,"ml").replace(/升/g,"L").replace(/千克|公斤/g,"kg").replace(/克/g,"g").replace(/\s+/g,"").toLowerCase();
}
function shareVsCons(amt, consAmt){
  if(consAmt==null||!Number.isFinite(consAmt)||consAmt<=1e-12) return "—";
  return pct(amt/consAmt);
}
function fillProd(bodyId,footId,titleId,name,rows,parentAmt,cls,openSet,unitLab,consShare){
  const list=rows||[];
  const nLab=unitLab||"个";
  const useCons=!!consShare;
  const shareOf=(rowAmt,prod,spec)=>{
    if(!useCons) return pct(parentAmt?rowAmt/parentAmt:null);
    if(prodMode==="prod" && (spec==null||spec==="")) return shareVsCons(rowAmt, consShare.byProd.get(prod));
    return shareVsCons(rowAmt, consShare.bySku.get(prod+"\t"+normSpec(spec)));
  };
  if(prodMode!=="prod"){
    document.getElementById(titleId).textContent=name+" · 产品规格 "+list.length+" "+nLab;
    const m=mx(list.length?list:[{amt:1}]);
    document.getElementById(bodyId).innerHTML=list.map((r,i)=>`<tr><td class="seq">${i+1}</td>
      <td class="nm" title="${esc(r.k)}">${esc(r.k)}</td>
      ${amtCell(r.amt,m,cls)}
      <td class="num share">${shareOf(r.amt,r.prod,r.spec)}</td>
      <td class="num">${fmt(r.n,0)}</td></tr>`).join("");
    const sumA=list.reduce((s,r)=>s+r.amt,0), sumN=list.reduce((s,r)=>s+r.n,0);
    const footShare=useCons?shareVsCons(sumA,consShare.tot):pct(parentAmt?sumA/parentAmt:null);
    document.getElementById(footId).innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">${footShare}</td><td class="num">${fmt(sumN,0)}</td></tr>`;
    return;
  }
  const gs=groupByProd(list);
  document.getElementById(titleId).textContent=name+" · 产品 "+gs.length+" 个";
  const m=mx(gs.length?gs:[{amt:1}]);
  document.getElementById(bodyId).innerHTML=gs.map((g,i)=>{
    const open=openSet.has(g.k);
    let html=`<tr class="pk${open?" on":""}" data-k="${esc(g.k)}"><td class="seq">${i+1}</td>
      <td class="nm" title="${esc(g.k)}"><span class="exp">${open?"▾":"▸"}</span>${esc(g.k)}</td>
      ${amtCell(g.amt,m,cls)}
      <td class="num share">${shareOf(g.amt,g.k,"")}</td>
      <td class="num">${fmt(g.n,0)}</td></tr>`;
    if(open) g.kids.forEach(k=>{
      html+=`<tr class="psk"><td class="seq"></td><td class="nm">└ ${esc(k.k)}</td>
        ${amtCell(k.amt,m,cls)}
        <td class="num share">${shareOf(k.amt,g.k,k.k)}</td>
        <td class="num">${fmt(k.n,0)}</td></tr>`;
    });
    return html;
  }).join("");
  const sumA=list.reduce((s,r)=>s+r.amt,0), sumN=list.reduce((s,r)=>s+r.n,0);
  const footShare=useCons?shareVsCons(sumA,consShare.tot):pct(parentAmt?sumA/parentAmt:null);
  document.getElementById(footId).innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">${footShare}</td><td class="num">${fmt(sumN,0)}</td></tr>`;
}
function toList(map){return [...map.values()].sort((a,b)=>b.amt-a.amt);}
function bump(map,k,amt,n,extra){
  const o=map.get(k)||Object.assign({k,amt:0,n:0,prod:{},src:{},dst:{}},extra||{});
  o.amt+=amt; o.n+=n; map.set(k,o); return o;
}
function bumpPS(obj,p,s,amt,n){
  const k=p+"\t"+s; const x=obj[k]||(obj[k]={prod:p,spec:s,k:(p+" "+s).trim(),amt:0,n:0});
  x.amt+=amt; x.n+=n;
}
function aggregate(){
  const inn=new Map(), out=new Map(), inRg=new Map(), outRg=new Map();
  let tot=0, n=0;
  for(const r of R){
    if(!passEx(r,null)) continue;
    const pv=D.pv[r[0]], ar=D.ar[r[1]], rg=D.rg[r[2]], p=D.p[r[3]], s=D.s[r[4]], amt=r[9];
    const qrg=MAP.pvRg[pv]||"";
    tot+=amt; n+=1;
    const i=bump(inn,pv,amt,1,{sub:qrg});
    bumpPS(i.prod,p,s,amt,1);
    const src=i.src[ar]||(i.src[ar]={k:ar,sub:MAP.arRg[ar]||rg,amt:0,n:0});
    src.amt+=amt; src.n+=1;
    const ir=bump(inRg,qrg||"(未映射)",amt,1);
    bumpPS(ir.prod,p,s,amt,1);
    const irsrc=ir.src[ar]||(ir.src[ar]={k:ar,sub:MAP.arRg[ar]||rg,amt:0,n:0});
    irsrc.amt+=amt; irsrc.n+=1;
    ir.pvs=(ir.pvs||new Set()); ir.pvs.add(pv);

    const o=bump(out,ar,amt,1,{sub:MAP.arRg[ar]||rg});
    bumpPS(o.prod,p,s,amt,1);
    const dst=o.dst[pv]||(o.dst[pv]={k:pv,sub:qrg,amt:0,n:0});
    dst.amt+=amt; dst.n+=1;
    const org=MAP.arRg[ar]||rg;
    const og=bump(outRg,org||"(未映射)",amt,1);
    bumpPS(og.prod,p,s,amt,1);
    const od=og.dst[pv]||(og.dst[pv]={k:pv,sub:qrg,amt:0,n:0});
    od.amt+=amt; od.n+=1;
    og.ars=(og.ars||new Set()); og.ars.add(ar);
  }
  const IN=toList(inn).map(r=>({k:r.k,sub:r.sub,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt),src:Object.values(r.src).sort((a,b)=>b.amt-a.amt)}));
  const INRG=toList(inRg).map(r=>({k:r.k,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt),src:Object.values(r.src).sort((a,b)=>b.amt-a.amt),pvs:[...(r.pvs||[])]}));
  const OUT=toList(out).map(r=>({k:r.k,sub:r.sub,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt),dst:Object.values(r.dst).sort((a,b)=>b.amt-a.amt)}));
  const OUTRG=toList(outRg).map(r=>({k:r.k,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt),dst:Object.values(r.dst).sort((a,b)=>b.amt-a.amt),ars:[...(r.ars||[])]}));
  return {IN,INRG,OUT,OUTRG,tot,n};
}
function focusRgs(){
  if(sel.rg.size) return new Set(sel.rg);
  return new Set([...selOut].map(a=>MAP.arRg[a]).filter(Boolean));
}
function consPassGeo(ar, rg, pv){
  if(selCons.size){
    if(consGeo==="ar") return selCons.has(ar);
    if(consGeo==="rg") return selCons.has(rg);
  }
  if(geoFocus==="pv" && selIn.size) return selIn.has(pv);
  if(geoFocus==="ar" && selOut.size) return selOut.has(ar);
  if(geoFocus==="rg"){
    const rgs=focusRgs();
    return !rgs.size || rgs.has(rg);
  }
  if(selIn.size) return selIn.has(pv);
  if(selOut.size) return selOut.has(ar);
  return true;
}
function consAggregate(){
  const byAr=new Map(), byRg=new Map();
  let tot=0,n=0;
  for(const r of CR){
    if(!passConsEx(r,null)) continue;
    const ar=CD.ar[r[0]], rg=CD.rg[r[1]], pv=CD.pv[r[2]], p=CD.p[r[3]], s=CD.s[r[4]], amt=r[5], pcs=r[6];
    if(!consPassGeo(ar, rg, pv)) continue;
    tot+=amt; n+=pcs;
    const a=bump(byAr,ar,amt,pcs,{sub:rg});
    bumpPS(a.prod,p,s,amt,pcs);
    const g=bump(byRg,rg,amt,pcs);
    bumpPS(g.prod,p,s,amt,pcs);
    g.ars=(g.ars||new Set()); g.ars.add(ar);
  }
  const AR=toList(byAr).map(r=>({k:r.k,sub:r.sub,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt)}));
  const RG=toList(byRg).map(r=>({k:r.k,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt),ars:[...(r.ars||[])]}));
  return {AR,RG,tot,n};
}
function consByScpProvince(filterArs, filterRgs){
  const m=new Map();
  const arSet=filterArs&&filterArs.size?filterArs:null;
  const rgSet=filterRgs&&filterRgs.size?filterRgs:null;
  for(const r of CR){
    if(!passConsEx(r,null)) continue;
    const ar=CD.ar[r[0]], rg=CD.rg[r[1]], pv=CD.pv[r[2]], amt=r[5], pcs=r[6];
    if(arSet && !arSet.has(ar)) continue;
    if(rgSet && !rgSet.has(rg)) continue;
    if(!arSet && !rgSet && !consPassGeo(ar, rg, pv)) continue;
    bump(m,pv||"(空)",amt,pcs,{sub:MAP.pvRg[pv]||rg||""});
  }
  return toList(m);
}
function syncGeoSlicerFromFocus(){
  sel.ar.clear(); sel.rg.clear(); sel.mpv.clear();
  if(selOut.size===1){ const a=[...selOut][0]; sel.ar.add(a); }
  else if(selOut.size>1){
    const rgs=new Set([...selOut].map(a=>MAP.arRg[a]).filter(Boolean));
    if(rgs.size===1) sel.rg.add([...rgs][0]);
    else selOut.forEach(a=>sel.ar.add(a));
  }
  selIn.forEach(pv=>sel.mpv.add(pv));
}
function pickPv(pv){
  if(pv && selIn.size===1 && selIn.has(pv) && !selCons.size){ selIn.clear(); selOut.clear(); geoFocus=null; syncGeoSlicerFromFocus(); return; }
  selIn.clear(); if(pv) selIn.add(pv);
  selOut.clear(); if(pv) (MAP.pvToAr[pv]||[]).forEach(a=>{ if(a) selOut.add(a); });
  geoFocus=pv?"pv":null; selCons.clear(); syncGeoSlicerFromFocus();
}
function pickInRg(rg){
  const curRgs=new Set([...selIn].map(pv=>MAP.pvRg[pv]||"").filter(Boolean));
  if(rg && curRgs.size===1 && curRgs.has(rg) && !selCons.size){ selIn.clear(); selOut.clear(); geoFocus=null; syncGeoSlicerFromFocus(); return; }
  selIn.clear(); selOut.clear(); selCons.clear();
  if(!rg){ geoFocus=null; syncGeoSlicerFromFocus(); return; }
  geoFocus="pv";
  Object.keys(MAP.pvRg||{}).forEach(pv=>{ if(MAP.pvRg[pv]===rg) selIn.add(pv); });
  [...selIn].forEach(pv=>(MAP.pvToAr[pv]||[]).forEach(a=>{ if(a) selOut.add(a); }));
  syncGeoSlicerFromFocus();
}
function pickAr(ar){
  if(!ar) return;
  if(ar && selOut.size===1 && selOut.has(ar) && !selCons.size){ selIn.clear(); selOut.clear(); geoFocus=null; syncGeoSlicerFromFocus(); return; }
  selOut.clear(); selOut.add(ar);
  selIn.clear(); (MAP.arToPv[ar]||[]).forEach(p=>selIn.add(p));
  geoFocus="ar"; selCons.clear(); syncGeoSlicerFromFocus();
}
function pickOutRg(rg){
  const curArs=[...selOut];
  const allInRg=curArs.length && curArs.every(a=>(MAP.arRg[a]||"")===rg);
  if(rg && outGeo==="rg" && allInRg && !selCons.size){ selIn.clear(); selOut.clear(); geoFocus=null; syncGeoSlicerFromFocus(); return; }
  selOut.clear(); selIn.clear(); selCons.clear();
  if(!rg){ geoFocus=null; syncGeoSlicerFromFocus(); return; }
  geoFocus="rg";
  Object.keys(MAP.arRg||{}).forEach(a=>{ if(MAP.arRg[a]===rg && a) selOut.add(a); });
  [...selOut].forEach(a=>(MAP.arToPv[a]||[]).forEach(p=>selIn.add(p)));
  syncGeoSlicerFromFocus();
}
function pickCons(k){
  if(k && selCons.size===1 && selCons.has(k)){ selCons.clear(); syncGeoSlicerFromFocus(); return; }
  selCons.clear(); if(k) selCons.add(k);
  if(consGeo==="ar"){
    geoFocus="ar";
    selOut.clear(); if(k) selOut.add(k);
    selIn.clear(); if(k) (MAP.arToPv[k]||[]).forEach(p=>selIn.add(p));
  } else {
    geoFocus="rg";
    selOut.clear(); selIn.clear();
    if(k){
      Object.keys(MAP.arRg||{}).forEach(a=>{ if(MAP.arRg[a]===k && a) selOut.add(a); });
      [...selOut].forEach(a=>(MAP.arToPv[a]||[]).forEach(p=>selIn.add(p)));
    }
  }
  syncGeoSlicerFromFocus();
}
function ensureSel(IN,OUT){
  if(!selIn.size && !selOut.size) return;
  const pvs=new Set(IN.map(r=>r.k)), ars=new Set(OUT.map(r=>r.k));
  const inOk=[...selIn].filter(k=>pvs.has(k));
  const outOk=[...selOut].filter(k=>ars.has(k));
  if(!inOk.length && !outOk.length){ selIn.clear(); selOut.clear(); return; }
  if(inOk.length!==selIn.size){ selIn.clear(); inOk.forEach(k=>selIn.add(k)); }
  if(outOk.length!==selOut.size){ selOut.clear(); outOk.forEach(k=>selOut.add(k)); }
  if(!selOut.size && selIn.size){
    [...selIn].forEach(p=>(MAP.pvToAr[p]||[]).forEach(a=>{if(ars.has(a)) selOut.add(a);}));
  }
  if(!selIn.size && selOut.size){
    [...selOut].forEach(a=>(MAP.arToPv[a]||[]).forEach(p=>{if(pvs.has(p)) selIn.add(p);}));
  }
}
function labSet(set){return [...set].join(" / ")||"全部";}
function mergeP(list){
  const m=new Map();
  list.forEach(x=>{const o=m.get(x.k)||{k:x.k,prod:x.prod,spec:x.spec,amt:0,n:0}; o.amt+=x.amt; o.n+=x.n; m.set(x.k,o);});
  return toList(m);
}
function mergeSide(list){
  const m=new Map();
  list.forEach(x=>{const o=m.get(x.k)||{k:x.k,sub:x.sub,amt:0,n:0}; o.amt+=x.amt; o.n+=x.n; m.set(x.k,o);});
  return toList(m);
}
function outByPv(outAr, pv){
  let s=0;
  (MAP.pvToAr[pv]||[]).forEach(a=>{ const o=outAr.get(a); if(o) s+=o.amt; });
  return s;
}
function shareOf(num, den){ return den>1e-9 ? num/den : null; }
const CLUSTERS=MAP.clusters||{"京津冀":["北京","天津","河北"],"浙沪":["浙江","上海"],"黔渝":["贵州","重庆"],"马铃薯圈":["内蒙古","陕西-马圈","河北-马圈"]};
let yearMerge=true, yearGrain="pv", yearSkuMode="sku";
function outOfPvs(outAr, pvs){
  const ars=new Set();
  pvs.forEach(pv=>(MAP.pvToAr[pv]||[]).forEach(a=>ars.add(a)));
  let s=0;
  ars.forEach(a=>{ s+=outAr[a]||0; });
  return s;
}
function yearViewRows(y){
  const rows=y.rows||[];
  if(!yearMerge || selIn.size || selOut.size || selCons.size) return rows;
  const byK=new Map(rows.map(r=>[r.k,r]));
  const used=new Set();
  const out=[];
  Object.entries(CLUSTERS).forEach(([cl,pvs])=>{
    const mem=pvs.map(p=>byK.get(p)).filter(Boolean);
    if(!mem.length) return;
    mem.forEach(r=>used.add(r.k));
    const consAmt=mem.reduce((s,r)=>s+r.cons,0);
    const inAmt=mem.reduce((s,r)=>s+r.inn,0);
    const scps=new Set();
    mem.forEach(r=>(r.scps||[]).forEach(x=>scps.add(x)));
    const outAmt=outOfPvs(y.outAr||{}, pvs);
    out.push({k:cl, cons:consAmt, scp:scps.size, inn:inAmt, out:outAmt, inShare:shareOf(inAmt,consAmt), outShare:shareOf(outAmt,consAmt)});
  });
  rows.forEach(r=>{ if(!used.has(r.k)) out.push(r); });
  return out.filter(r=>r.cons||r.inn||r.out||r.scp);
}
function foldProdRows(skuRows){
  const m=new Map();
  skuRows.forEach(r=>{
    const o=m.get(r.prod)||{k:r.prod, prod:r.prod, cons:0, inn:0, out:0, scps:new Set()};
    o.cons+=r.cons; o.inn+=r.inn; o.out+=r.out||0;
    (r.scps||[]).forEach(x=>o.scps.add(x));
    m.set(r.prod,o);
  });
  return [...m.values()].map(o=>{
    const scp=o.scps.size, consAmt=o.cons, inAmt=o.inn, outAmt=o.out;
    return {k:o.k, prod:o.prod, cons:consAmt, scp, scps:[...o.scps], inn:inAmt, out:outAmt, inShare:shareOf(inAmt,consAmt), outShare:shareOf(outAmt,consAmt)};
  }).sort((a,b)=>b.inn-a.inn||b.cons-a.cons);
}
function passInGeo(pv){ return !selIn.size || selIn.has(pv); }
function passOutGeo(ar){ return !selOut.size || selOut.has(ar); }
function bumpSku(map, p, s, amt, n){
  const sk=(p||"(空)")+"\t"+(s||"(空)");
  const o=map.get(sk)||{prod:p||"(空)", spec:s||"(空)", amt:0, n:0};
  o.amt+=amt; o.n+=n; map.set(sk,o);
}
function foldYearScanCons(scanRows, getScan, consRows, getCons){
  const inn=new Map(), outAr=new Map(), consPv=new Map();
  const skuIn=new Map(), skuOut=new Map(), skuCons=new Map();
  const allScp=new Set();
  let inTot=0, inN=0, outTot=0, outN=0, consTot=0, consN=0;
  for(const r of scanRows){
    const x=getScan(r); if(!x || !passPS(x.p,x.s)) continue;
    const pv=x.pv||"(空)", ar=x.ar||"(空)";
    if(passInGeo(pv)){
      inTot+=x.amt; inN+=x.n;
      bump(inn, pv, x.amt, x.n);
      bumpSku(skuIn, x.p, x.s, x.amt, x.n);
    }
    if(passOutGeo(ar)){
      outTot+=x.amt; outN+=x.n;
      bump(outAr, ar, x.amt, x.n);
      bumpSku(skuOut, x.p, x.s, x.amt, x.n);
    }
  }
  for(const r of consRows){
    const x=getCons(r); if(!x || !passPS(x.p,x.s)) continue;
    if(!consPassGeo(x.ar, x.rg, x.pv)) continue;
    consTot+=x.amt; consN+=x.n;
    const k=x.pv||"(空)";
    const o=consPv.get(k)||{amt:0,n:0,scps:new Set()};
    o.amt+=x.amt; o.n+=x.n;
    if(x.scp){ o.scps.add(x.scp); allScp.add(x.scp); }
    consPv.set(k,o);
    const sk=(x.p||"(空)")+"\t"+(x.s||"(空)");
    const c=skuCons.get(sk)||{prod:x.p||"(空)", spec:x.s||"(空)", amt:0, n:0, scps:new Set()};
    c.amt+=x.amt; c.n+=x.n;
    if(x.scp) c.scps.add(x.scp);
    skuCons.set(sk,c);
  }
  const keys=new Set([...inn.keys(), ...consPv.keys(), ...Object.keys(MAP.pvToAr||{})]);
  const rows=[...keys].filter(Boolean).map(k=>{
    const innR=inn.get(k), consR=consPv.get(k);
    const consAmt=consR?consR.amt:0, inAmt=innR?innR.amt:0, outAmt=outByPv(outAr,k);
    return {k, cons:consAmt, scp:consR?consR.scps.size:0, scps:consR?[...consR.scps]:[], inn:inAmt, out:outAmt, inShare:shareOf(inAmt,consAmt), outShare:shareOf(outAmt,consAmt)};
  }).filter(r=>r.cons||r.inn||r.out||r.scp).sort((a,b)=>b.inn-a.inn||b.cons-a.cons);
  const skuKeys=new Set([...skuIn.keys(), ...skuOut.keys(), ...skuCons.keys()]);
  const skuRows=[...skuKeys].map(sk=>{
    const a=skuIn.get(sk), o=skuOut.get(sk), c=skuCons.get(sk);
    const prod=(c||a||o).prod, spec=(c||a||o).spec;
    const consAmt=c?c.amt:0, inAmt=a?a.amt:0, outAmt=o?o.amt:0;
    const scps=c?[...c.scps]:[];
    return {k:(prod+" "+spec).trim(), prod, spec, cons:consAmt, scp:scps.length, scps, inn:inAmt, out:outAmt, inShare:shareOf(inAmt,consAmt), outShare:shareOf(outAmt,consAmt)};
  }).filter(r=>r.cons||r.inn||r.out||r.scp).sort((a,b)=>b.inn-a.inn||b.cons-a.cons);
  const outArAmt={};
  outAr.forEach((v,k)=>{ outArAmt[k]=v.amt; });
  return {inTot, inN, consTot, consN, outTot, outN, scpTot:allScp.size, rows, outAr:outArAmt, skuRows, prodRows:foldProdRows(skuRows)};
}
function foldHistYear(pack){
  const fd=pack.fact&&pack.fact.dict, fr=(pack.fact&&pack.fact.rows)||[];
  const cd=pack.cons&&pack.cons.dict, cr=(pack.cons&&pack.cons.rows)||[];
  if(!fd||!cd) return {inTot:0,inN:0,consTot:0,consN:0,outTot:0,outN:0,scpTot:0,rows:[],outAr:{},skuRows:[],prodRows:[]};
  return foldYearScanCons(
    fr, r=>({p:fd.p[r[3]], s:fd.s[r[4]], pv:fd.pv[r[0]], ar:fd.ar[r[1]], rg:fd.rg[r[2]], amt:r[5], n:r[6]}),
    cr, r=>({p:cd.p[r[3]], s:cd.s[r[4]], pv:cd.pv[r[2]], ar:cd.ar[r[0]], rg:cd.rg[r[1]], amt:r[5], n:r[6], scp:(cd.scp||[])[r[7]]})
  );
}
function fold26Year(){
  return foldYearScanCons(
    R, r=>{
      if(!passEx(r,null)) return null;
      return {p:D.p[r[3]], s:D.s[r[4]], pv:D.pv[r[0]], ar:D.ar[r[1]], rg:D.rg[r[2]], amt:r[9], n:1};
    },
    CR, r=>{
      if(!passConsEx(r,null)) return null;
      return {p:CD.p[r[3]], s:CD.s[r[4]], pv:CD.pv[r[2]], ar:CD.ar[r[0]], rg:CD.rg[r[1]], amt:r[5], n:r[6], scp:(CD.scp||[])[r[7]]};
    }
  );
}
let yearSort={k:"inn", dir:-1};
const YEAR_CACHE={};
function yearDisplayRows(y){
  if(yearGrain==="sku") return yearSkuMode==="prod"?(y.prodRows||[]):(y.skuRows||[]);
  return yearViewRows(y);
}
function sortYearRows(rows){
  const {k,dir}=yearSort;
  return [...rows].sort((a,b)=>{
    if(k==="k"){
      const c=String(a.k).localeCompare(String(b.k),"zh");
      return c?c*dir:0;
    }
    let va=a[k], vb=b[k];
    if(k==="inShare"||k==="outShare"){
      if(va==null&&vb==null) return String(a.k).localeCompare(String(b.k),"zh");
      if(va==null) return 1;
      if(vb==null) return -1;
    }
    const d=(Number(va)||0)-(Number(vb)||0);
    return d?d*dir:String(a.k).localeCompare(String(b.k),"zh");
  });
}
const YEAR_PV_HEAD=`<colgroup><col style="width:22px"><col style="width:58px"><col style="width:48px"><col style="width:34px"><col style="width:44px"><col style="width:38px"><col style="width:44px"><col style="width:38px"></colgroup><thead><tr>
  <th class="seq">#</th><th class="sk" data-sk="k" title="点击排序">映射省<span class="arr"></span></th><th class="num cons sk" data-sk="cons" title="点击排序">消耗K<span class="arr"></span></th><th class="num cons sk" data-sk="scp" title="点击排序">SCP<span class="arr"></span></th><th class="num in sk" data-sk="inn" title="点击排序">流入K<span class="arr"></span></th><th class="num in sk" data-sk="inShare" title="点击排序">流入%<span class="arr"></span></th><th class="num out sk" data-sk="out" title="点击排序">流出K<span class="arr"></span></th><th class="num out sk" data-sk="outShare" title="点击排序">流出%<span class="arr"></span></th>
</tr></thead>`;
function yearSkuHead(){
  const lab=yearSkuMode==="prod"?"产品":"产品 / 规格";
  return `<colgroup><col style="width:22px"><col style="width:72px"><col style="width:44px"><col style="width:30px"><col style="width:42px"><col style="width:36px"><col style="width:42px"><col style="width:36px"></colgroup><thead><tr>
  <th class="seq">#</th><th class="sk" data-sk="k" title="点击排序">${lab}<span class="arr"></span></th><th class="num cons sk" data-sk="cons" title="点击排序">消耗K<span class="arr"></span></th><th class="num cons sk" data-sk="scp" title="点击排序">SCP<span class="arr"></span></th><th class="num in sk" data-sk="inn" title="点击排序">流入K<span class="arr"></span></th><th class="num in sk" data-sk="inShare" title="点击排序">流入%<span class="arr"></span></th><th class="num out sk" data-sk="out" title="点击排序">流出K<span class="arr"></span></th><th class="num out sk" data-sk="outShare" title="点击排序">流出%<span class="arr"></span></th>
</tr></thead>`;
}
function ensureYearTableLayout(){
  const sku=yearGrain==="sku";
  const token=sku?(yearSkuMode==="prod"?"prod":"sku"):"pv";
  document.querySelectorAll(".tbl-wrap.yr table.xt").forEach(tb=>{
    if(tb.dataset.layout===token) return;
    tb.dataset.layout=token;
    const bodyId=tb.querySelector("tbody").id, footId=tb.querySelector("tfoot").id;
    tb.innerHTML=(sku?yearSkuHead():YEAR_PV_HEAD)+`<tbody id="${bodyId}"></tbody><tfoot id="${footId}"></tfoot>`;
  });
  document.getElementById("yearMergeSeg").style.display=sku?"none":"";
  document.getElementById("yearSkuSeg").style.display=sku?"":"none";
  document.querySelectorAll("#yearGrainSeg button").forEach(b=>b.classList.toggle("on",b.dataset.g===yearGrain));
  document.querySelectorAll("#yearSkuSeg button").forEach(b=>b.classList.toggle("on",b.dataset.sm===yearSkuMode));
}
function paintYearHeads(){
  document.querySelectorAll(".grid-years th.sk").forEach(th=>{
    const on=th.dataset.sk===yearSort.k;
    th.classList.toggle("on", on);
    const arr=th.querySelector(".arr");
    if(arr) arr.textContent=on?(yearSort.dir<0?"▼":"▲"):"↕";
    if(th.dataset.sk==="outShare"){
      th.classList.toggle("dim", !yearMerge);
      th.title=yearMerge?"点击排序":"分省时一区多省流出重复，勿用来排";
    }
  });
  const cap=document.getElementById("yearCap");
  if(cap){
    const geoOn=selIn.size||selOut.size||selCons.size;
    if(yearGrain==="sku") cap.textContent=yearSkuMode==="prod"?"行＝产品 · 流入/流出跟切片":"行＝产品规格 · 流入/流出跟切片";
    else if(geoOn) cap.textContent="跟切片 · 合簇暂停";
    else cap.textContent=yearMerge?"合簇：京津冀/浙沪/黔渝/马圈各一行 · 流出不重复":"分省：各省分开 · 流出%勿用来排";
  }
  document.querySelectorAll("#yearMergeSeg button").forEach(b=>b.classList.toggle("on",(b.dataset.m==="1")===yearMerge));
}
function fillYearCol(id, y, boxLab){
  YEAR_CACHE[id]={y, boxLab};
  const sku=yearGrain==="sku";
  document.getElementById("yk"+id).innerHTML=`
    <div class="kpi cons"><div class="lab">消耗</div><div class="val">${fmt(y.consTot,0)}</div><div class="sub">K · ${fmt(y.scpTot,0)} 家 · ${fmt(y.consN,0)} 件</div></div>
    <div class="kpi in"><div class="lab">流入</div><div class="val">${fmt(y.inTot,0)}</div><div class="sub">K · ${fmt(y.inN,0)} 箱 · ${pct(shareOf(y.inTot,y.consTot))}</div></div>
    <div class="kpi out"><div class="lab">流出</div><div class="val">${fmt(y.outTot,0)}</div><div class="sub">K · ${boxLab} · ${pct(shareOf(y.outTot,y.consTot))}</div></div>`;
  const rows=sortYearRows(yearDisplayRows(y));
  document.getElementById("y"+id+"Body").innerHTML=rows.map((r,i)=>`<tr>
    <td class="seq">${i+1}</td><td class="nm"${sku?` title="${esc(r.k)}"`:""}>${esc(r.k)}</td>
    <td class="num cons">${fmt(r.cons,0)}</td>
    <td class="num cons">${fmt(r.scp,0)}</td>
    <td class="num in">${fmt(r.inn,0)}</td>
    <td class="num in">${pct(r.inShare)}</td>
    <td class="num out">${fmt(r.out,0)}</td>
    <td class="num out">${pct(r.outShare)}</td></tr>`).join("");
  document.getElementById("y"+id+"Foot").innerHTML=`<tr><td></td><td>合计</td>
    <td class="num cons">${fmt(y.consTot,0)}</td>
    <td class="num cons">${fmt(y.scpTot,0)}</td>
    <td class="num in">${fmt(y.inTot,0)}</td>
    <td class="num in">${pct(shareOf(y.inTot,y.consTot))}</td>
    <td class="num out">${fmt(y.outTot,0)}</td>
    <td class="num out">${pct(shareOf(y.outTot,y.consTot))}</td></tr>`;
}
function fillYears(){
  ensureYearTableLayout();
  fillYearCol("24", foldHistYear(Y24), "踢 2022");
  fillYearCol("25", foldHistYear(Y25), "踢 2023");
  fillYearCol("26", fold26Year(), "踢 2024");
  paintYearHeads();
}
function refillYearTables(){
  ensureYearTableLayout();
  ["24","25","26"].forEach(id=>{ const c=YEAR_CACHE[id]; if(c) fillYearCol(id, c.y, c.boxLab); });
  paintYearHeads();
}
function drawAll(){
  DIMS.forEach(renderDd);
  fillYears();
  const ag=aggregate();
  ensureSel(ag.IN,ag.OUT);
  const cg=consAggregate();
  const overview=!selIn.size && !selOut.size && !selCons.size;

  const inRows=inGeo==="pv"
    ?(overview?ag.IN:ag.IN.filter(r=>selIn.has(r.k)))
    :(overview?ag.INRG:ag.INRG.filter(r=>{
        if(selIn.size) return [...selIn].some(pv=>(MAP.pvRg[pv]||"")===r.k);
        return true;
      }));
  const outRows=outGeo==="ar"
    ?(overview?ag.OUT:ag.OUT.filter(r=>selOut.has(r.k)))
    :(overview?ag.OUTRG:ag.OUTRG.filter(r=>{
        if(selOut.size) return [...selOut].some(a=>(MAP.arRg[a]||"")===r.k);
        return true;
      }));
  const consRows=consGeo==="ar"?cg.AR:cg.RG;
  const inAmt=inRows.reduce((s,r)=>s+r.amt,0);
  const outAmt=outRows.reduce((s,r)=>s+r.amt,0);
  const consAmt=consRows.reduce((s,r)=>s+r.amt,0);
  const inP=[].concat(...inRows.map(r=>r.p));
  const inSrc=[].concat(...inRows.map(r=>r.src||[]));
  const outP=[].concat(...outRows.map(r=>r.p));
  const outDst=[].concat(...outRows.map(r=>r.dst||[]));
  const consP=[].concat(...consRows.map(r=>r.p));

  const consOn=consGeo==="ar"?selCons:(selCons.size?selCons:new Set());
  // highlight: for region mode mark selected region keys
  // 消耗高亮：点了消耗行用 selCons；否则在映射省聚焦时，高亮「当前消耗结果集」全部地区/大区
  // （避免 ensureSel 因扫码侧无流出而踢掉某地区，导致所选合计<100%，如山东缺鲁西北）
  let consHighlight=new Set(selCons);
  if(!selCons.size){
    if(selIn.size){
      if(consGeo==="ar") consHighlight=new Set(cg.AR.map(r=>r.k));
      else consHighlight=new Set(cg.RG.map(r=>r.k));
    } else if(selOut.size && consGeo==="ar"){
      consHighlight=new Set(selOut);
    } else if(selOut.size && consGeo==="rg"){
      consHighlight=new Set([...selOut].map(a=>MAP.arRg[a]).filter(Boolean));
    }
  }

  document.getElementById("consGeoTh").textContent=consGeo==="ar"?"地区":"大区";
  document.getElementById("consGeoH").textContent=consGeo==="ar"?"地区":"大区";
  document.getElementById("inGeoTh").textContent=inGeo==="pv"?"查询省":"查询大区";
  document.getElementById("inGeoH").textContent=inGeo==="pv"?"查询省":"查询大区";
  document.getElementById("outGeoTh").textContent=outGeo==="ar"?"SCP 地区":"大区";
  document.getElementById("outGeoH").textContent=outGeo==="ar"?"SCP 地区":"大区";

  fillParent("consGeoBody","consGeoFoot",consRows,"cons",cg.tot,consHighlight);
  fillProd("consPBody","consPFoot","consPH",labSet(consHighlight.size?consHighlight:new Set()),mergeP(consP),consAmt,"cons",openConsP,"条");
  {
    let arSet=null, rgSet=null;
    if(selCons.size){
      if(consGeo==="rg") rgSet=new Set(selCons);
      else arSet=new Set(selCons);
    } else if(geoFocus==="ar" && selOut.size){
      arSet=new Set(selOut);
    } else if(geoFocus==="rg"){
      rgSet=focusRgs();
    }
    const side=consByScpProvince(arSet, rgSet);
    const sideRows=(!arSet && !rgSet && selIn.size)?side.filter(r=>selIn.has(r.k)):side;
    fillSide("consSideBody","consSideFoot","consSideH","SCP所在省 · "+(sideRows.length||side.length)+" 个",sideRows.length?sideRows:side,consAmt,"cons");
  }

  const inOn=new Set();
  if(inGeo==="rg" && selIn.size){
    [...selIn].forEach(pv=>{ const rg=MAP.pvRg[pv]; if(rg) inOn.add(rg); });
  }
  if(inGeo==="pv") fillParent("inBody","inFoot", ag.IN, "in", ag.tot, selIn);
  else fillParent("inBody","inFoot", ag.INRG, "in", ag.tot, inOn);

  {
    const consList=mergeP(consP);
    const bySku=new Map(), byProd=new Map();
    consList.forEach(x=>{
      const sk=(x.prod||"")+"\t"+normSpec(x.spec);
      bySku.set(sk,(bySku.get(sk)||0)+x.amt);
      byProd.set(x.prod,(byProd.get(x.prod)||0)+x.amt);
    });
    fillProd("inPBody","inPFoot","inPH",labSet(selIn),mergeP(inP),inAmt,"in",openInP,"个",{bySku,byProd,tot:cg.tot});
  }
  fillSide("inSrcBody","inSrcFoot","inSrcH",labSet(selIn)+" · 来源 "+mergeSide(inSrc).length+" 个",mergeSide(inSrc),inAmt,"in");

  const outOn=new Set();
  if(outGeo==="rg" && selOut.size){
    [...selOut].forEach(a=>{ const rg=MAP.arRg[a]; if(rg) outOn.add(rg); });
  }
  if(outGeo==="ar") fillParent("outBody","outFoot", ag.OUT, "out", ag.tot, selOut);
  else fillParent("outBody","outFoot", ag.OUTRG, "out", ag.tot, outOn);
  fillProd("outPBody","outPFoot","outPH",labSet(selOut),mergeP(outP),outAmt,"out",openOutP);
  fillSide("outDstBody","outDstFoot","outDstH",labSet(selOut)+" · 去向 "+mergeSide(outDst).length+" 省",mergeSide(outDst),outAmt,"out");

  document.getElementById("kpis").innerHTML=`
    <div class="kpi cons"><div class="lab">消耗合计</div><div class="val">${fmt(cg.tot,0)}</div><div class="sub">K · Sell out · ${fmt(cg.n,0)} 件 · 当前切片</div></div>
    <div class="kpi"><div class="lab">${overview?"异地合计":"异地宇宙"}</div><div class="val">${fmt(ag.tot,0)}</div><div class="sub">K · 当前切片事实表 · ${fmt(ag.n,0)} 箱</div></div>
    <div class="kpi in"><div class="lab">流入到所选</div><div class="val">${fmt(overview?ag.tot:inAmt,0)}</div><div class="sub">${overview?"总览=全部异地":"查询省 "+labSet(selIn)+" · 箱 "+fmt(inRows.reduce((s,r)=>s+r.n,0),0)}</div></div>
    <div class="kpi out"><div class="lab">从所选流出</div><div class="val">${fmt(overview?ag.tot:outAmt,0)}</div><div class="sub">${overview?"总览=全部异地":"SCP "+labSet(selOut)+" · 箱 "+fmt(outRows.reduce((s,r)=>s+r.n,0),0)}</div></div>`;
  if(activeTab==="map") renderMap();
  if(activeTab==="insight") renderInsight();
  if(activeTab==="insightProd") renderInsightProd();
}
document.getElementById("consGeoBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  openConsP.clear(); pickCons(tr.dataset.k); drawAll();
};
document.getElementById("inBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  openInP.clear(); openConsP.clear();
  if(inGeo==="pv") pickPv(tr.dataset.k); else pickInRg(tr.dataset.k);
  drawAll();
};
document.getElementById("outBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  openOutP.clear();
  if(outGeo==="ar") pickAr(tr.dataset.k); else pickOutRg(tr.dataset.k);
  drawAll();
};
function bindProd(id,openSet){
  document.getElementById(id).onclick=e=>{
    if(prodMode!=="prod") return;
    const tr=e.target.closest("tr.pk"); if(!tr) return;
    const k=tr.dataset.k; if(openSet.has(k)) openSet.delete(k); else openSet.add(k);
    drawAll();
  };
}
bindProd("consPBody",openConsP);
bindProd("inPBody",openInP);
bindProd("outPBody",openOutP);
document.querySelectorAll(".seg[data-prod]").forEach(seg=>{
  seg.onclick=e=>{
    const b=e.target.closest("button"); if(!b||b.dataset.m===prodMode) return;
    prodMode=b.dataset.m; openInP.clear(); openOutP.clear(); openConsP.clear();
    document.querySelectorAll(".seg[data-prod] button").forEach(x=>x.classList.toggle("on",x.dataset.m===prodMode));
    drawAll();
  };
});
document.querySelectorAll(".seg[data-geo]").forEach(seg=>{
  seg.onclick=e=>{
    const b=e.target.closest("button"); if(!b) return;
    const which=seg.dataset.geo, g=b.dataset.g;
    if(which==="cons"){ if(g===consGeo) return; consGeo=g; selCons.clear(); }
    if(which==="in"){ if(g===inGeo) return; inGeo=g; }
    if(which==="out"){ if(g===outGeo) return; outGeo=g; }
    seg.querySelectorAll("button").forEach(x=>x.classList.toggle("on",x.dataset.g===g));
    drawAll();
  };
});
document.getElementById("btnCsv").onclick=()=>{
  const ag=aggregate(), cg=consAggregate();
  let out="类型,名称,金额K,数量\n";
  cg.AR.forEach(r=>out+=["消耗-地区",r.k,r.amt,r.n].join(",")+"\n");
  cg.RG.forEach(r=>out+=["消耗-大区",r.k,r.amt,r.n].join(",")+"\n");
  ag.IN.forEach(r=>out+=["流入-查询省",r.k,r.amt,r.n].join(",")+"\n");
  ag.OUT.forEach(r=>out+=["流出-SCP地区",r.k,r.amt,r.n].join(",")+"\n");
  const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+out],{type:"text/csv"}));a.download="异地流入流出总览_大区地区.csv";a.click();
};
function provinceMetrics(){
  // 按映射省份汇总：不受表内聚焦影响，只跟扫码切片(产品等)与消耗侧产品/规格
  const inn=new Map(), out=new Map(), cons=new Map();
  for(const r of R){
    if(!passEx(r,null)) continue;
    const pv=D.pv[r[0]], ar=D.ar[r[1]], amt=r[9];
    const i=inn.get(pv)||{k:pv,amt:0,n:0}; i.amt+=amt; i.n+=1; inn.set(pv,i);
    (MAP.arToPv[ar]||[]).forEach(p=>{
      const o=out.get(p)||{k:p,amt:0,n:0}; o.amt+=amt; o.n+=1; out.set(p,o);
    });
  }
  // 消耗按 Sell out SCP所在省（pv）实汇总
  for(const r of CR){
    if(!passConsEx(r,null)) continue;
    const pv=CD.pv[r[2]], amt=r[5], pcs=r[6];
    const o=cons.get(pv)||{k:pv,amt:0,n:0}; o.amt+=amt; o.n+=pcs; cons.set(pv,o);
  }
  const keys=new Set([...inn.keys(),...out.keys(),...cons.keys()]);
  const rows=[];
  keys.forEach(k=>{
    const i=inn.get(k)||{amt:0,n:0}, o=out.get(k)||{amt:0,n:0}, c=cons.get(k)||{amt:0,n:0};
    rows.push({k, inAmt:i.amt, inN:i.n, outAmt:o.amt, outN:o.n, consAmt:c.amt, consN:c.n, net:i.amt-o.amt, mapName:MAP_PROVINCES.has(k)?k:null});
  });
  return rows.sort((a,b)=>{
    const av=mapMetric==="out"?a.outAmt:mapMetric==="cons"?a.consAmt:mapMetric==="net"?a.net:a.inAmt;
    const bv=mapMetric==="out"?b.outAmt:mapMetric==="cons"?b.consAmt:mapMetric==="net"?b.net:b.inAmt;
    return bv-av;
  });
}
function metricOf(r){
  if(mapMetric==="out") return {amt:r.outAmt,n:r.outN,lab:"流出K"};
  if(mapMetric==="cons") return {amt:r.consAmt,n:r.consN,lab:"消耗K"};
  if(mapMetric==="net") return {amt:r.net,n:r.inN,lab:"净流入K"};
  return {amt:r.inAmt,n:r.inN,lab:"流入K"};
}
function ensureMapChart(){
  if(typeof echarts==="undefined"){
    document.getElementById("mapChart").innerHTML='<div style="padding:24px;color:#b00">未加载 echarts.min.js，请将该文件与本 HTML 放在同一目录后刷新。</div>';
    return null;
  }
  if(!mapChart){
    if(typeof CHINA_GEO!=="undefined") echarts.registerMap("china", CHINA_GEO);
    mapChart=echarts.init(document.getElementById("mapChart"));
    mapChart.on("click", params=>{
      if(!params||!params.name) return;
      const name=params.name;
      // 点地图省份 → 映射省份聚焦
      sel.mpv.clear(); sel.mpv.add(name);
      applyFocusFromSlicer("mpv");
      drawAll();
    });
    window.addEventListener("resize",()=>{ if(mapChart) mapChart.resize(); });
  }
  return mapChart;
}
function renderMap(){
  const rows=provinceMetrics();
  const chart=ensureMapChart();
  const titleMap={in:"流入",out:"流出",cons:"消耗",net:"净流入"};
  document.getElementById("mapTitle").textContent="映射省份 · "+titleMap[mapMetric];
  document.getElementById("mapRankAmt").textContent=metricOf(rows[0]||{inAmt:0,inN:0}).lab;
  document.getElementById("mapRankH").textContent=titleMap[mapMetric]+"排名";
  const data=rows.filter(r=>r.mapName).map(r=>{
    const m=metricOf(r);
    return {name:r.mapName, value:Math.round(m.amt*10)/10, n:m.n, inAmt:r.inAmt, outAmt:r.outAmt, consAmt:r.consAmt, net:r.net};
  });
  const vals=data.map(d=>d.value);
  const vmin=mapMetric==="net"?Math.min(0,...vals):0;
  const vmax=Math.max(1e-6,...vals.map(Math.abs), ...(mapMetric==="net"?[]:vals));
  const selected={};
  [...selIn].forEach(pv=>{ if(MAP_PROVINCES.has(pv)) selected[pv]=true; });
  if(chart){
    const colors=mapMetric==="cons"?["#F3F8F0","#88D028","#2A6030"]
      :mapMetric==="out"?["#E8F3FA","#00B8F8","#0F394F"]
      :mapMetric==="net"?["#4A90A4","#F5FAFC","#F82A5C"]
      :["#FCE8EF","#F82A5C","#D00A48"];
    chart.setOption({
      tooltip:{
        trigger:"item",
        formatter:p=>{
          if(!p||p.data==null) return p.name||"";
          const d=p.data;
          return `${d.name}<br/>流入 ${fmt(d.inAmt,1)} K<br/>流出 ${fmt(d.outAmt,1)} K<br/>消耗 ${fmt(d.consAmt,1)} K<br/>净流入 ${fmt(d.net,1)} K`;
        }
      },
      visualMap:{
        min:mapMetric==="net"?-vmax:vmin,
        max:vmax,
        left:16, bottom:24,
        text:["高","低"],
        calculable:true,
        inRange:{color:colors}
      },
      series:[{
        type:"map", map:"china", roam:true,
        selectedMode:"multiple",
        data,
        nameProperty:"name",
        itemStyle:{areaColor:"#EEF5F9", borderColor:"#9BB8C9"},
        emphasis:{label:{show:true}, itemStyle:{areaColor:"#FFD666"}},
        select:{itemStyle:{areaColor:"#0091DA", borderWidth:1}}
      }]
    }, true);
    // 同步选中态
    chart.dispatchAction({type:"mapUnSelect", seriesIndex:0});
    Object.keys(selected).forEach(name=>chart.dispatchAction({type:"mapSelect", seriesIndex:0, name}));
  }
  const m=mx(rows.length?rows.map(r=>({amt:Math.abs(metricOf(r).amt)})):[{amt:1}]);
  const onSet=new Set(selIn);
  document.getElementById("mapRankBody").innerHTML=rows.map((r,i)=>{
    const mm=metricOf(r);
    const cls=mapMetric==="cons"?"cons":mapMetric==="out"?"out":"in";
    return `<tr class="par${onSet.has(r.k)?" on":""}" data-k="${esc(r.k)}"><td class="seq">${i+1}</td>
      <td class="nm">${esc(r.k)}${r.mapName?"":' <span class="share">不上图</span>'}</td>
      ${amtCell(mm.amt,m,cls)}
      <td class="num">${fmt(mm.n,0)}</td></tr>`;
  }).join("");
  const sumA=rows.reduce((s,r)=>s+metricOf(r).amt,0), sumN=rows.reduce((s,r)=>s+metricOf(r).n,0);
  document.getElementById("mapRankFoot").innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">${fmt(sumN,0)}</td></tr>`;
}
document.getElementById("mapRankBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  const k=tr.dataset.k;
  if(sel.mpv.size===1&&sel.mpv.has(k)){ sel.mpv.clear(); applyFocusFromSlicer("mpv"); }
  else { sel.mpv.clear(); sel.mpv.add(k); applyFocusFromSlicer("mpv"); }
  drawAll();
};
document.getElementById("mapMetric").onclick=e=>{
  const b=e.target.closest("button"); if(!b||b.dataset.mm===mapMetric) return;
  mapMetric=b.dataset.mm;
  document.querySelectorAll("#mapMetric button").forEach(x=>x.classList.toggle("on",x.dataset.mm===mapMetric));
  renderMap();
};
function buildInsightRows(){
  const base=provinceMetrics().filter(r=>!String(r.k).includes("马圈")&&r.k!=="(未映射)");
  const byIn=[...base].sort((a,b)=>b.inAmt-a.inAmt);
  const byCons=[...base].sort((a,b)=>b.consAmt-a.consAmt);
  const inRank=new Map(byIn.map((r,i)=>[r.k,i+1]));
  const consRank=new Map(byCons.map((r,i)=>[r.k,i+1]));
  const ratios=base.filter(r=>r.inAmt>=500&&r.consAmt>10).map(r=>r.inAmt/r.consAmt).sort((a,b)=>a-b);
  const med=ratios.length?ratios[Math.floor(ratios.length/2)]:0.05;
  const thr=Math.max(med*2, 0.08);
  const hit=new Map(); // pv -> {reasons, ...}
  base.forEach(r=>{
    const ratio=r.consAmt>10?r.inAmt/r.consAmt:null;
    const ir=inRank.get(r.k), cr=consRank.get(r.k);
    const reasons=[];
    if(r.inAmt>=1000 && ratio!=null && ratio>=thr) reasons.push("流入/消耗比偏高");
    if(ir<=15 && (cr-ir)>=8) reasons.push("流入排名远高于消耗");
    if(r.inAmt>=500 && r.consAmt<=10) reasons.push("有流入但映射消耗≈0");
    if(!reasons.length) return;
    hit.set(r.k,{...r, ratio, ir, cr, reasons, score:(ratio||0)*Math.log10(Math.max(r.inAmt,10))});
  });
  return {rows:[...hit.values()].sort((a,b)=>b.score-a.score), thr, med};
}
function renderInsight(){
  const {rows, thr, med}=buildInsightRows();
  const body=document.getElementById("insightBody");
  if(!rows.length){
    body.innerHTML=`<tr><td colspan="8" style="padding:16px;color:#65758B">当前切片下未发现「流入偏高/消耗相对不多」的省份（阈值 ${pct(thr)}，中位 ${pct(med)}）。</td></tr>`;
    return;
  }
  body.innerHTML=rows.map((r,i)=>`<tr class="par${selIn.has(r.k)?" on":""}" data-k="${esc(r.k)}">
    <td class="seq">${i+1}</td>
    <td class="nm">${esc(r.k)}</td>
    <td class="num">${fmt(r.inAmt,1)}</td>
    <td class="num">${fmt(r.consAmt,1)}</td>
    <td class="num">${r.ratio==null?"—":r.ratio.toFixed(2)}</td>
    <td class="num">${r.ir}</td>
    <td class="num">${r.cr}</td>
    <td class="nm" style="white-space:normal">${esc(r.reasons.join("；"))}</td>
  </tr>`).join("");
}
document.getElementById("insightBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  const k=tr.dataset.k;
  if(sel.mpv.size===1&&sel.mpv.has(k)){ sel.mpv.clear(); applyFocusFromSlicer("mpv"); }
  else { sel.mpv.clear(); sel.mpv.add(k); applyFocusFromSlicer("mpv"); }
  drawAll();
};
function provinceProductMetrics(){
  const inn=new Map(); // pv\tprod -> {pv,prod,amt,n}
  for(const r of R){
    if(!passEx(r,null)) continue;
    const pv=D.pv[r[0]], prod=D.p[r[3]], amt=r[9];
    if(String(pv).includes("马圈")) continue;
    const k=pv+"\t"+prod;
    const o=inn.get(k)||{pv,prod,amt:0,n:0}; o.amt+=amt; o.n+=1; inn.set(k,o);
  }
  const cons=new Map(); // pv\tprod
  for(const r of CR){
    const pv=CD.pv[r[2]], prod=CD.p[r[3]], spec=CD.s[r[4]], amt=r[5], pcs=r[6];
    if(String(pv).includes("马圈")) continue;
    if(!passConsEx(r,null)) continue;
    const k=pv+"\t"+prod;
    const o=cons.get(k)||{pv,prod,amt:0,n:0}; o.amt+=amt; o.n+=pcs; cons.set(k,o);
  }
  const keys=new Set([...inn.keys(),...cons.keys()]);
  const rows=[];
  keys.forEach(k=>{
    const i=inn.get(k)||{pv:k.split("\t")[0],prod:k.split("\t")[1],amt:0,n:0};
    const c=cons.get(k)||{amt:0,n:0};
    rows.push({pv:i.pv,prod:i.prod,inAmt:i.amt,inN:i.n,consAmt:c.amt,consN:c.n,ratio:c.amt>5?i.amt/c.amt:null});
  });
  return rows;
}
function renderInsightProd(){
  const all=provinceProductMetrics().filter(r=>r.inAmt>=200);
  const ratios=all.filter(r=>r.ratio!=null&&r.inAmt>=300).map(r=>r.ratio).sort((a,b)=>a-b);
  const med=ratios.length?ratios[Math.floor(ratios.length/2)]:0.2;
  const thr=Math.max(med*2, 0.35);
  const hit=all.filter(r=>{
    if(r.inAmt<300) return false;
    if(r.ratio!=null && r.ratio>=thr) return true;
    if(r.inAmt>=800 && r.ratio!=null && r.ratio>=0.35) return true;
    if(r.inAmt>=500 && (r.consAmt<=5)) return true;
    return false;
  }).map(r=>{
    const reasons=[];
    if(r.ratio!=null && r.ratio>=thr) reasons.push("流入/消耗比偏高");
    if(r.inAmt>=800 && r.ratio!=null && r.ratio>=0.35) reasons.push("大体量且比较高");
    if(r.inAmt>=500 && r.consAmt<=5) reasons.push("有流入映射消耗≈0");
    return {...r, reasons:[...new Set(reasons)], score:(r.ratio||0)*Math.log10(Math.max(r.inAmt,10))};
  }).sort((a,b)=>b.score-a.score);
  document.getElementById("insightProdCap").textContent=`阈值≥${thr.toFixed(2)}（中位 ${med.toFixed(2)}）· ${hit.length} 条`;
  const body=document.getElementById("insightProdBody");
  if(!hit.length){
    body.innerHTML=`<tr><td colspan="8" style="padding:16px;color:#65758B">当前切片下未发现省×产品异常组合。</td></tr>`;
    return;
  }
  body.innerHTML=hit.map((r,i)=>{
    const on=selIn.has(r.pv)&&(sel.p.size===1&&sel.p.has(r.prod));
    return `<tr class="par${on?" on":""}" data-pv="${esc(r.pv)}" data-prod="${esc(r.prod)}">
      <td class="seq">${i+1}</td>
      <td class="nm">${esc(r.pv)}</td>
      <td class="nm">${esc(r.prod)}</td>
      <td class="num">${fmt(r.inAmt,1)}</td>
      <td class="num">${fmt(r.consAmt,1)}</td>
      <td class="num">${r.ratio==null?"—":r.ratio.toFixed(2)}</td>
      <td class="num">${fmt(r.inN,0)}</td>
      <td class="nm" style="white-space:normal">${esc(r.reasons.join("；"))}</td>
    </tr>`;
  }).join("");
}
document.getElementById("insightProdBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  const pv=tr.dataset.pv, prod=tr.dataset.prod;
  const same=sel.mpv.size===1&&sel.mpv.has(pv)&&sel.p.size===1&&sel.p.has(prod);
  if(same){
    sel.mpv.clear(); sel.p.clear(); applyFocusFromSlicer("mpv");
  } else {
    sel.mpv.clear(); sel.mpv.add(pv); applyFocusFromSlicer("mpv");
    sel.p.clear(); sel.p.add(prod);
  }
  drawAll();
};
document.getElementById("tabs").onclick=e=>{
  const b=e.target.closest("button[data-tab]"); if(!b) return;
  activeTab=b.dataset.tab;
  document.querySelectorAll("#tabs button").forEach(x=>x.classList.toggle("on",x.dataset.tab===activeTab));
  document.getElementById("pane-overview").classList.toggle("on", activeTab==="overview");
  document.getElementById("pane-map").classList.toggle("on", activeTab==="map");
  document.getElementById("pane-insight").classList.toggle("on", activeTab==="insight");
  document.getElementById("pane-insightProd").classList.toggle("on", activeTab==="insightProd");
  if(activeTab==="map"){
    renderMap();
    setTimeout(()=>{ if(mapChart) mapChart.resize(); }, 30);
  }
  if(activeTab==="insight") renderInsight();
  if(activeTab==="insightProd") renderInsightProd();
};
document.querySelector(".grid-years").addEventListener("click", e=>{
  const th=e.target.closest("th.sk"); if(!th) return;
  const k=th.dataset.sk;
  if(yearSort.k===k) yearSort.dir*=-1;
  else { yearSort.k=k; yearSort.dir=k==="k"?1:-1; }
  refillYearTables();
});
document.getElementById("yearMergeSeg").onclick=e=>{
  const b=e.target.closest("button[data-m]"); if(!b) return;
  const on=b.dataset.m==="1";
  if(on===yearMerge) return;
  yearMerge=on;
  refillYearTables();
};
document.getElementById("yearGrainSeg").onclick=e=>{
  const b=e.target.closest("button[data-g]"); if(!b) return;
  if(b.dataset.g===yearGrain) return;
  yearGrain=b.dataset.g;
  refillYearTables();
};
document.getElementById("yearSkuSeg").onclick=e=>{
  const b=e.target.closest("button[data-sm]"); if(!b) return;
  if(b.dataset.sm===yearSkuMode) return;
  yearSkuMode=b.dataset.sm;
  refillYearTables();
};
DIMS.forEach(bindDd);
drawAll();
"""


def main() -> None:
    sr.log("1/3 scan")
    scan = fo.load_scan()
    by_mat, rgmap, by_ps_rec = scan["_maps"]
    ok = abs(scan["tot"] - BASELINE_REM) < 0.6
    sr.log(f"CHECK 按件异地 {scan['tot']:.1f} 基线 {BASELINE_REM}  {'通过' if ok else '不一致'}")
    sr.log_pn_other_specs()
    sr.log("山东→" + ",".join(scan["map"]["pvToAr"].get("山东", [])))

    sr.log("2/3 cons + 24/25")
    cons, cons_amt, cons_n = load_cons_geo(by_mat, rgmap, by_ps_rec)
    y24s = load_hist_geo(sr.SCAN24_XLSX, "2022", "2024", by_ps_rec)
    y25s = load_hist_geo(sr.SCAN25_XLSX, "2023", "2025", by_ps_rec)
    y24c, y24ca, y24cn = encode_cons_file(SO24_XLSX, "2024", by_mat, rgmap, by_ps_rec)
    y25c, y25ca, y25cn = encode_cons_file(sr.SO25_XLSX, "2025", by_mat, rgmap, by_ps_rec)
    m = enrich_map(scan["map"])
    fill_ar_rg_from_cons(m, cons)
    fd, fr = scan["fact"]["dict"], scan["fact"]["rows"]
    for row in fr:
        ar, rg = fd["ar"][row[1]], fd["rg"][row[2]]
        if ar and ar not in m["arRg"]:
            m["arRg"][ar] = rg
    for pv, ars in list(m["pvToAr"].items()):
        rgs = [m["arRg"][a] for a in ars if a in m["arRg"]]
        if rgs:
            m["pvRg"][pv] = rgs[0]
    m["meOf"] = build_me_of(
        by_ps_rec, scan["fact"], cons, y24s["fact"], y24c, y25s["fact"], y25c,
    )
    m["pnOf"] = sr.pn_map_from_encoded(
        scan["fact"], cons, y24s["fact"], y24c, y25s["fact"], y25c,
    )

    data = {
        "tot": scan["tot"],
        "n": scan["n"],
        "consAmt": round(cons_amt, 4),
        "consN": round(cons_n, 4),
        "fact": scan["fact"],
        "cons": cons,
        "map": m,
        "y24": {
            "tot": y24s["tot"], "n": y24s["n"],
            "consAmt": round(y24ca, 4), "consN": round(y24cn, 4),
            "fact": y24s["fact"], "cons": y24c,
        },
        "y25": {
            "tot": y25s["tot"], "n": y25s["n"],
            "consAmt": round(y25ca, 4), "consN": round(y25cn, 4),
            "fact": y25s["fact"], "cons": y25c,
        },
        "meta": {
            "period": f"{YEAR}YTD{MONTH_LO}-{MONTH_HI}",
            "consSource": "Sell out 26/25/24 · 扫码 26库+24/25 Excel",
        },
    }
    sr.log("3/3 write html")
    china_geo = load_china_geo()
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    html = (
        HTML_HEAD
        + "const CHINA_GEO="
        + china_geo
        + ";\nconst DATA="
        + payload
        + ";\n"
        + JS
        + "\n</script>\n</body>\n</html>\n"
    )
    OUT_HTML.write_text(html, encoding="utf-8")
    echarts = ROOT / "echarts.min.js"
    sr.log(f"wrote {OUT_HTML} ({OUT_HTML.stat().st_size/1e6:.2f} MB)")
    sr.log(f"echarts={echarts.exists()} china.json={CHINA_JSON.exists()} consAmt={cons_amt:.1f}")


if __name__ == "__main__":
    main()
