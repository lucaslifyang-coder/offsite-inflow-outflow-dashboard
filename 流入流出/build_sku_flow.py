# -*- coding: utf-8 -*-
"""异地产品规格流入流出：顶部三年产品规格对比（2024/2025全年、2026的1–11），
下方仍是 2026 点选看查询省流入 / SCP 地区流出。无地理联动，无消耗。
出库年：2026 踢 2024，2025 踢 2023，2024 踢 2022。"""
from __future__ import annotations

import sqlite3
import sys
import time
from collections import defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
import build_bottle_dashboard as sr

OUT = HERE / "异地产品规格流入流出_2026YTD1-11.html"
BASELINE_REM = 108264.2


def _encode(records, keys, nums):
    dicts = {k: [] for k in keys}
    idx = {k: {} for k in keys}

    def add(k, v):
        d = idx[k]
        if v not in d:
            d[v] = len(dicts[k])
            dicts[k].append(v)
        return d[v]

    rows = []
    for rec in records:
        rows.append([add(k, rec[k]) for k in keys] + [rec[n] for n in nums])
    return {"dict": dicts, "rows": rows}


NEED_HIST = ["SCP出货年", "本地or异地", "条码", "箱码", "查询日期", "产品名", "产品规格", "SCP大区"]


def me_of(by_ps_rec, prod, spec):
    """ME 只按产品+规格，不用物料号。空= (空)。同规格多行时跟 pick_ps：第一行总价>0。"""
    rec = sr.pick_ps(by_ps_rec, prod, spec, None)
    me = rec.get("me") if rec else ""
    if not me or me == sr.EMPTY:
        return sr.EMPTY
    return me


def _ot_s(v):
    s = sr.nz(v, "")
    if s.endswith(".0"):
        s = s[:-2]
    return s


def load_hist_year(path, kick_ot, label, by_ps_rec):
    """全年异地按件。踢出库年 kick_ot。金额=Mapping 整箱价/1000。"""
    empty = {"tot": 0.0, "n": 0, "fact": _encode([], ["p", "s", "me"], ["amt", "n"])}
    if not path.exists():
        sr.log(f"未找到 {label} 扫码 Excel：{path}")
        return empty
    wb = sr.xlsx_ro(path)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(it)]
    ix = {h: i for i, h in enumerate(header)}
    miss = [c for c in NEED_HIST if c not in ix]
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
    mec = {}
    agg = defaultdict(lambda: [0.0, 0, sr.EMPTY])
    tot = 0.0
    for _dt, row in best.values():
        prod, spec = sr.nz(row[ix["产品名"]]), sr.nz(row[ix["产品规格"]])
        rg = sr.nz(row[ix["SCP大区"]])
        k = (prod, spec, rg)
        if k not in cache:
            rec = sr.pick_ps(by_ps_rec, prod, spec, rg)
            cache[k] = (rec["price"] / 1000.0) if rec and rec["price"] else 0.0
        amt = cache[k]
        tot += amt
        ps = (prod, spec)
        if ps not in mec:
            mec[ps] = me_of(by_ps_rec, prod, spec)
        a = agg[ps]
        a[0] += amt
        a[1] += 1
        a[2] = mec[ps]
    recs = [{"p": p, "s": s, "me": me, "amt": round(a, 4), "n": n} for (p, s), (a, n, me) in agg.items()]
    sr.log(f"{label} 异地按件 {len(best):,} 箱 tot {tot:.1f} sku {len(recs)}  踢{kick_ot} {kicked:,}行 / 读{raw_n:,}行")
    return {"tot": round(tot, 4), "n": len(best), "fact": _encode(recs, ["p", "s", "me"], ["amt", "n"])}


def load():
    by_mat, ps_qty, by_ps_rec, rgmap = sr.load_mapping()
    cache = {}

    def price_of(mat, prod, spec, rg):
        k = (mat, prod, spec, rg)
        if k not in cache:
            rec = sr.pick_map(by_mat.get(mat, []), rg) if mat else None
            if rec is None:
                rec = sr.pick_ps(by_ps_rec, prod, spec, rg)
            price = rec["price"] if rec else 0.0
            cache[k] = (price / 1000.0) if price else 0.0
        return cache[k]

    con = sqlite3.connect(f"file:{sr.DB.as_posix()}?mode=ro", uri=True)
    con.execute("PRAGMA temp_store=MEMORY")
    sql = """
    SELECT 箱码, 物料号, 产品名, 产品规格, SCP大区, SCP地区, SCP省, 查询省,
           报备情况, 微信ID情况, 是否上一年已出现, SCP出货年
    FROM (
      SELECT 箱码, 物料号, 产品名, 产品规格, SCP大区, SCP地区, SCP省, 查询省,
             报备情况, 微信ID情况, 是否上一年已出现, SCP出货年,
             ROW_NUMBER() OVER (PARTITION BY 箱码 ORDER BY 查询日期, id) rn
      FROM data_analysis
      WHERE 月份_分析>='2026-01' AND 月份_分析<='2026-11'
        AND IFNULL(SCP出货年,'')<>'2024'
        AND 本地or异地='异地'
        AND 箱码 IS NOT NULL AND TRIM(TRIM(箱码), '''')<>''
        AND 条码 IS NOT NULL AND TRIM(条码)<>''
    ) WHERE rn=1
    """
    facts = []
    tot = 0.0
    n = 0
    mec = {}
    sr.log("SQL 异地按箱首扫")
    for box, mat, prod, spec, rg, ar, sp, pv, ba, wx, py, ot in con.execute(sql):
        if not sr.box_ok(box):
            continue
        n += 1
        mat, prod, spec = sr.mat_key(mat), sr.nz(prod), sr.nz(spec)
        rg, ar, pv = sr.nz(rg), sr.nz(ar), sr.nz(pv)
        amt = price_of(mat, prod, spec, rg)
        tot += amt
        ba = "有" if ba else "无"
        wx = "异常" if wx == "微信ID异常" else "正常"
        py = sr.py_norm(py)
        ot = sr.ot_norm(ot)
        ps = (prod, spec)
        if ps not in mec:
            mec[ps] = me_of(by_ps_rec, prod, spec)
        facts.append({
            "pv": pv, "ar": ar, "rg": rg, "p": prod, "s": spec,
            "ba": ba, "wx": wx, "py": py, "ot": ot, "me": mec[ps], "amt": round(amt, 4),
        })
    con.close()
    fact = _encode(facts, ["pv", "ar", "rg", "p", "s", "ba", "wx", "py", "ot", "me"], ["amt"])
    sr.log("1b/2 2024+2025")
    y24 = load_hist_year(sr.SCAN24_XLSX, "2022", "2024", by_ps_rec)
    y25 = load_hist_year(sr.SCAN25_XLSX, "2023", "2025", by_ps_rec)
    return {
        "tot": round(tot, 4), "n": n, "fact": fact,
        "y24": y24["fact"], "tot24": y24["tot"], "n24": y24["n"],
        "y25": y25["fact"], "tot25": y25["tot"], "n25": y25["n"],
        "pnMap": sr.pn_map_from_encoded(fact, y24["fact"], y25["fact"]),
    }


CSS = """
:root{
  --bayer-fuchsia:#F82A5C;--bayer-raspberry:#D00A48;--bayer-mid-purple:#5E4A60;
  --bayer-dark-purple:#3C3040;--bayer-bright-green:#88D028;--bayer-green:#66B512;
  --bayer-mid-green:#2A6030;--bayer-dark-green:#004020;--bayer-bright-blue:#00B8F8;
  --bayer-blue:#0091DA;--bayer-mid-blue:#00667A;--bayer-dark-blue:#0F394F;
  --bg:#EEF5F9;--ink:var(--bayer-dark-blue);--muted:#5A6A7A;--line:#C5D8E4;--panel:#fff;
  --in:var(--bayer-fuchsia);--out:var(--bayer-blue);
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
.slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(8,minmax(0,1fr));gap:8px 10px}
@media(max-width:900px){.slicer-body{grid-template-columns:repeat(3,minmax(0,1fr))}}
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
.block{display:grid;gap:8px}
.block-h{font-size:14px;font-weight:700;padding:2px 2px 0;display:flex;justify-content:space-between;align-items:baseline;gap:8px}
.block-h .cap{font-weight:400;color:var(--muted);font-size:11px}
.block-h.cmp-h{display:flex;align-items:center;gap:12px}
.block-h.cmp-h .cap{flex:1;min-width:0}
.block-h.cmp-h .cmp-tools{display:flex;align-items:center;gap:8px;flex-shrink:0}
.grid3{display:grid;grid-template-columns:1.25fr 1fr 1fr;gap:8px;align-items:stretch}
@media(max-width:1200px){.grid3{grid-template-columns:1fr}}
.kpis.years{grid-template-columns:repeat(3,minmax(0,1fr))}
.kpis.years .kpi{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}
.kpis.years .kpi .main{min-width:0}
.kpi.y24{border-top-color:#7A8A9A}.kpi.y24 .val{color:var(--bayer-dark-blue)}
.kpi.y25{border-top-color:var(--bayer-green)}.kpi.y25 .val{color:var(--bayer-mid-green)}
.kpi .low{font-size:10px;color:var(--muted);line-height:1.55;font-weight:400}
.kpis.years .kpi .low{margin:2px 0 0;flex:0 0 auto;padding-left:12px;border-left:1px solid var(--line);white-space:nowrap}
.cut-in{display:inline-flex;align-items:center;gap:4px;font-size:11px;font-weight:400;color:var(--muted)}
.cut-in input{width:48px;border:1px solid var(--line);border-radius:4px;padding:2px 6px;font-size:12px;text-align:right}
.tbl-wrap.cmp{height:300px}
.xt .bar.y24{background:#7A8A9A}
.xt .bar.y25{background:var(--bayer-green)}
.panel.y24 .panel-h{background:linear-gradient(90deg,#EEF2F5,#F3F8F0)}
.grid-cmp{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;align-items:stretch}
@media(max-width:1200px){.grid-cmp{grid-template-columns:1fr}}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:4px;overflow:hidden;min-width:0;display:flex;flex-direction:column}
.panel-h{background:linear-gradient(90deg,#E8F6FC,#F3F8F0);border-bottom:1px solid var(--line);padding:7px 10px;font-size:12px;font-weight:700;display:flex;justify-content:space-between;align-items:center;gap:8px;min-height:36px;flex-shrink:0}
.panel.out .panel-h{background:linear-gradient(90deg,#E8F3FA,#F3F8F0)}
.panel.in .panel-h{background:linear-gradient(90deg,#FDECF1,#F3F8F0)}
.panel-h .cap{font-weight:400;color:var(--muted);font-size:11px}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:4px;overflow:hidden;flex-shrink:0}
.seg button{border:0;background:#fff;padding:2px 8px;font-size:11px;cursor:pointer;color:#345}
.seg button.on{background:var(--bayer-blue);color:#fff}
.xt tr.pk td{background:#F3F8FC;font-weight:700}
.xt tr.pk.on td{background:#DCEFF8}
.xt tbody tr.pk{cursor:pointer}
.xt tbody tr.pk:hover td{background:#E8F3FA}
.xt tr.psk td{background:#F7FBFD;font-size:11px;font-weight:400}
.xt tr.psk td.nm{padding-left:16px;color:var(--bayer-mid-blue)}
.xt tbody tr.psk{cursor:pointer}
.xt tbody tr.psk:hover td{background:#E8F3FA}
.xt tbody tr.psk.on td{background:#DCEFF8;font-weight:600}
.tbl-wrap{height:420px;overflow-x:hidden;overflow-y:auto;scrollbar-gutter:stable}
table.xt{width:100%;border-collapse:separate;border-spacing:0;font-size:12px;table-layout:fixed}
.xt th,.xt td{border-bottom:1px solid #E4EEF4;padding:6px 8px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;height:28px;box-sizing:border-box}
.xt thead th{position:sticky;top:0;background:#D9EEF8;z-index:2;font-weight:700;font-size:11px}
.xt tfoot td{position:sticky;bottom:0;z-index:2;font-weight:700;background:#F5FAFC;border-top:1px solid var(--line)}
.xt .num{text-align:right;font-variant-numeric:tabular-nums}
.xt .seq{color:var(--muted);width:32px;text-align:center}
.xt tbody tr.par{cursor:pointer}
.xt tbody tr.par:hover td{background:#F3F8F0}
.xt tbody tr.par.on td{background:#DCEFF8}
.xt tbody tr.cut80 td{border-bottom:2.5px solid var(--bayer-raspberry)}
.xt tbody tr.tri td{background:#FDECF1}
.xt tbody tr.tri:hover td{background:#F8D4DE}
.xt tbody tr.pk.tri td{background:#FDECF1}
.xt tbody tr.pk.tri:hover td{background:#F8D4DE}
.xt tbody tr.par.tri.on td,.xt tbody tr.pk.tri.on td,.xt tbody tr.psk.tri.on td{background:#F5C6D0}
.xt .nm{overflow:hidden;text-overflow:ellipsis}
.xt td.amt,.xt th.amt{overflow:hidden}
.xt .amt-in{display:flex;align-items:center;gap:8px;width:100%;min-width:0}
.xt .track{flex:1;min-width:16px;height:8px;background:#E8EEF2;border-radius:1px;overflow:hidden}
.xt .track .bar{display:block;height:100%;margin:0;border-radius:0}
.xt .av{width:58px;flex-shrink:0;text-align:left;font-variant-numeric:tabular-nums}
.xt .exp{display:inline-block;width:18px;padding:0 2px;color:var(--bayer-blue);font-size:11px;margin-right:2px;cursor:pointer;user-select:none}
.xt .bar.in{background:var(--in)}.xt .bar.out{background:var(--out)}.xt .bar.sku{background:var(--bayer-bright-blue)}
.share{color:var(--muted);font-size:11px}
.note{font-size:11px;color:var(--muted);line-height:1.55;padding:8px 12px;background:#F5FAFC;border:1px solid var(--line);border-radius:4px}
.note strong{color:var(--ink)}
.foot{text-align:center;color:var(--muted);font-size:10px;padding:6px 0 14px}
.btn{border:1px solid var(--line);background:#fff;border-radius:4px;padding:4px 12px;font-size:11px;cursor:pointer;color:#345}
.btn:hover{border-color:var(--bayer-blue);color:var(--bayer-blue)}
"""

APP = r"""
const F=DATA.fact, D=F.dict, R=F.rows;
const Y=DATA.y25, YD=Y.dict, YR=Y.rows||[];
const Y24=DATA.y24||{dict:{p:[],s:[],me:[]},rows:[]}, Y24D=Y24.dict, Y24R=Y24.rows||[];
const HIST=[{D:Y24D,R:Y24R},{D:YD,R:YR}];
const DIMS=["py","wx","ba","ot","me","pn","p","s"], DIX={py:7,wx:6,ba:5,ot:8,me:9,p:3,s:4};
const AMT=10;
const ORDER={py:["是","否","(空)"],wx:["异常","正常"],ba:["有","无"],ot:["2026","2025","未扫码"],pn:["甲类","乙类","其他"]};
const sel={py:new Set(["否"]),wx:new Set(["正常"]),ba:new Set(["无"]),ot:new Set(),me:new Set(),pn:new Set(),p:new Set(),s:new Set()};
function pnOf(p,s){return (DATA.pnMap||{})[p+"\t"+s]||"其他";}
const openP=new Set(), openCmp=new Set();
let prodMode="sku", cmpMode="sku";
let selKind="", selProd="", selSpec="";
let cutPct=0.8;
function clearSel(){ selKind=""; selProd=""; selSpec=""; }
function passPS(p,s,me){
  if(sel.p.size&&!sel.p.has(p)) return false;
  if(sel.s.size&&!sel.s.has(s)) return false;
  if(sel.me.size&&!sel.me.has(me)) return false;
  if(sel.pn.size&&!sel.pn.has(pnOf(p,s))) return false;
  return true;
}
function cutAt(rows, tot, thr){
  const t=(thr==null||!(thr>0))?0.8:thr;
  if(!tot||!rows.length) return -1;
  let c=0;
  for(let i=0;i<rows.length;i++){ c+=rows[i].amt; if(c/tot>=t) return i; }
  return -1;
}
function skuKey(r){return (r.prod||"")+"\t"+(r.spec||"");}
function coreSet(data, byProd){
  const set=new Set();
  if(!data||!data.n) return set;
  const rows=byProd?(data.PRODS||[]):(data.SKUS||[]);
  const cut=cutAt(rows, data.tot, 0.8);
  rows.forEach((r,i)=>{ if(i<=cut) set.add(byProd?(r.k||r.prod):skuKey(r)); });
  return set;
}
function triCore(cmp, byProd){
  const a=coreSet(cmp.y24, byProd), b=coreSet(cmp.y25, byProd), c=coreSet(cmp.y26, byProd);
  const out=new Set();
  for(const k of a){ if(b.has(k)&&c.has(k)) out.add(k); }
  return out;
}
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
  for(const d of DIMS){
    if(d===ex)continue;
    const set=sel[d]; if(!set.size) continue;
    const v=d==="pn"?pnOf(D.p[r[3]],D.s[r[4]]):D[d][r[DIX[d]]];
    if(!set.has(v)) return false;
  }
  return true;
}
function optionsFor(dim){
  const map=new Map();
  if(dim==="pn"){
    for(const r of R){
      if(!passEx(r,dim)) continue;
      const v=pnOf(D.p[r[3]],D.s[r[4]]);
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[AMT]; c.n++; map.set(v,c);
    }
  } else if(DIX[dim]!=null){
    const ix=DIX[dim];
    for(const r of R){
      if(!passEx(r,dim)) continue;
      const v=D[dim][r[ix]];
      const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[AMT]; c.n++; map.set(v,c);
    }
  }
  if(dim==="p"||dim==="s"||dim==="me"||dim==="pn"){
    for(const h of HIST){
      for(const r of h.R){
        const p=h.D.p[r[0]], s=h.D.s[r[1]], me=h.D.me[r[2]], amt=r[3], nn=r[4];
        if(dim!=="p" && sel.p.size && !sel.p.has(p)) continue;
        if(dim!=="s" && sel.s.size && !sel.s.has(s)) continue;
        if(dim!=="me" && sel.me.size && !sel.me.has(me)) continue;
        if(dim!=="pn" && sel.pn.size && !sel.pn.has(pnOf(p,s))) continue;
        const v=dim==="p"?p:dim==="s"?s:dim==="me"?me:pnOf(p,s);
        const c=map.get(v)||{v,amt:0,n:0}; c.amt+=amt; c.n+=nn; map.set(v,c);
      }
    }
  }
  let arr=[...map.values()];
  const ord=ORDER[dim];
  if(ord) arr.sort((a,b)=>(ord.indexOf(a.v)<0?99:ord.indexOf(a.v))-(ord.indexOf(b.v)<0?99:ord.indexOf(b.v)));
  else arr.sort((a,b)=>b.amt-a.amt);
  return arr;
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
    drawAll();
  });
  dd.querySelector(".dd-list").addEventListener("click",e=>{
    const name=e.target.closest(".dd-name"); if(!name) return;
    e.preventDefault(); e.stopPropagation();
    const v=name.parentElement.dataset.v;
    sel[dim].clear(); sel[dim].add(v); drawAll();
  });
}
document.addEventListener("click",()=>document.querySelectorAll(".dd.open").forEach(x=>x.classList.remove("open")));
document.querySelectorAll(".sl-field").forEach(f=>{
  const dim=f.dataset.dim;
  f.querySelector('[data-act="all"]').onclick=()=>{sel[dim].clear();drawAll();};
  f.querySelector('[data-act="clear"]').onclick=()=>{sel[dim].clear(); sel[dim].add("__none__"); drawAll();};
});
document.getElementById("btnReset").onclick=()=>{DIMS.forEach(d=>sel[d].clear()); sel.py.add("否"); sel.wx.add("正常"); sel.ba.add("无"); drawAll();};
function toList(map){return [...map.values()].sort((a,b)=>b.amt-a.amt);}
function bump(map,k,amt,n,extra){
  const o=map.get(k)||Object.assign({k,amt:0,n:0},extra||{});
  o.amt+=amt; o.n+=n; map.set(k,o); return o;
}
function matchSel(p,s){
  if(!selProd) return true;
  if(selKind==="prod") return p===selProd;
  return p===selProd && s===selSpec;
}
function selLabel(){
  if(!selProd) return "全部";
  if(selKind==="prod") return selProd;
  return (selProd+" "+selSpec).trim();
}
function aggregate(){
  const sku=new Map(), prod=new Map(), inn=new Map(), out=new Map();
  let tot=0, n=0, selAmt=0, selN=0;
  for(const r of R){
    if(!passEx(r,null)) continue;
    const pv=D.pv[r[0]], ar=D.ar[r[1]], rg=D.rg[r[2]], p=D.p[r[3]], s=D.s[r[4]], amt=r[AMT];
    tot+=amt; n+=1;
    bump(sku,p+"\t"+s,amt,1,{prod:p,spec:s,label:(p+" "+s).trim()});
    let g=prod.get(p);
    if(!g){ g={k:p,prod:p,amt:0,n:0,kids:new Map()}; prod.set(p,g); }
    g.amt+=amt; g.n+=1;
    bump(g.kids,s,amt,1,{k:s});
    if(matchSel(p,s)){
      selAmt+=amt; selN+=1;
      bump(inn,pv,amt,1);
      bump(out,ar,amt,1,{rg});
    }
  }
  const SKUS=toList(sku);
  const PRODS=toList(prod).map(g=>{
    g.kids=toList(g.kids);
    return g;
  });
  return {SKUS,PRODS,IN:toList(inn),OUT:toList(out),tot,n,selAmt,selN};
}
function packYear(skuMap, tot, n){
  const SKUS=toList(skuMap);
  const prod=new Map();
  SKUS.forEach(r=>{
    let g=prod.get(r.prod);
    if(!g){ g={k:r.prod,prod:r.prod,label:r.prod,amt:0,n:0,kids:[]}; prod.set(r.prod,g); }
    g.amt+=r.amt; g.n+=r.n; g.kids.push(r);
  });
  const PRODS=toList(prod);
  PRODS.forEach(g=>g.kids.sort((a,b)=>b.amt-a.amt));
  return {SKUS,PRODS,tot,n};
}
function foldHist(rows, dict){
  const sku=new Map();
  let tot=0, n=0;
  for(const r of rows){
    const p=dict.p[r[0]], s=dict.s[r[1]], me=dict.me[r[2]], amt=r[3], nn=r[4];
    if(!passPS(p,s,me)) continue;
    tot+=amt; n+=nn;
    bump(sku,p+"\t"+s,amt,nn,{prod:p,spec:s,label:(p+" "+s).trim()});
  }
  return packYear(sku, tot, n);
}
function aggregateCmp(){
  const sku26=new Map();
  let t26=0, n26=0;
  for(const r of R){
    if(!passEx(r,null)) continue;
    const p=D.p[r[3]], s=D.s[r[4]], amt=r[AMT];
    t26+=amt; n26+=1;
    bump(sku26,p+"\t"+s,amt,1,{prod:p,spec:s,label:(p+" "+s).trim()});
  }
  return {
    y24: foldHist(Y24R, Y24D),
    y25: foldHist(YR, YD),
    y26: packYear(sku26, t26, n26),
  };
}
function ensureSel(ag,cmp){
  if(!selProd) return;
  const lists=[ag.SKUS, cmp.y24.SKUS, cmp.y25.SKUS, cmp.y26.SKUS];
  const prods=[ag.PRODS, cmp.y24.PRODS, cmp.y25.PRODS, cmp.y26.PRODS];
  const skuOk=lists.some(ls=>ls.some(r=>r.prod===selProd && r.spec===selSpec));
  const prodOk=prods.some(ls=>ls.some(r=>r.k===selProd));
  if(selKind==="sku"){ if(skuOk) return; clearSel(); return; }
  if(selKind==="prod"){ if(prodOk) return; clearSel(); return; }
  clearSel();
}
function fillSku(ag, tri){
  const tot=ag.tot;
  tri=tri||new Set();
  if(prodMode!=="prod"){
    const rows=ag.SKUS;
    const m=mx(rows.length?rows:[{amt:1}]);
    const cut=cutAt(rows, tot);
    document.getElementById("skuH").textContent="产品规格 "+rows.length+" 个";
    document.getElementById("skuBody").innerHTML=rows.map((r,i)=>{
      const on=(selKind==="sku" && r.prod===selProd && r.spec===selSpec)||(selKind==="prod" && r.prod===selProd);
      const both=i<=cut && tri.has(skuKey(r));
      return `<tr class="par${on?" on":""}${i===cut?" cut80":""}${both?" tri":""}" data-kind="sku" data-p="${esc(r.prod)}" data-s="${esc(r.spec)}"><td class="seq">${i+1}</td>
        <td class="nm" title="${esc(r.label)}">${esc(r.label)}</td>
        ${amtCell(r.amt,m,"sku")}
        <td class="num share">${pct(tot?r.amt/tot:null)}</td>
        <td class="num">${fmt(r.n,0)}</td></tr>`;
    }).join("");
    const sumA=rows.reduce((s,r)=>s+r.amt,0), sumN=rows.reduce((s,r)=>s+r.n,0);
    document.getElementById("skuFoot").innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">100%</td><td class="num">${fmt(sumN,0)}</td></tr>`;
    return;
  }
  const gs=ag.PRODS;
  document.getElementById("skuH").textContent="产品 "+gs.length+" 个";
  const m=mx(gs.length?gs:[{amt:1}]);
  const cut=cutAt(gs, tot);
  document.getElementById("skuBody").innerHTML=gs.map((g,i)=>{
    const open=openP.has(g.k);
    const onP=selKind==="prod" && g.k===selProd;
    const mark=!open && i===cut;
    const both=i<=cut && tri.has(g.k);
    let html=`<tr class="pk${onP?" on":""}${mark?" cut80":""}${both?" tri":""}" data-kind="prod" data-p="${esc(g.k)}"><td class="seq">${i+1}</td>
      <td class="nm" title="${esc(g.k)}"><span class="exp">${open?"▾":"▸"}</span>${esc(g.k)}</td>
      ${amtCell(g.amt,m,"sku")}
      <td class="num share">${pct(tot?g.amt/tot:null)}</td>
      <td class="num">${fmt(g.n,0)}</td></tr>`;
    if(open) g.kids.forEach((k,ki)=>{
      const onS=selKind==="sku" && g.k===selProd && k.k===selSpec;
      const last=i===cut && ki===g.kids.length-1;
      html+=`<tr class="psk${onS?" on":""}${last?" cut80":""}" data-kind="sku" data-p="${esc(g.k)}" data-s="${esc(k.k)}"><td class="seq"></td>
        <td class="nm">└ ${esc(k.k)}</td>
        ${amtCell(k.amt,m,"sku")}
        <td class="num share">${pct(tot?k.amt/tot:null)}</td>
        <td class="num">${fmt(k.n,0)}</td></tr>`;
    });
    return html;
  }).join("");
  const sumA=gs.reduce((s,r)=>s+r.amt,0), sumN=gs.reduce((s,r)=>s+r.n,0);
  document.getElementById("skuFoot").innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">100%</td><td class="num">${fmt(sumN,0)}</td></tr>`;
}
function lowAmtHtml(data, empty){
  if(empty||!data) return "—";
  const rows=cmpMode==="prod"?(data.PRODS||[]):(data.SKUS||[]);
  const tot=data.tot;
  let n10=0,a10=0,n15=0,a15=0,n20=0,a20=0;
  for(const r of rows){
    if(r.amt<100){n10++;a10+=r.amt;}
    if(r.amt<150){n15++;a15+=r.amt;}
    if(r.amt<200){n20++;a20+=r.amt;}
  }
  return `低于10万：${fmt(n10,0)}个 · ${fmt(a10,1)}K（${pct(tot?a10/tot:null)}）<br>低于15万：${fmt(n15,0)}个 · ${fmt(a15,1)}K（${pct(tot?a15/tot:null)}）<br>低于20万：${fmt(n20,0)}个 · ${fmt(a20,1)}K（${pct(tot?a20/tot:null)}）`;
}
function fillYearRank(prefix, data, barCls, empty, tri){
  const h=document.getElementById(prefix+"H");
  const body=document.getElementById(prefix+"Body");
  const foot=document.getElementById(prefix+"Foot");
  tri=tri||new Set();
  if(empty){
    h.textContent="待提供";
    body.innerHTML=`<tr><td colspan="5" class="y24" style="text-align:center">数据待提供</td></tr>`;
    foot.innerHTML=`<tr><td></td><td>合计</td><td class="num y24">—</td><td class="num">—</td><td class="num">—</td></tr>`;
    return;
  }
  const tot=data.tot;
  function rowHtml(r,i,kind,cls,nameHtml){
    const on=(kind==="sku" && selKind==="sku" && r.prod===selProd && r.spec===selSpec)||(kind==="prod" && selKind==="prod" && (r.k===selProd||r.prod===selProd));
    return `<tr class="${cls}${on?" on":""}" data-kind="${kind}" data-p="${esc(r.prod||r.k)}" data-s="${esc(r.spec||"")}"><td class="seq">${i||""}</td>
      <td class="nm" title="${esc(r.label)}">${nameHtml}</td>
      ${amtCell(r.amt,m,barCls)}
      <td class="num share">${pct(tot?r.amt/tot:null)}</td>
      <td class="num">${fmt(r.n,0)}</td></tr>`;
  }
  if(cmpMode!=="prod"){
    const rows=data.SKUS;
    var m=mx(rows.length?rows:[{amt:1}]);
    const cut=cutAt(rows, tot, cutPct);
    h.textContent="规格 "+rows.length+" 个";
    body.innerHTML=rows.map((r,i)=>rowHtml(r,i+1,"sku","par"+(i===cut?" cut80":"")+(i<=cut&&tri.has(skuKey(r))?" tri":""),esc(r.label))).join("");
    foot.innerHTML=`<tr><td></td><td>合计</td>${amtFoot(tot)}<td class="num">100%</td><td class="num">${fmt(data.n,0)}</td></tr>`;
    return;
  }
  const gs=data.PRODS;
  var m=mx(gs.length?gs:[{amt:1}]);
  const cut=cutAt(gs, tot, cutPct);
  h.textContent="产品 "+gs.length+" 个";
  body.innerHTML=gs.map((g,i)=>{
    const open=openCmp.has(g.k);
    let html=rowHtml(g,i+1,"prod","pk"+(!open&&i===cut?" cut80":"")+(i<=cut&&tri.has(g.k)?" tri":""),`<span class="exp">${open?"▾":"▸"}</span>${esc(g.k)}`);
    if(open) g.kids.forEach((k,ki)=>{ html+=rowHtml(k,"","sku","psk"+(i===cut&&ki===g.kids.length-1?" cut80":""),"└ "+esc(k.spec)); });
    return html;
  }).join("");
  foot.innerHTML=`<tr><td></td><td>合计</td>${amtFoot(tot)}<td class="num">100%</td><td class="num">${fmt(data.n,0)}</td></tr>`;
}
function fillCmp(cmp, tri){
  fillYearRank("cmp24", cmp.y24, "y24", !cmp.y24.n, tri);
  fillYearRank("cmp25", cmp.y25, "y25", false, tri);
  fillYearRank("cmp26", cmp.y26, "sku", false, tri);
}
function fillSide(bodyId,footId,titleId,title,rows,parentAmt,cls){
  document.getElementById(titleId).textContent=title;
  const list=rows||[];
  const m=mx(list.length?list:[{amt:1}]);
  document.getElementById(bodyId).innerHTML=list.map((r,i)=>`<tr><td class="seq">${i+1}</td>
    <td class="nm" title="${esc(r.k)}${r.rg?" "+r.rg:""}">${esc(r.k)}${r.rg?`<span class="share"> ${esc(r.rg)}</span>`:""}</td>
    ${amtCell(r.amt,m,cls)}
    <td class="num share">${pct(parentAmt?r.amt/parentAmt:null)}</td>
    <td class="num">${fmt(r.n,0)}</td></tr>`).join("");
  const sumA=list.reduce((s,r)=>s+r.amt,0), sumN=list.reduce((s,r)=>s+r.n,0);
  document.getElementById(footId).innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">${pct(parentAmt?sumA/parentAmt:null)}</td><td class="num">${fmt(sumN,0)}</td></tr>`;
}
function drawAll(){
  DIMS.forEach(renderDd);
  let ag=aggregate();
  const cmp=aggregateCmp();
  ensureSel(ag,cmp);
  ag=aggregate();
  const tri=triCore(cmp, cmpMode==="prod");
  fillCmp(cmp, tri);
  fillSku(ag, prodMode===cmpMode?tri:triCore(cmp, prodMode==="prod"));
  const lab=selLabel();
  const overview=!selProd;
  fillSide("inBody","inFoot","inH",lab+" · 查询省 "+ag.IN.length+" 个",ag.IN,ag.selAmt,"in");
  fillSide("outBody","outFoot","outH",lab+" · SCP地区 "+ag.OUT.length+" 个",ag.OUT,ag.selAmt,"out");
  document.getElementById("yearKpis").innerHTML=`
    <div class="kpi y24"><div class="main"><div class="lab">2024 异地</div><div class="val">${fmt(cmp.y24.tot,0)}</div><div class="sub">K · 全年按件 · ${fmt(cmp.y24.n,0)} 箱 · 踢出库年 2022</div></div><div class="low">${lowAmtHtml(cmp.y24, !cmp.y24.n)}</div></div>
    <div class="kpi y25"><div class="main"><div class="lab">2025 异地</div><div class="val">${fmt(cmp.y25.tot,0)}</div><div class="sub">K · 全年按件 · ${fmt(cmp.y25.n,0)} 箱 · 踢出库年 2023</div></div><div class="low">${lowAmtHtml(cmp.y25, false)}</div></div>
    <div class="kpi"><div class="main"><div class="lab">2026 异地</div><div class="val">${fmt(cmp.y26.tot,0)}</div><div class="sub">K · 1–11 月按件 · ${fmt(cmp.y26.n,0)} 箱 · 踢出库年 2024</div></div><div class="low">${lowAmtHtml(cmp.y26, false)}</div></div>`;
  document.getElementById("kpis").innerHTML=`
    <div class="kpi"><div class="lab">异地金额合计</div><div class="val">${fmt(ag.tot,0)}</div><div class="sub">K · 2026 按件 · ${fmt(ag.n,0)} 箱 · 当前切片</div></div>
    <div class="kpi"><div class="lab">产品规格</div><div class="val">${fmt(ag.SKUS.length,0)}</div><div class="sub">${fmt(ag.PRODS.length,0)} 个产品 · 仅 2026</div></div>
    <div class="kpi in"><div class="lab">${overview?"总览流入":"所选流入"}</div><div class="val">${fmt(ag.selAmt,0)}</div><div class="sub">${esc(lab)} · ${fmt(ag.IN.length,0)} 个查询省 · ${fmt(ag.selN,0)} 箱</div></div>
    <div class="kpi out"><div class="lab">${overview?"总览流出":"所选流出"}</div><div class="val">${fmt(ag.selAmt,0)}</div><div class="sub">${esc(lab)} · ${fmt(ag.OUT.length,0)} 个 SCP 地区 · 应等于流入</div></div>`;
}
function pickRow(kind,p,s,openSet,mode){
  if(kind==="prod"){
    if(selKind==="prod" && selProd===p) clearSel();
    else { selKind="prod"; selProd=p; selSpec=""; openSet.add(p); }
  } else {
    if(selKind==="sku" && selProd===p && selSpec===s) clearSel();
    else { selKind="sku"; selProd=p; selSpec=s; if(mode==="prod") openSet.add(p); }
  }
}
function bindBody(id,openSet,modeGet){
  document.getElementById(id).onclick=e=>{
    const exp=e.target.closest(".exp");
    if(exp){
      e.stopPropagation();
      const tr=exp.closest("tr.pk"); if(!tr) return;
      const p=tr.dataset.p;
      if(openSet.has(p)) openSet.delete(p); else openSet.add(p);
      drawAll(); return;
    }
    const tr=e.target.closest("tr[data-kind]"); if(!tr) return;
    pickRow(tr.dataset.kind, tr.dataset.p||"", tr.dataset.s||"", openSet, modeGet());
    drawAll();
  };
}
bindBody("cmp24Body",openCmp,()=>cmpMode);
bindBody("cmp25Body",openCmp,()=>cmpMode);
bindBody("cmp26Body",openCmp,()=>cmpMode);
bindBody("skuBody",openP,()=>prodMode);
document.querySelectorAll(".seg").forEach(seg=>{
  const which=seg.dataset.for||"flow";
  seg.querySelectorAll("button").forEach(b=>{
    b.onclick=()=>{
      if(which==="cmp"){
        if(b.dataset.m===cmpMode) return;
        cmpMode=b.dataset.m; openCmp.clear();
        if(cmpMode==="prod" && selProd) openCmp.add(selProd);
      } else {
        if(b.dataset.m===prodMode) return;
        prodMode=b.dataset.m; openP.clear();
        if(prodMode==="prod" && selProd) openP.add(selProd);
      }
      seg.querySelectorAll("button").forEach(x=>x.classList.toggle("on",x.dataset.m===(which==="cmp"?cmpMode:prodMode)));
      drawAll();
    };
  });
});
function applyCut(){
  const el=document.getElementById("cutPct");
  let n=Number(el&&el.value);
  if(!isFinite(n)||n<=0||n>100) n=80;
  if(el) el.value=String(n);
  cutPct=n/100;
  drawAll();
}
document.getElementById("cutPct").addEventListener("change", applyCut);
document.getElementById("cutPct").addEventListener("keydown", e=>{ if(e.key==="Enter") applyCut(); });
document.getElementById("btnCsv").onclick=()=>{
  const ag=aggregate(), cmp=aggregateCmp();
  let out="年份,名次,名称,金额K,箱数\n";
  cmp.y24.SKUS.forEach((r,i)=>out+=["2024",i+1,r.label,r.amt,r.n].join(",")+"\n");
  cmp.y25.SKUS.forEach((r,i)=>out+=["2025",i+1,r.label,r.amt,r.n].join(",")+"\n");
  cmp.y26.SKUS.forEach((r,i)=>out+=["2026",i+1,r.label,r.amt,r.n].join(",")+"\n");
  ag.SKUS.forEach(r=>out+=["2026流向","",r.label,r.amt,r.n].join(",")+"\n");
  ag.IN.forEach(r=>out+=["流入-查询省",r.k,"","",r.amt,r.n].join(",")+"\n");
  ag.OUT.forEach(r=>out+=["流出-SCP地区",r.k,"","",r.amt,r.n].join(",")+"\n");
  const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+out],{type:"text/csv"}));a.download="异地产品规格流入流出.csv";a.click();
};
DIMS.forEach(bindDd);
drawAll();
"""


def write_html(data):
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>异地产品规格流入流出 · 三年对比</title>
<style>{CSS}</style>
</head>
<body>
<div class="topbar">
  <h1>异地产品规格流入流出<span class="unit">按件 · 金额单位 K（千元）· 上：三年对比 · 下：2026 流向</span></h1>
  <div class="meta">仅异地 · 2024/2025 全年 · 2026 的 1–11 · 出库年 2026踢2024 · 2025踢2023 · 2024踢2022</div>
</div>
<div class="slicer-panel">
  <div class="slicer-h"><span class="t">切片器</span><span class="hint">只滤异地扫码 · 含产品/规格/产品性质 · 点名称单选 · 勾选多选</span>
    <button type="button" class="btn" id="btnReset" style="margin-left:auto">重置切片</button>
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
<div class="stage">
  <div class="block">
    <div class="block-h cmp-h"><span>三年产品规格对比</span>
      <span class="cap">各年独立排行 · 浅红＝三年 80% 内都有 · 2024/2025 全年 · 2026 的 1–11 · 点行同步下方流向</span>
      <span class="cmp-tools">
        <label class="cut-in">红线累计<input id="cutPct" type="number" min="1" max="100" step="1" value="80"/>%</label>
        <span class="seg" data-for="cmp"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
      </span>
    </div>
    <div class="kpis years" id="yearKpis"></div>
    <div class="grid-cmp">
      <div class="panel y24">
        <div class="panel-h"><span>2024 全年</span><span class="cap" id="cmp24H">规格</span></div>
        <div class="tbl-wrap cmp"><table class="xt"><colgroup><col style="width:32px"><col><col style="width:90px"><col style="width:52px"><col style="width:52px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">金额K</th><th class="num">占年</th><th class="num">箱数</th>
        </tr></thead><tbody id="cmp24Body"></tbody><tfoot id="cmp24Foot"></tfoot></table></div>
      </div>
      <div class="panel">
        <div class="panel-h"><span>2025 全年</span><span class="cap" id="cmp25H">规格</span></div>
        <div class="tbl-wrap cmp"><table class="xt"><colgroup><col style="width:32px"><col><col style="width:90px"><col style="width:52px"><col style="width:52px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">金额K</th><th class="num">占年</th><th class="num">箱数</th>
        </tr></thead><tbody id="cmp25Body"></tbody><tfoot id="cmp25Foot"></tfoot></table></div>
      </div>
      <div class="panel">
        <div class="panel-h"><span>2026 1–11</span><span class="cap" id="cmp26H">规格</span></div>
        <div class="tbl-wrap cmp"><table class="xt"><colgroup><col style="width:32px"><col><col style="width:90px"><col style="width:52px"><col style="width:52px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">金额K</th><th class="num">占年</th><th class="num">箱数</th>
        </tr></thead><tbody id="cmp26Body"></tbody><tfoot id="cmp26Foot"></tfoot></table></div>
      </div>
    </div>
  </div>
  <div class="kpis" id="kpis"></div>
  <div class="block">
    <div class="block-h"><span>按产品规格看流向</span><span class="cap">仅 2026 · 点左表一行看流向 · 再点取消看总览 · 中右合计应相等</span></div>
    <div class="grid3">
      <div class="panel">
        <div class="panel-h"><span id="skuH">产品规格</span>
          <span class="seg" data-for="flow"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:140px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">金额K</th><th class="num">占异地</th><th class="num">箱数</th>
        </tr></thead><tbody id="skuBody"></tbody><tfoot id="skuFoot"></tfoot></table></div>
      </div>
      <div class="panel in">
        <div class="panel-h"><span id="inH">查询省</span><span class="cap">流入 · 占所选</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:68px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>查询省</th><th class="amt">流入K</th><th class="num">占所选</th><th class="num">箱数</th>
        </tr></thead><tbody id="inBody"></tbody><tfoot id="inFoot"></tfoot></table></div>
      </div>
      <div class="panel out">
        <div class="panel-h"><span id="outH">SCP 地区</span><span class="cap">流出 · 占所选</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>SCP 地区</th><th class="amt">流出K</th><th class="num">占所选</th><th class="num">箱数</th>
        </tr></thead><tbody id="outBody"></tbody><tfoot id="outFoot"></tfoot></table></div>
      </div>
    </div>
  </div>
  <div class="note"><strong>口径：</strong>只取「本地or异地＝异地」。金额＝Mapping 整箱总价÷1000。
  出库年：2026 踢 2024，2025 踢 2023，2024 踢 2022；空出库年保留。
  <strong>三年对比：</strong>三列各自按当年金额独立排行。2024/2025＝全年；2026＝1–11。窗口不同，金额不可直接当同比。
  产品/规格/ME 切片跟三年；报备/微信/上年/出库年只滤 2026。
  ME 取 Mapping 产品+规格第一行总价>0，物料号不参与；空记(空)。
  <strong>红线：</strong>三年对比三列按输入的累计占比划（默认 80%）；下方 2026 流向表仍 80%。
  浅红＝规格/产品同时落在 2024、2025、2026 三条 80% 线以内（不跟输入走）。
  年 KPI 小字：当前切片下该年规格（或产品）金额低于10/15/20万（100/150/200K）的个数、合计与占年%；20万含15万、10万内。
  <strong>下方流向仅 2026：</strong>流入＝查询省，流出＝SCP地区。点行后中右合计必须相等。再点取消回总览。不含消耗。</div>
</div>
<div class="foot">异地产品规格流入流出 · 数据源 扫码主档.db · <button type="button" class="btn" id="btnCsv">导出 CSV</button></div>
<script>
const DATA={sr.dumps(data)};
{APP}
</script>
</body></html>
"""
    OUT.write_text(html, encoding="utf-8")
    sr.log(f"wrote {OUT}  {round(OUT.stat().st_size/1024, 1)} kb")


def main():
    t0 = time.time()
    sr.log("1/2 mapping")
    data = load()
    sr.log(f"2026 {data['n']:,} tot {data['tot']:.1f}  2025 {data['n25']:,} tot {data['tot25']:.1f}  2024 {data['n24']:,} tot {data['tot24']:.1f}")
    ok = abs(data["tot"] - BASELINE_REM) < 0.6
    sr.log(f"CHECK 2026 按件异地 {data['tot']:.1f} 基线 {BASELINE_REM}  {'通过' if ok else '不一致'}")
    sr.log_pn_other_specs()
    sr.log("2/2 write html")
    write_html(data)
    sr.log(f"secs {round(time.time() - t0)}")


if __name__ == "__main__":
    main()
