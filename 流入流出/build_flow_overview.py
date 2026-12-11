# -*- coding: utf-8 -*-
"""异地流入流出总览：流入=查询省，流出=SCP地区。仅异地，按件首扫，2026 YTD 1–11。
查询省↔SCP地区地理联动；第六表=该省消耗；顶栏切片滤扫码，产品/规格同时滤消耗。"""
from __future__ import annotations

import sqlite3
import sys
import time
from collections import Counter, defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
import build_bottle_dashboard as sr

OUT = HERE / "异地流入流出总览_2026YTD1-11.html"
BASELINE_REM = 108264.2

CLUSTERS = {
    "京津冀": ["北京", "天津", "河北"],
    "浙沪": ["浙江", "上海"],
    "黔渝": ["贵州", "重庆"],
    "马铃薯圈": ["内蒙古", "陕西-马圈", "河北-马圈"],
}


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


def _build_map(ar_home, pvs, ars):
    pv_to_ar = defaultdict(set)
    ar_to_pv = defaultdict(set)
    pv_cluster = {p: c for c, ps in CLUSTERS.items() for p in ps}
    for ar, home in ar_home.items():
        if ar in CLUSTERS:
            for p in CLUSTERS[ar]:
                if p in pvs:
                    ar_to_pv[ar].add(p)
                    pv_to_ar[p].add(ar)
        elif home in pvs:
            ar_to_pv[ar].add(home)
            pv_to_ar[home].add(ar)
    for p, cl in pv_cluster.items():
        if p in pvs and cl in ars:
            pv_to_ar[p].add(cl)
            ar_to_pv[cl].add(p)
    return {
        "pvToAr": {k: sorted(v) for k, v in pv_to_ar.items()},
        "arToPv": {k: sorted(v) for k, v in ar_to_pv.items()},
    }


def load_scan():
    """异地按件扫码 + 查询省↔SCP地区映射。消耗由调用方自行编码。"""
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
    ar_home = defaultdict(Counter)
    ar_rg = {}
    tot = 0.0
    n = 0
    sr.log("SQL 异地按箱首扫")
    for box, mat, prod, spec, rg, ar, sp, pv, ba, wx, py, ot in con.execute(sql):
        if not sr.box_ok(box):
            continue
        n += 1
        mat, prod, spec = sr.mat_key(mat), sr.nz(prod), sr.nz(spec)
        rg, ar, sp, pv = sr.nz(rg), sr.nz(ar), sr.nz(sp), sr.nz(pv)
        amt = price_of(mat, prod, spec, rg)
        tot += amt
        ba = "有" if ba else "无"
        wx = "异常" if wx == "微信ID异常" else "正常"
        py = sr.py_norm(py)
        ot = sr.ot_norm(ot)
        facts.append({
            "pv": pv, "ar": ar, "rg": rg, "p": prod, "s": spec,
            "ba": ba, "wx": wx, "py": py, "ot": ot, "amt": round(amt, 4),
        })
        ar_home[ar][sp] += 1
        if ar not in ar_rg:
            ar_rg[ar] = rg
    con.close()

    pvs = {r["pv"] for r in facts}
    ars = {r["ar"] for r in facts}
    ar_home_s = {ar: cnt.most_common(1)[0][0] for ar, cnt in ar_home.items() if cnt}
    mmap = _build_map(ar_home_s, pvs, ars)
    mmap["arRg"] = ar_rg
    fact = _encode(facts, ["pv", "ar", "rg", "p", "s", "ba", "wx", "py", "ot"], ["amt"])
    return {
        "tot": round(tot, 4), "n": n, "fact": fact, "map": mmap,
        "_maps": (by_mat, rgmap, by_ps_rec),
    }


def load():
    scan = load_scan()
    by_mat, rgmap, by_ps_rec = scan["_maps"]
    sr.log("消耗 2026")
    cons_raw, cmeta = sr.load_cons(sr.SO_XLSX, "Sheet1", "2026", by_mat, rgmap, by_ps_rec, None)
    cons = [{
        "pv": r["pv"], "p": r["p"], "s": r["s"],
        "amt": round(r["cons"], 4), "n": round(r["pcs"], 4),
    } for r in cons_raw if r["cons"] or r["pcs"]]
    cons_enc = _encode(cons, ["pv", "p", "s"], ["amt", "n"])
    return {
        "tot": scan["tot"], "n": scan["n"],
        "consAmt": round(cmeta["amt"], 4), "consN": cmeta["rows"],
        "fact": scan["fact"], "cons": cons_enc, "map": scan["map"],
        "pnMap": sr.pn_map_from_encoded(scan["fact"], cons_enc),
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
.slicer-body{padding:10px 16px;display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:8px 10px}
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
.grid3{display:grid;grid-template-columns:1.2fr 1.15fr 0.95fr;gap:8px;align-items:stretch}
@media(max-width:1200px){.grid3{grid-template-columns:1fr}}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:4px;overflow:hidden;min-width:0;display:flex;flex-direction:column}
.panel-h{background:linear-gradient(90deg,#E8F6FC,#F3F8F0);border-bottom:1px solid var(--line);padding:7px 10px;font-size:12px;font-weight:700;display:flex;justify-content:space-between;align-items:center;gap:8px;min-height:36px;flex-shrink:0}
.panel.out .panel-h{background:linear-gradient(90deg,#E8F3FA,#F3F8F0)}
.panel.cons .panel-h{background:linear-gradient(90deg,#F3F8F0,#E8F6FC)}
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
.tbl-wrap{height:340px;overflow-x:hidden;overflow-y:auto;scrollbar-gutter:stable}
table.xt{width:100%;border-collapse:separate;border-spacing:0;font-size:12px;table-layout:fixed}
.xt th,.xt td{border-bottom:1px solid #E4EEF4;padding:6px 8px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;height:28px;box-sizing:border-box}
.xt thead th{position:sticky;top:0;background:#D9EEF8;z-index:2;font-weight:700;font-size:11px}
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
.xt .bar.in{background:var(--in)}.xt .bar.out{background:var(--out)}.xt .bar.cons{background:var(--bayer-green)}
.share{color:var(--muted);font-size:11px}
.note{font-size:11px;color:var(--muted);line-height:1.55;padding:8px 12px;background:#F5FAFC;border:1px solid var(--line);border-radius:4px}
.note strong{color:var(--ink)}
.foot{text-align:center;color:var(--muted);font-size:10px;padding:6px 0 14px}
.btn{border:1px solid var(--line);background:#fff;border-radius:4px;padding:4px 12px;font-size:11px;cursor:pointer;color:#345}
.btn:hover{border-color:var(--bayer-blue);color:var(--bayer-blue)}
"""

APP = r"""
const F=DATA.fact, D=F.dict, R=F.rows, C=DATA.cons, CD=C.dict, CR=C.rows, MAP=DATA.map;
const DIMS=["py","wx","ba","ot","pn","p","s"], DIX={py:7,wx:6,ba:5,ot:8,p:3,s:4};
const ORDER={py:["是","否","(空)"],wx:["异常","正常"],ba:["有","无"],ot:["2026","2025","未扫码"],pn:["甲类","乙类","其他"]};
const sel={py:new Set(),wx:new Set(),ba:new Set(),ot:new Set(),pn:new Set(),p:new Set(),s:new Set()};
function pnOf(p,s){return (DATA.pnMap||{})[p+"\t"+s]||"其他";}
const selIn=new Set(), selOut=new Set();
const openInP=new Set(), openOutP=new Set(), openConsP=new Set();
let prodMode="sku";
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
    if(d===ex) continue;
    const set=sel[d]; if(!set.size) continue;
    const v=d==="pn"?pnOf(D.p[r[3]],D.s[r[4]]):D[d][r[DIX[d]]];
    if(!set.has(v)) return false;
  }
  return true;
}
function optionsFor(dim){
  const map=new Map();
  for(const r of R){
    if(!passEx(r,dim)) continue;
    const v=dim==="pn"?pnOf(D.p[r[3]],D.s[r[4]]):D[dim][r[DIX[dim]]];
    const c=map.get(v)||{v,amt:0,n:0}; c.amt+=r[9]; c.n++; map.set(v,c);
  }
  if(dim==="pn"||dim==="p"||dim==="s"){
    for(const r of CR){
      const p=CD.p[r[1]], s=CD.s[r[2]];
      if(dim!=="p" && sel.p.size && !sel.p.has(p)) continue;
      if(dim!=="s" && sel.s.size && !sel.s.has(s)) continue;
      if(dim!=="pn" && sel.pn.size && !sel.pn.has(pnOf(p,s))) continue;
      const v=dim==="pn"?pnOf(p,s):dim==="p"?p:s;
      if(!map.has(v)) map.set(v,{v,amt:0,n:0});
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
document.getElementById("btnReset").onclick=()=>{DIMS.forEach(d=>sel[d].clear());drawAll();};

function fillParent(bodyId,footId,rows,cls,tot,onSet){
  const m=mx(rows.length?rows:[{amt:1}]);
  document.getElementById(bodyId).innerHTML=rows.map((r,i)=>`<tr class="par${onSet.has(r.k)?" on":""}" data-k="${esc(r.k)}"><td class="seq">${i+1}</td>
    <td class="nm">${esc(r.k)}${r.rg?`<span class="share"> ${esc(r.rg)}</span>`:""}</td>
    ${amtCell(r.amt,m,cls)}
    <td class="num share">${pct(tot?r.amt/tot:null)}</td>
    <td class="num">${fmt(r.n,0)}</td></tr>`).join("");
  const sumN=rows.reduce((s,r)=>s+r.n,0), sumA=rows.reduce((s,r)=>s+r.amt,0);
  document.getElementById(footId).innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">100%</td><td class="num">${fmt(sumN,0)}</td></tr>`;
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
function fillProd(bodyId,footId,titleId,name,rows,parentAmt,cls,openSet,unitLab){
  const list=rows||[];
  const nLab=unitLab||"个";
  if(prodMode!=="prod"){
    fillSide(bodyId,footId,titleId,name+" · 产品规格 "+list.length+" "+nLab,list,parentAmt,cls);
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
      <td class="num share">${pct(parentAmt?g.amt/parentAmt:null)}</td>
      <td class="num">${fmt(g.n,0)}</td></tr>`;
    if(open) g.kids.forEach(k=>{
      html+=`<tr class="psk"><td class="seq"></td><td class="nm">└ ${esc(k.k)}</td>
        ${amtCell(k.amt,m,cls)}
        <td class="num share">${pct(parentAmt?k.amt/parentAmt:null)}</td>
        <td class="num">${fmt(k.n,0)}</td></tr>`;
    });
    return html;
  }).join("");
  const sumA=list.reduce((s,r)=>s+r.amt,0), sumN=list.reduce((s,r)=>s+r.n,0);
  document.getElementById(footId).innerHTML=`<tr><td></td><td>合计</td>${amtFoot(sumA)}<td class="num">${pct(parentAmt?sumA/parentAmt:null)}</td><td class="num">${fmt(sumN,0)}</td></tr>`;
}
function toList(map){
  return [...map.values()].sort((a,b)=>b.amt-a.amt);
}
function bump(map,k,amt,n,extra){
  const o=map.get(k)||Object.assign({k,amt:0,n:0,prod:{},src:{},dst:{}},extra||{});
  o.amt+=amt; o.n+=n; map.set(k,o); return o;
}
function bumpPS(obj,p,s,amt){
  const k=p+"\t"+s; const x=obj[k]||(obj[k]={prod:p,spec:s,k:(p+" "+s).trim(),amt:0,n:0});
  x.amt+=amt; x.n+=1;
}
function aggregate(){
  const inn=new Map(), out=new Map();
  let tot=0, n=0;
  for(const r of R){
    if(!passEx(r,null)) continue;
    const pv=D.pv[r[0]], ar=D.ar[r[1]], rg=D.rg[r[2]], p=D.p[r[3]], s=D.s[r[4]], amt=r[9];
    tot+=amt; n+=1;
    const i=bump(inn,pv,amt,1);
    bumpPS(i.prod,p,s,amt);
    const src=i.src[ar]||(i.src[ar]={k:ar,rg:MAP.arRg[ar]||rg,amt:0,n:0});
    src.amt+=amt; src.n+=1;
    const o=bump(out,ar,amt,1,{rg:MAP.arRg[ar]||rg});
    bumpPS(o.prod,p,s,amt);
    const dst=o.dst[pv]||(o.dst[pv]={k:pv,amt:0,n:0});
    dst.amt+=amt; dst.n+=1;
  }
  const IN=toList(inn).map(r=>({k:r.k,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt),src:Object.values(r.src).sort((a,b)=>b.amt-a.amt)}));
  const OUT=toList(out).map(r=>({k:r.k,rg:r.rg,amt:r.amt,n:r.n,p:Object.values(r.prod).sort((a,b)=>b.amt-a.amt)}));
  return {IN,OUT,tot,n};
}
function consOf(pvs){
  const m=new Map(); let tot=0,n=0;
  const sp=sel.p, ss=sel.s, sn=sel.pn;
  for(const r of CR){
    const pv=CD.pv[r[0]]; if(pvs.size&&!pvs.has(pv)) continue;
    const p=CD.p[r[1]], s=CD.s[r[2]], amt=r[3], pcs=r[4];
    if(sp.size&&!sp.has(p)) continue;
    if(ss.size&&!ss.has(s)) continue;
    if(sn.size&&!sn.has(pnOf(p,s))) continue;
    tot+=amt; n+=pcs;
    const k=p+"\t"+s; const x=m.get(k)||{prod:p,spec:s,k:(p+" "+s).trim(),amt:0,n:0};
    x.amt+=amt; x.n+=pcs; m.set(k,x);
  }
  return {rows:toList(m),tot,n};
}
function pickPv(pv){
  if(pv && selIn.size===1 && selIn.has(pv)){ selIn.clear(); selOut.clear(); return; }
  selIn.clear(); if(pv) selIn.add(pv);
  selOut.clear(); if(pv) (MAP.pvToAr[pv]||[]).forEach(a=>selOut.add(a));
}
function pickAr(ar){
  if(ar && selOut.size===1 && selOut.has(ar)){ selIn.clear(); selOut.clear(); return; }
  selOut.clear(); if(ar) selOut.add(ar);
  selIn.clear(); if(ar) (MAP.arToPv[ar]||[]).forEach(p=>selIn.add(p));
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
function drawAll(){
  DIMS.forEach(renderDd);
  const ag=aggregate();
  ensureSel(ag.IN,ag.OUT);
  const overview=!selIn.size && !selOut.size;
  const inRows=overview?ag.IN:ag.IN.filter(r=>selIn.has(r.k));
  const outRows=overview?ag.OUT:ag.OUT.filter(r=>selOut.has(r.k));
  const inAmt=inRows.reduce((s,r)=>s+r.amt,0);
  const outAmt=outRows.reduce((s,r)=>s+r.amt,0);
  const inP=[].concat(...inRows.map(r=>r.p));
  const inSrc=[].concat(...inRows.map(r=>r.src));
  const outP=[].concat(...outRows.map(r=>r.p));
  const mergeP=list=>{
    const m=new Map();
    list.forEach(x=>{const o=m.get(x.k)||{k:x.k,prod:x.prod,spec:x.spec,amt:0,n:0}; o.amt+=x.amt; o.n+=x.n; m.set(x.k,o);});
    return toList(m);
  };
  const mergeSrc=list=>{
    const m=new Map();
    list.forEach(x=>{const o=m.get(x.k)||{k:x.k,rg:x.rg,amt:0,n:0}; o.amt+=x.amt; o.n+=x.n; m.set(x.k,o);});
    return toList(m);
  };
  const cons=consOf(selIn);
  fillParent("inBody","inFoot",ag.IN,"in",ag.tot,selIn);
  fillParent("outBody","outFoot",ag.OUT,"out",ag.tot,selOut);
  fillProd("inPBody","inPFoot","inPH",labSet(selIn),mergeP(inP),inAmt,"in",openInP);
  fillSide("inSrcBody","inSrcFoot","inSrcH",labSet(selIn)+" · 来源 "+mergeSrc(inSrc).length+" 个",mergeSrc(inSrc),inAmt,"in");
  fillProd("outPBody","outPFoot","outPH",labSet(selOut),mergeP(outP),outAmt,"out",openOutP);
  fillProd("consBody","consFoot","consH",labSet(selIn)+" · 消耗",cons.rows,cons.tot,"cons",openConsP);
  document.getElementById("kpis").innerHTML=`
    <div class="kpi"><div class="lab">异地金额合计</div><div class="val">${fmt(ag.tot,0)}</div><div class="sub">K · 按件 · ${fmt(ag.n,0)} 箱 · 当前切片</div></div>
    <div class="kpi in"><div class="lab">流入查询省</div><div class="val">${ag.IN.length}</div><div class="sub">${overview?"总览 · 未选省":"选中 "+labSet(selIn)}</div></div>
    <div class="kpi out"><div class="lab">流出 SCP 地区</div><div class="val">${ag.OUT.length}</div><div class="sub">${overview?"总览 · 未选地区":"选中 "+labSet(selOut)}</div></div>
    <div class="kpi"><div class="lab">所选消耗</div><div class="val">${fmt(cons.tot,0)}</div><div class="sub">K · 2026 年 1–11 月 · 跟产品/规格</div></div>`;
}
document.getElementById("inBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  openInP.clear(); openConsP.clear(); pickPv(tr.dataset.k); drawAll();
};
document.getElementById("outBody").onclick=e=>{
  const tr=e.target.closest("tr.par"); if(!tr) return;
  openOutP.clear(); pickAr(tr.dataset.k); drawAll();
};
function bindProd(id,openSet,which){
  document.getElementById(id).onclick=e=>{
    if(prodMode!=="prod") return;
    const tr=e.target.closest("tr.pk"); if(!tr) return;
    const k=tr.dataset.k; if(openSet.has(k)) openSet.delete(k); else openSet.add(k);
    drawAll();
  };
}
bindProd("inPBody",openInP,"in");
bindProd("outPBody",openOutP,"out");
bindProd("consBody",openConsP,"cons");
document.querySelectorAll(".seg").forEach(seg=>{
  seg.onclick=e=>{
    const b=e.target.closest("button"); if(!b||b.dataset.m===prodMode) return;
    prodMode=b.dataset.m; openInP.clear(); openOutP.clear(); openConsP.clear();
    document.querySelectorAll(".seg button").forEach(x=>x.classList.toggle("on",x.dataset.m===prodMode));
    drawAll();
  };
});
document.getElementById("btnCsv").onclick=()=>{
  const ag=aggregate();
  let out="类型,名称,金额K,箱数\n";
  ag.IN.forEach(r=>out+=["流入-查询省",r.k,r.amt,r.n].join(",")+"\n");
  ag.OUT.forEach(r=>out+=["流出-SCP地区",r.k,r.amt,r.n].join(",")+"\n");
  const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+out],{type:"text/csv"}));a.download="异地流入流出总览.csv";a.click();
};
DIMS.forEach(bindDd);
pickPv(null);
drawAll();
"""


def write_html(data):
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>异地流入流出总览 · 2026 YTD 1–11</title>
<style>{CSS}</style>
</head>
<body>
<div class="topbar">
  <h1>异地流入流出总览<span class="unit">按件 · 金额单位 K（千元）· 2026 年 1–11 月</span></h1>
  <div class="meta">仅异地 · 查询省 ↔ SCP地区联动 · 第六表消耗</div>
</div>
<div class="slicer-panel">
  <div class="slicer-h"><span class="t">切片器</span><span class="hint">扫码跟全部切片 · 消耗跟产品/规格/产品性质 · 点名称单选 · 勾选多选</span>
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
  <div class="kpis" id="kpis"></div>
  <div class="block">
    <div class="block-h"><span>流入</span><span class="cap">点查询省联动 SCP 地区 · 再点取消看总览</span></div>
    <div class="grid3">
      <div class="panel">
        <div class="panel-h"><span>查询省</span><span class="cap">占当前切片异地</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:68px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>查询省</th><th class="amt">流入K</th><th class="num">占异地</th><th class="num">箱数</th>
        </tr></thead><tbody id="inBody"></tbody><tfoot id="inFoot"></tfoot></table></div>
      </div>
      <div class="panel">
        <div class="panel-h"><span id="inPH">产品规格</span>
          <span class="seg"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:120px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">流入K</th><th class="num">占比</th><th class="num">箱数</th>
        </tr></thead><tbody id="inPBody"></tbody><tfoot id="inPFoot"></tfoot></table></div>
      </div>
      <div class="panel">
        <div class="panel-h"><span id="inSrcH">来源 SCP 地区</span><span class="cap">占该省</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>SCP 地区</th><th class="amt">流入K</th><th class="num">占比</th><th class="num">箱数</th>
        </tr></thead><tbody id="inSrcBody"></tbody><tfoot id="inSrcFoot"></tfoot></table></div>
      </div>
    </div>
  </div>
  <div class="block">
    <div class="block-h"><span>流出 / 消耗</span><span class="cap">点 SCP 地区联动查询省 · 再点取消看总览 · 右表消耗</span></div>
    <div class="grid3">
      <div class="panel out">
        <div class="panel-h"><span>SCP 地区</span><span class="cap">占当前切片异地</span></div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:90px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>SCP 地区</th><th class="amt">流出K</th><th class="num">占异地</th><th class="num">箱数</th>
        </tr></thead><tbody id="outBody"></tbody><tfoot id="outFoot"></tfoot></table></div>
      </div>
      <div class="panel out">
        <div class="panel-h"><span id="outPH">产品规格</span>
          <span class="seg"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:120px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">流出K</th><th class="num">占比</th><th class="num">箱数</th>
        </tr></thead><tbody id="outPBody"></tbody><tfoot id="outPFoot"></tfoot></table></div>
      </div>
      <div class="panel cons">
        <div class="panel-h"><span id="consH">消耗</span>
          <span class="seg"><button type="button" data-m="sku" class="on">规格</button><button type="button" data-m="prod">产品</button></span>
        </div>
        <div class="tbl-wrap"><table class="xt"><colgroup><col style="width:32px"><col style="width:120px"><col><col style="width:52px"><col style="width:56px"></colgroup><thead><tr>
          <th class="seq">#</th><th>产品 / 规格</th><th class="amt">消耗K</th><th class="num">占比</th><th class="num">件数</th>
        </tr></thead><tbody id="consBody"></tbody><tfoot id="consFoot"></tfoot></table></div>
      </div>
    </div>
  </div>
  <div class="note"><strong>口径：</strong>只取「本地or异地＝异地」，2026-01 至 2026-11，踢出库年 2024。
  <strong>按件：</strong>异地内每箱最早一次，金额＝Mapping 整箱总价÷1000。
  点查询省会选中其对应 SCP 地区（山东→鲁东/鲁西南/鲁西北，北京→京津冀）；点地区反向选省。
  <strong>再点已选的查询省或唯一 SCP 地区即可取消，右侧回到当前切片总览。</strong>
  消耗＝2026 年 1–11 月 Sell out，按所选查询省（未选＝全国）；<strong>跟</strong>产品/规格/产品性质，<strong>不跟</strong>报备/微信/上年/出库年。
  切片默认全选。</div>
</div>
<div class="foot">异地流入流出总览 · 数据源 扫码主档.db · <button type="button" class="btn" id="btnCsv">导出总览 CSV</button></div>
<script>
const DATA={sr.dumps(data)};
{APP}
</script>
</body></html>
"""
    OUT.write_text(html, encoding="utf-8")
    sr.log(f"wrote {OUT}  {round(OUT.stat().st_size/1024,1)} kb")


def main():
    t0 = time.time()
    sr.log("1/2 mapping")
    data = load()
    sr.log(f"cases {data['n']:,} tot {data['tot']:.1f} cons {data['consAmt']:.1f}")
    ok = abs(data["tot"] - BASELINE_REM) < 0.6
    sr.log(f"CHECK 按件异地 {data['tot']:.1f} 基线 {BASELINE_REM}  {'通过' if ok else '不一致'}")
    sr.log_pn_other_specs()
    m = data["map"]
    sr.log("山东→" + ",".join(m["pvToAr"].get("山东", [])))
    sr.log("鲁东→" + ",".join(m["arToPv"].get("鲁东", [])))
    sr.log("北京→" + ",".join(m["pvToAr"].get("北京", [])))
    sr.log("京津冀→" + ",".join(m["arToPv"].get("京津冀", [])))
    sr.log("2/2 write html")
    write_html(data)
    sr.log(f"secs {round(time.time()-t0)}")


if __name__ == "__main__":
    main()
