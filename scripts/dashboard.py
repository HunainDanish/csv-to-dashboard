"""CSV / Excel -> one self-contained interactive HTML dashboard (no server, no internet, no libraries).

  profile  data.csv                         column types, blanks, ranges, suggested setup
  build    data.csv --out dashboard.html [--title "Sales 2026"] [--date order_date]
           [--metrics revenue,units] [--dims region,product] [--agg sum|avg|count] [--currency "$"]

The dashboard has KPI tiles, a trend chart by day/week/month, a top-10 bar chart per dimension,
filters (every dimension + date range) that update everything live, and a searchable, sortable table.
CSV needs only the standard library; .xlsx needs openpyxl.
"""
import argparse
import csv
import html
import json
import re
import sys
from datetime import date, datetime
from pathlib import Path

MONEY_RE = re.compile(r"revenue|sales|price|amount|cost|profit|income|spend|total|fee|value|paid|gmv|\$|usd|eur|gbp|pkr", re.I)
DATE_FORMATS = ["%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S",
                "%Y-%m-%dT%H:%M:%S", "%d/%m/%Y %H:%M", "%m/%d/%Y %H:%M", "%d %b %Y", "%b %d, %Y", "%Y-%m"]


def read_table(path, sheet=None):
    p = Path(path)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError:
            sys.exit("pip install openpyxl  (or save the sheet as CSV)")
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        header = [str(h).strip() if h is not None else f"col{i + 1}" for i, h in enumerate(next(it))]
        rows = []
        for r in it:
            if r is None or all(v in (None, "") for v in r):
                continue
            rows.append({h: ("" if v is None else (v.isoformat()[:10] if isinstance(v, (datetime, date)) else str(v))) for h, v in zip(header, r)})
        return header, rows
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialect = csv.Sniffer().sniff(text[:5000], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    rd = csv.reader(text.splitlines(), dialect)
    header = [h.strip() or f"col{i + 1}" for i, h in enumerate(next(rd))]
    rows = [dict(zip(header, (c.strip() for c in r))) for r in rd if any(c.strip() for c in r)]
    return header, rows


def to_num(s):
    if s is None:
        return None
    t = str(s).strip()
    if not t:
        return None
    neg = t.startswith("(") and t.endswith(")")
    t = re.sub(r"[^\d.,\-eE]", "", t)
    if not t or t in "-.,":
        return None
    if "," in t and "." in t:
        t = t.replace(",", "") if t.rfind(".") > t.rfind(",") else t.replace(".", "").replace(",", ".")
    elif "," in t:
        t = t.replace(",", "") if re.fullmatch(r"-?\d{1,3}(,\d{3})+", t) else t.replace(",", ".")
    try:
        v = float(t)
    except ValueError:
        return None
    return -v if neg else v


def detect_date_format(values):
    sample = [v for v in values if v][:300]
    if not sample:
        return None
    for fmt in DATE_FORMATS:
        ok = 0
        for v in sample:
            try:
                datetime.strptime(v[:19], fmt)
                ok += 1
            except ValueError:
                pass
        if ok >= 0.9 * len(sample):
            return fmt
    return None


def profile(header, rows):
    prof = {}
    n = len(rows)
    for h in header:
        vals = [r.get(h, "") for r in rows]
        filled = [v for v in vals if str(v).strip()]
        uniq = len(set(filled))
        info = {"blank": n - len(filled), "unique": uniq}
        dfmt = detect_date_format(filled)
        nums = [to_num(v) for v in filled]
        num_ok = sum(1 for x in nums if x is not None)
        low = h.lower()
        if dfmt and not re.fullmatch(r"\d+", filled[0] if filled else ""):
            info.update(type="date", format=dfmt)
            ds = sorted(datetime.strptime(v[:19], dfmt) for v in filled)
            info["range"] = f"{ds[0]:%Y-%m-%d} .. {ds[-1]:%Y-%m-%d}"
        elif filled and num_ok >= 0.95 * len(filled):
            isid = (uniq >= 0.9 * len(filled) and re.search(r"(^|_| )(id|no|number|code|zip|postcode|phone|year)$", low)) or low in ("id", "year")
            info.update(type="id" if isid else "number")
            xs = [x for x in nums if x is not None]
            info["range"] = f"{min(xs):,.2f} .. {max(xs):,.2f}, sum {sum(xs):,.2f}"
        elif filled and uniq <= max(30, 0.2 * len(filled)):
            info.update(type="category")
        else:
            info.update(type="text")
        prof[h] = info
    return prof


def suggest(prof):
    date_col = next((h for h, i in prof.items() if i["type"] == "date"), None)
    metrics = [h for h, i in prof.items() if i["type"] == "number"][:4]
    dims = sorted([h for h, i in prof.items() if i["type"] == "category" and i["unique"] > 1],
                  key=lambda h: prof[h]["unique"])[:4]
    return date_col, metrics, dims


def cmd_profile(a):
    header, rows = read_table(a.data, a.sheet)
    prof = profile(header, rows)
    print(f"{len(rows):,} rows x {len(header)} columns\n")
    for h, i in prof.items():
        extra = f" ({i.get('format', '')})" if i["type"] == "date" else ""
        rng = f"  {i['range']}" if "range" in i else ""
        print(f"{h[:30]:30s} {i['type'] + extra:22s} unique {i['unique']:<6} blank {i['blank']:<6}{rng}")
    d, m, dims = suggest(prof)
    print(f"\nsuggested: --date {d or '(none)'} --metrics {','.join(m) or '(none: counts rows)'} --dims {','.join(dims) or '(none)'}")


PAGE = r"""<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__</title>
<style>
:root{--bg:#f6f7fb;--card:#fff;--ink:#141824;--mute:#667085;--line:#e6e8ef;--a:#4f46e5;--b:#0ea5e9}
@media (prefers-color-scheme:dark){:root{--bg:#0e1117;--card:#161b24;--ink:#e8ecf3;--mute:#98a2b3;--line:#262d3a}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 system-ui,Segoe UI,Roboto,sans-serif}
header{padding:22px 28px 8px}h1{margin:0;font-size:22px}.sub{color:var(--mute);margin-top:2px}
.filters{display:flex;flex-wrap:wrap;gap:10px;padding:10px 28px}.filters label{font-size:12px;color:var(--mute);display:flex;flex-direction:column;gap:3px}
select,input{font:inherit;padding:6px 8px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink);min-width:140px}
button{font:inherit;padding:6px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink);cursor:pointer;align-self:flex-end}
.grid{display:grid;gap:14px;padding:10px 28px 28px;grid-template-columns:repeat(12,1fr)}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px}
.kpi{grid-column:span 3}.kpi .v{font-size:26px;font-weight:700;margin-top:4px}.kpi .l{color:var(--mute);font-size:12px;text-transform:uppercase;letter-spacing:.05em}
.wide{grid-column:span 12}.half{grid-column:span 6}h2{font-size:14px;margin:0 0 10px;display:flex;justify-content:space-between;align-items:center;gap:8px}
.bar{display:grid;grid-template-columns:minmax(80px,38%) 1fr auto;gap:8px;align-items:center;margin:5px 0;font-size:13px;cursor:pointer}
.bar .t{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.bar .track{height:12px;background:var(--line);border-radius:6px;overflow:hidden}
.bar .fill{height:100%;background:linear-gradient(90deg,var(--a),var(--b));border-radius:6px}.bar .n{color:var(--mute);font-variant-numeric:tabular-nums}
table{width:100%;border-collapse:collapse;font-size:13px}th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
th{cursor:pointer;position:sticky;top:0;background:var(--card)}td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
.tw{max-height:460px;overflow:auto}.pager{display:flex;gap:8px;align-items:center;margin-top:8px;color:var(--mute)}
svg text{fill:var(--mute);font-size:11px}.tip{position:fixed;pointer-events:none;background:var(--ink);color:var(--bg);padding:4px 8px;border-radius:6px;font-size:12px;display:none}
@media (max-width:900px){.kpi{grid-column:span 6}.half{grid-column:span 12}}
</style>
<header><h1>__TITLE__</h1><div class="sub" id="sub"></div></header>
<div class="filters" id="filters"></div>
<div class="grid" id="grid"></div>
<div class="tip" id="tip"></div>
<script>
const CFG=__CFG__, DATA=__DATA__;
const $=s=>document.querySelector(s), el=(t,a={},h='')=>{const e=document.createElement(t);Object.assign(e,a);if(h)e.innerHTML=h;return e};
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const fmt=(v,m)=>{if(v==null||isNaN(v))return'–';const cur=m&&CFG.currency?CFG.currency:'';const a=Math.abs(v);
 const s=a>=1e9?(v/1e9).toFixed(2)+'B':a>=1e6?(v/1e6).toFixed(2)+'M':a>=1e4?(v/1e3).toFixed(1)+'k':a>=100?Math.round(v).toLocaleString():(Math.round(v*100)/100).toLocaleString();return (v<0?'-':'')+cur+s.replace('-','')};
const isMoney=m=>!!m&&CFG.money.includes(m);
const state={f:{},from:'',to:'',sort:null,dir:1,page:0,q:'',metric:CFG.metrics[0]||null,grain:CFG.grain};
function agg(rows,m){if(!m)return rows.length;const xs=rows.map(r=>r[m]).filter(x=>x!=null);if(CFG.agg==='avg')return xs.length?xs.reduce((a,b)=>a+b,0)/xs.length:null;if(CFG.agg==='count')return xs.length;return xs.reduce((a,b)=>a+b,0)}
function filtered(){return DATA.filter(r=>{for(const d in state.f){if(state.f[d]&&r[d]!==state.f[d])return false}
 if(CFG.date){const v=r[CFG.date];if(state.from&&(!v||v<state.from))return false;if(state.to&&(!v||v>state.to))return false}
 if(state.q){const q=state.q.toLowerCase();if(!CFG.cols.some(c=>String(r[c]??'').toLowerCase().includes(q)))return false}return true})}
function bucket(d){if(!d)return null;if(state.grain==='day')return d;if(state.grain==='month')return d.slice(0,7);const t=new Date(d+'T00:00:00Z');const wd=(t.getUTCDay()+6)%7;t.setUTCDate(t.getUTCDate()-wd);return t.toISOString().slice(0,10)}
function buildFilters(){const f=$('#filters');
 CFG.dims.forEach(d=>{const vals=[...new Set(DATA.map(r=>r[d]).filter(v=>v!==''&&v!=null))].sort();const s=el('select');s.append(el('option',{value:''},'All'));
  vals.forEach(v=>s.append(el('option',{value:v},esc(v))));s.onchange=()=>{state.f[d]=s.value;state.page=0;render()};s.id='f_'+d;const l=el('label',{},esc(d));l.append(s);f.append(l)});
 if(CFG.date){['from','to'].forEach(k=>{const i=el('input',{type:'date'});i.value='';i.onchange=()=>{state[k]=i.value;render()};const l=el('label',{},k==='from'?'From':'To');l.append(i);f.append(l)})}
 if(CFG.metrics.length>1){const s=el('select');CFG.metrics.forEach(m=>s.append(el('option',{value:m},esc(m))));s.onchange=()=>{state.metric=s.value;render()};const l=el('label',{},'Metric');l.append(s);f.append(l)}
 if(CFG.date){const s=el('select');['day','week','month'].forEach(g=>s.append(el('option',{value:g,selected:g===state.grain},g)));s.onchange=()=>{state.grain=s.value;render()};const l=el('label',{},'Trend by');l.append(s);f.append(l)}
 const b=el('button',{},'Reset');b.onclick=()=>{state.f={};state.from=state.to='';state.q='';document.querySelectorAll('.filters select,.filters input').forEach(x=>{if(x.type==='date'||x.id.startsWith('f_'))x.value=''});render()};f.append(b)}
function tip(e,t){const d=$('#tip');if(!t){d.style.display='none';return}d.textContent=t;d.style.display='block';d.style.left=(e.clientX+12)+'px';d.style.top=(e.clientY+12)+'px'}
function lineChart(rows){const m=state.metric,map=new Map();rows.forEach(r=>{const b=bucket(r[CFG.date]);if(!b)return;if(!map.has(b))map.set(b,[]);map.get(b).push(r)});
 const pts=[...map.keys()].sort().map(k=>[k,agg(map.get(k),m)]);const W=1000,H=260,P=44;if(pts.length<1)return'<p class="sub">No dated rows.</p>';
 const ys=pts.map(p=>p[1]||0),mx=Math.max(...ys,0),mn=Math.min(...ys,0),rg=(mx-mn)||1;const x=i=>P+(pts.length===1?(W-2*P)/2:i*(W-2*P)/(pts.length-1)),y=v=>H-P+8-((v-mn)/rg)*(H-P-16);
 let g='';for(let k=0;k<=4;k++){const v=mn+rg*k/4;g+=`<line x1="${P}" x2="${W-10}" y1="${y(v)}" y2="${y(v)}" stroke="currentColor" opacity=".08"/><text x="${P-6}" y="${y(v)+4}" text-anchor="end">${fmt(v,isMoney(m))}</text>`}
 const step=Math.ceil(pts.length/10);pts.forEach((p,i)=>{if(i%step===0)g+=`<text x="${x(i)}" y="${H-6}" text-anchor="middle">${p[0]}</text>`});
 const path=pts.map((p,i)=>(i?'L':'M')+x(i).toFixed(1)+','+y(p[1]||0).toFixed(1)).join('');const area=path+`L${x(pts.length-1)},${y(mn)}L${x(0)},${y(mn)}Z`;
 const dots=pts.map((p,i)=>`<circle cx="${x(i)}" cy="${y(p[1]||0)}" r="${pts.length>60?2:3.5}" fill="var(--a)" data-t="${p[0]}: ${fmt(p[1],isMoney(m))}"/>`).join('');
 return `<svg viewBox="0 0 ${W} ${H}" width="100%" style="color:var(--ink)"><defs><linearGradient id="ga" x1="0" x2="0" y1="0" y2="1"><stop offset="0" stop-color="var(--a)" stop-opacity=".25"/><stop offset="1" stop-color="var(--a)" stop-opacity="0"/></linearGradient></defs>${g}<path d="${area}" fill="url(#ga)"/><path d="${path}" fill="none" stroke="var(--a)" stroke-width="2.5"/>${dots}</svg>`}
function bars(rows,d){const m=state.metric,map=new Map();rows.forEach(r=>{const k=r[d]===''||r[d]==null?'(blank)':r[d];if(!map.has(k))map.set(k,[]);map.get(k).push(r)});
 const items=[...map].map(([k,v])=>[k,agg(v,m)]).sort((a,b)=>(b[1]||0)-(a[1]||0));const top=items.slice(0,10),mx=Math.max(...top.map(t=>Math.abs(t[1]||0)),1);
 return top.map(([k,v])=>`<div class="bar" data-d="${esc(d)}" data-v="${esc(k)}" title="Filter to ${esc(k)}"><span class="t">${esc(k)}</span><span class="track"><span class="fill" style="width:${Math.abs(v||0)/mx*100}%;display:block"></span></span><span class="n">${fmt(v,isMoney(m))}</span></div>`).join('')+(items.length>10?`<div class="sub">+ ${items.length-10} more</div>`:'')}
function table(rows){let r=rows.slice();if(state.sort){const c=state.sort,num=CFG.numcols.includes(c);r.sort((a,b)=>{const x=a[c],y=b[c];if(x==null||x==='')return 1;if(y==null||y==='')return -1;return (num?x-y:String(x).localeCompare(String(y)))*state.dir})}
 const per=100,pages=Math.max(1,Math.ceil(r.length/per));state.page=Math.min(state.page,pages-1);const view=r.slice(state.page*per,state.page*per+per);
 const th=CFG.cols.map(c=>`<th class="${CFG.numcols.includes(c)?'num':''}" data-c="${esc(c)}">${esc(c)}${state.sort===c?(state.dir>0?' ▲':' ▼'):''}</th>`).join('');
 const tb=view.map(x=>'<tr>'+CFG.cols.map(c=>`<td class="${CFG.numcols.includes(c)?'num':''}">${x[c]==null?'':esc(CFG.numcols.includes(c)?(Math.round(x[c]*100)/100).toLocaleString():x[c])}</td>`).join('')+'</tr>').join('');
 return `<div class="tw"><table><thead><tr>${th}</tr></thead><tbody>${tb}</tbody></table></div><div class="pager"><button id="pv">‹</button>page ${state.page+1} / ${pages} · ${r.length.toLocaleString()} rows<button id="nx">›</button><button id="dl">Download filtered CSV</button></div>`}
function render(){const rows=filtered(),g=$('#grid');g.innerHTML='';
 $('#sub').textContent=`${rows.length.toLocaleString()} of ${DATA.length.toLocaleString()} rows`+(CFG.daterange?` · ${CFG.daterange}`:'')+` · ${CFG.source}`;
 const k=[['Rows',rows.length,false]];CFG.metrics.forEach(m=>k.push([(CFG.agg==='avg'?'Avg ':CFG.agg==='count'?'Count ':'Total ')+m,agg(rows,m),CFG.agg!=='count'&&isMoney(m)]));
 if(CFG.metrics[0]&&CFG.agg==='sum'&&rows.length)k.push(['Avg '+CFG.metrics[0]+' / row',agg(rows,CFG.metrics[0])/rows.length,isMoney(CFG.metrics[0])]);
 k.slice(0,4).forEach(([l,v,m])=>g.append(el('div',{className:'card kpi'},`<div class="l">${esc(l)}</div><div class="v">${fmt(v,m)}</div>`)));
 if(CFG.date)g.append(el('div',{className:'card wide'},`<h2>${esc(state.metric||'Rows')} by ${state.grain}</h2>${lineChart(rows)}`));
 CFG.dims.forEach(d=>g.append(el('div',{className:'card half'},`<h2><span>${esc(state.metric||'Rows')} by ${esc(d)}</span><span class="sub">click a bar to filter</span></h2>${bars(rows,d)}`)));
 const t=el('div',{className:'card wide'},`<h2><span>Data</span><input id="q" placeholder="Search…" value="${esc(state.q)}"></h2>${table(rows)}`);g.append(t);
 g.querySelectorAll('.bar').forEach(b=>b.onclick=()=>{const d=b.dataset.d,v=b.dataset.v==='(blank)'?'':b.dataset.v;state.f[d]=v;const s=$('#f_'+CSS.escape(d));if(s)s.value=v;render()});
 g.querySelectorAll('circle').forEach(c=>{c.onmousemove=e=>tip(e,c.dataset.t);c.onmouseleave=e=>tip(e,null)});
 g.querySelectorAll('th').forEach(h=>h.onclick=()=>{const c=h.dataset.c;state.dir=state.sort===c?-state.dir:1;state.sort=c;render()});
 $('#pv').onclick=()=>{state.page=Math.max(0,state.page-1);render()};$('#nx').onclick=()=>{state.page++;render()};
 const q=$('#q');q.oninput=()=>{state.q=q.value;state.page=0;clearTimeout(window._qt);window._qt=setTimeout(()=>{render();const n=$('#q');n.focus();n.setSelectionRange(n.value.length,n.value.length)},250)};
 $('#dl').onclick=()=>{const lines=[CFG.cols.map(c=>'"'+c.replace(/"/g,'""')+'"').join(',')].concat(rows.map(r=>CFG.cols.map(c=>'"'+String(r[c]??'').replace(/"/g,'""')+'"').join(',')));
  const a=el('a',{href:URL.createObjectURL(new Blob([lines.join('\n')],{type:'text/csv'})),download:'filtered.csv'});a.click()}}
buildFilters();render();
</script></html>"""


def cmd_build(a):
    header, rows = read_table(a.data, a.sheet)
    if not rows:
        sys.exit("No rows found")
    prof = profile(header, rows)
    d_s, m_s, dims_s = suggest(prof)
    date_col = a.date if a.date is not None else d_s
    metrics = [m for m in (a.metrics.split(",") if a.metrics else m_s) if m]
    dims = [d for d in (a.dims.split(",") if a.dims else dims_s) if d]
    for c in [date_col] + metrics + dims:
        if c and c not in header:
            sys.exit(f"column '{c}' not found. Columns: {', '.join(header)}")
    numcols = [h for h, i in prof.items() if i["type"] == "number"]
    dfmt = prof[date_col].get("format") if date_col and prof[date_col]["type"] == "date" else (detect_date_format([r[date_col] for r in rows]) if date_col else None)
    if date_col and not dfmt:
        sys.exit(f"could not read dates in '{date_col}'")
    out_rows, bad_dates = [], 0
    for r in rows:
        o = {}
        for h in header:
            v = r.get(h, "")
            if h in numcols:
                o[h] = to_num(v)
            else:
                o[h] = v
        if date_col:
            try:
                o[date_col] = datetime.strptime(str(r[date_col])[:19], dfmt).strftime("%Y-%m-%d")
            except ValueError:
                o[date_col] = None
                bad_dates += 1
        out_rows.append(o)
    ds = sorted(o[date_col] for o in out_rows if date_col and o[date_col])
    span = (datetime.fromisoformat(ds[-1]) - datetime.fromisoformat(ds[0])).days if ds else 0
    grain = a.grain or ("day" if span <= 45 else "week" if span <= 200 else "month")
    money = [m for m in (a.money.split(",") if a.money else [m for m in metrics if MONEY_RE.search(m)]) if m]
    cfg = {"money": money, "date": date_col, "metrics": metrics, "dims": dims, "agg": a.agg, "currency": a.currency, "grain": grain,
           "cols": header, "numcols": numcols, "source": Path(a.data).name,
           "daterange": f"{ds[0]} to {ds[-1]}" if ds else ""}
    if len(out_rows) > 100000:
        print(f"NOTE: {len(out_rows):,} rows - the file will be large and slower; consider aggregating first")
    data_json = json.dumps(out_rows, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    page = (PAGE.replace("__TITLE__", html.escape(a.title or Path(a.data).stem.replace("_", " ").title()))
            .replace("__CFG__", json.dumps(cfg).replace("</", "<\\/")).replace("__DATA__", data_json))
    Path(a.out).write_text(page, encoding="utf-8")
    print(f"{len(out_rows):,} rows -> {a.out} ({Path(a.out).stat().st_size / 1024:.0f} KB)")
    print(f"date: {date_col or '-'} (trend by {grain}) | metrics ({a.agg}): {', '.join(metrics) or 'row count'} | dims: {', '.join(dims) or '-'}")
    if bad_dates:
        print(f"NOTE: {bad_dates} row(s) had unreadable dates and are left out of the trend")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("profile"); p.add_argument("data"); p.add_argument("--sheet"); p.set_defaults(fn=cmd_profile)
    p = sub.add_parser("build"); p.add_argument("data"); p.add_argument("--sheet"); p.add_argument("--out", default="dashboard.html")
    p.add_argument("--title"); p.add_argument("--date"); p.add_argument("--metrics"); p.add_argument("--dims")
    p.add_argument("--agg", choices=["sum", "avg", "count"], default="sum"); p.add_argument("--currency", default="")
    p.add_argument("--money", help="metrics shown with the currency sign (default: names like revenue, sales, price, cost)")
    p.add_argument("--grain", choices=["day", "week", "month"]); p.set_defaults(fn=cmd_build)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
