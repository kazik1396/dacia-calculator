import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime, re, io, json, copy

st.set_page_config(
    page_title="Dacia Price Calculator",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
[data-testid="stSidebar"] { min-width: 280px; max-width: 280px; }
.main .block-container { padding-top: 1.2rem; padding-bottom: 1rem; max-width: 1300px; }
div[data-testid="metric-container"] {
    background: #f0f4f8; border-radius: 10px;
    padding: 10px 14px; border: 1px solid #dde3ea;
}
.stTabs [data-baseweb="tab"] { font-size: 14px; font-weight: 500; }
div[data-testid="stDataFrame"] td { font-size: 13px; }
</style>
""", unsafe_allow_html=True)

# ─── Constants ────────────────────────────────────────────────────────────────
IGNORE = {"CZE01","DADWA","EGSRC","TECH. KRIT. 26","TECH.KRIT.26"}

DEFAULT_DB = {
  "Duster": {
    "base_prices": [
      {"version":"Essential","motor":"Eco-G 120","price":441900},
      {"version":"Expression","motor":"Eco-G 120","price":481900},
      {"version":"Expression","motor":"Eco-G 120 auto","price":521900},
      {"version":"Expression","motor":"mild hybrid 140","price":527900},
      {"version":"Expression","motor":"hybrid-G 150 4x4","price":645900},
      {"version":"Expression","motor":"hybrid 155","price":600900},
      {"version":"Journey","motor":"Eco-G 120","price":510900},
      {"version":"Journey","motor":"Eco-G 120 auto","price":550900},
      {"version":"Journey","motor":"mild hybrid 140","price":556900},
      {"version":"Journey","motor":"hybrid-G 150 4x4","price":674900},
      {"version":"Journey","motor":"hybrid 155","price":629900},
      {"version":"Extreme","motor":"Eco-G 120","price":510900},
      {"version":"Extreme","motor":"Eco-G 120 auto","price":550900},
      {"version":"Extreme","motor":"mild hybrid 140","price":556900},
      {"version":"Extreme","motor":"hybrid-G 150 4x4","price":674900},
      {"version":"Extreme","motor":"hybrid 155","price":629900},
    ],
    "options": [
      {"name":"Paket Winter","price":8000},
      {"name":"Paket Winter Plus","price":12000},
      {"name":"Paket Parkování","price":12500},
      {"name":"Paket Technologie mild hybrid 140","price":14000},
      {"name":"Paket Technologie Eco-G 120 auto hybrid 155","price":15000},
      {"name":"Paket Technologie hybrid-G 150 4x4","price":15000},
      {"name":"Dojezdová rezerva","price":4000},
      {"name":"Multimediální systém Media Nav Live","price":12500},
      {"name":"Disky kol 18 Tagasan","price":6500},
      {"name":"Bez dvojitého dna zavazadlového prostoru","price":0},
      {"name":"Rezervní kolo","price":0},
    ],
    "colours": [
      {"name":"bílá Glacier","price":0},
      {"name":"černá Narcé","price":15900},
      {"name":"hnědá Terracotta","price":15900},
      {"name":"zelená Cèdre","price":15900},
      {"name":"béžová Sandstone","price":15900},
      {"name":"zelená Dusty","price":15900},
      {"name":"šedá Schiste","price":15900},
    ],
  },
  "Bigster": {
    "base_prices": [
      {"version":"Essential","motor":"mild hybrid 140","price":556900},
      {"version":"Essential","motor":"mild hybrid-G 140","price":556900},
      {"version":"Expression","motor":"mild hybrid 140","price":589900},
      {"version":"Expression","motor":"mild hybrid-G 140","price":589900},
      {"version":"Expression","motor":"hybrid-G 150 4x4","price":699900},
      {"version":"Expression","motor":"hybrid 155","price":672900},
      {"version":"Journey","motor":"mild hybrid 140","price":640900},
      {"version":"Journey","motor":"mild hybrid-G 140","price":640900},
      {"version":"Journey","motor":"hybrid-G 150 4x4","price":750900},
      {"version":"Journey","motor":"hybrid 155","price":723900},
      {"version":"Extreme","motor":"mild hybrid 140","price":640900},
      {"version":"Extreme","motor":"mild hybrid-G 140","price":640900},
      {"version":"Extreme","motor":"hybrid-G 150 4x4","price":750900},
      {"version":"Extreme","motor":"hybrid 155","price":723900},
    ],
    "options": [
      {"name":"Paket Easy","price":15000},
      {"name":"Paket Parkování","price":12500},
      {"name":"Paket Winter Plus","price":12500},
      {"name":"Paket Winter","price":8000},
      {"name":"Dojezdové rezervní kolo","price":5000},
      {"name":"Rezerva","price":5000},
      {"name":"Disky kol 19 RASAN","price":8000},
      {"name":"Panoramatické střešní okno","price":25000},
      {"name":"Dvoubarevné provedení","price":8000},
      {"name":"Elektrické ovládání víka zavazadlového","price":7500},
      {"name":"Multimediální systém Media Nav Live","price":12500},
    ],
    "colours": [
      {"name":"bílá Glacier","price":0},
      {"name":"černá Nacré","price":16900},
      {"name":"šedá Schiste","price":16900},
      {"name":"hnědá Terracotta","price":16900},
      {"name":"zelená Cèdre","price":16900},
      {"name":"modrá Indigo","price":16900},
    ],
  },
  "Jogger": {
    "base_prices": [
      {"version":"Essential","motor":"Eco-G 120 5 míst","price":425500},
      {"version":"Expression","motor":"Eco-G 120 5 míst","price":445000},
      {"version":"Expression","motor":"TCe 110 5 míst","price":467500},
      {"version":"Expression","motor":"hybrid 155 5 míst","price":569000},
      {"version":"Extreme","motor":"Eco-G 120 5 míst","price":480500},
      {"version":"Extreme","motor":"TCe 110 5 míst","price":503000},
      {"version":"Extreme","motor":"Eco-G 120 auto 5 míst","price":520500},
      {"version":"Extreme","motor":"hybrid 155 5 míst","price":604500},
      {"version":"Journey","motor":"TCe 110 5 míst","price":515500},
      {"version":"Journey","motor":"Eco-G 120 auto 5 míst","price":533000},
      {"version":"Journey","motor":"hybrid 155 5 míst","price":617000},
      {"version":"Essential","motor":"Eco-G 120 7 míst","price":455500},
      {"version":"Expression","motor":"Eco-G 120 7 míst","price":475000},
      {"version":"Expression","motor":"TCe 110 7 míst","price":497500},
      {"version":"Expression","motor":"hybrid 155 7 míst","price":599000},
      {"version":"Extreme","motor":"Eco-G 120 7 míst","price":510500},
      {"version":"Extreme","motor":"TCe 110 7 míst","price":533000},
      {"version":"Extreme","motor":"Eco-G 120 auto 7 míst","price":550500},
      {"version":"Extreme","motor":"hybrid 155 7 míst","price":634500},
      {"version":"Journey","motor":"TCe 110 7 míst","price":545500},
      {"version":"Journey","motor":"Eco-G 120 auto 7 míst","price":563000},
      {"version":"Journey","motor":"hybrid 155 7 míst","price":647000},
    ],
    "options": [
      {"name":"Paket Winter","price":8000},
      {"name":"Paket Easy","price":8000},
      {"name":"Paket Komfort hybrid 155","price":10000},
      {"name":"Paket Komfort","price":12000},
      {"name":"Rezervní kolo","price":4000},
      {"name":"Rezerva","price":4000},
      {"name":"Vyhřívaná přední sedadla","price":5000},
      {"name":"Multimediální systém Media Nav Live","price":8000},
    ],
    "colours": [
      {"name":"bílá Glacier","price":0},
      {"name":"šedá Urban","price":15900},
      {"name":"černá Nacré","price":15900},
      {"name":"šedá Schiste","price":15900},
      {"name":"zelená Cèdre","price":15900},
      {"name":"hnědá Terracotta","price":15900},
      {"name":"béžová Sandstone","price":15900},
    ],
  },
}

# ─── Matching ─────────────────────────────────────────────────────────────────
def norm(s):
    return str(s or "").lower().replace("-"," ").replace("_"," ").replace("/"," ").strip()

def skip(opt):
    return opt.upper().strip() in IGNORE or norm(opt) in {"tech. krit. 26","tech krit 26"}

def find_mdb(model, db):
    mn = norm(model)
    for k,v in db.items():
        if norm(k) in mn or mn in norm(k): return v
    return None

def find_base(mdb, ver):
    vn = norm(ver)
    trims = ["essential","expression","journey","extreme"]
    trim, motor = "", vn
    for t in trims:
        if vn.startswith(t): trim, motor = t, vn[len(t):].strip(); break
    best, bs = None, -1
    for bp in mdb["base_prices"]:
        bv, bm = norm(bp["version"]), norm(bp["motor"])
        s = 0
        if trim and bv == trim: s += 4
        elif trim and trim in bv: s += 2
        mw  = [w for w in motor.split() if len(w)>1]
        bmw = [w for w in bm.split()    if len(w)>1]
        s  += sum(1 for w in mw if w in bmw)*2
        sm, bsm = re.search(r"(\d) míst", motor), re.search(r"(\d) míst", bm)
        if sm and bsm: s += 3 if sm.group(1)==bsm.group(1) else -5
        if s > bs: bs, best = s, bp
    return best if bs >= 3 else None

def find_opt(mdb, name):
    on = norm(name)
    for op in mdb["options"]:
        if on == norm(op["name"]): return op
    best, bs = None, 0
    for op in mdb["options"]:
        words = [w for w in on.split() if len(w)>3]
        if not words: continue
        s = sum(1 for w in words if w in norm(op["name"]))/len(words)
        if s > bs: bs, best = s, op
    return best if bs > 0.45 else None

def find_col(mdb, name):
    if not name: return None
    cn = norm(name)
    for c in mdb["colours"]:
        if cn == norm(c["name"]): return c
    best, bs = None, 0
    for c in mdb["colours"]:
        words = [w for w in cn.split() if len(w)>2]
        if not words: continue
        s = sum(1 for w in words if w in norm(c["name"]))/len(words)
        if s > bs: bs, best = s, c
    return best if bs > 0.4 else None

def calc_row(car, db):
    mdb = find_mdb(car["model"], db)
    bp  = find_base(mdb, car["version"]) if mdb else None
    bkd, total, status = [], 0, "OK"
    if bp:
        bkd.append(f"Base {bp['version']} {bp['motor']}: {bp['price']:,} Kč")
        total += bp["price"]
    else:
        bkd.append(f"⚠ Base NOT FOUND: {car['version']}")
        status = "NOT FOUND"
    missing = []
    for opt in car["options"]:
        if skip(opt): continue
        op = find_opt(mdb, opt) if mdb else None
        if op:
            if op["price"]>0: bkd.append(f"{opt}: {op['price']:,} Kč"); total += op["price"]
        else:
            missing.append(opt)
            if status=="OK": status="PARTIAL"
    col = find_col(mdb, car["colour"]) if mdb else None
    if col:
        if col["price"]>0: bkd.append(f"Color {col['name']}: {col['price']:,} Kč"); total += col["price"]
    elif car["colour"]:
        bkd.append(f"⚠ Color not found: {car['colour']}")
        if status=="OK": status="PARTIAL"
    if missing: bkd.append(f"⚠ Unmatched: {', '.join(missing)}")
    return {**car, "list_price": total if status!="NOT FOUND" else None,
            "breakdown": " | ".join(bkd), "status": status}

def read_xlsx(file):
    wb  = openpyxl.load_workbook(io.BytesIO(file.read()))
    ws  = wb[wb.sheetnames[0]]
    raw = [list(r) for r in ws.iter_rows(values_only=True)]
    hi  = next((i for i,r in enumerate(raw) if r[0]=="VIN"), 0)
    out = []
    for r in raw[hi+1:]:
        if not r[0] or not str(r[0]).startswith("UU"): continue
        opts = [o.strip() for o in str(r[4] or "").split(",") if o.strip()]
        avail = r[1].strftime("%Y-%m-%d") if isinstance(r[1], datetime.datetime) else str(r[1] or "")
        out.append({"vin":r[0],"avail":avail,"model":str(r[2] or ""),
                    "version":str(r[3] or ""),"options":opts,"colour":str(r[5] or "")})
    return out

def make_xlsx(results):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "List Prices"
    hf   = Font(name="Arial",bold=True,color="FFFFFF",size=10)
    hfil = PatternFill("solid",start_color="1F4E79")
    okf  = PatternFill("solid",start_color="E2EFDA")
    wnf  = PatternFill("solid",start_color="FFF2CC")
    erf  = PatternFill("solid",start_color="FCE4D6")
    thin = Border(left=Side(style="thin",color="D0D0D0"),right=Side(style="thin",color="D0D0D0"),
                  top=Side(style="thin",color="D0D0D0"),bottom=Side(style="thin",color="D0D0D0"))
    ctr  = Alignment(horizontal="center",vertical="center")
    wrp  = Alignment(wrap_text=True,vertical="top")
    hdrs = ["VIN","Availability","Model","Version","Options","Colour","List Price (Kč)","Status","Breakdown"]
    ws.append(hdrs)
    for ci,_ in enumerate(hdrs,1):
        c=ws.cell(1,ci); c.font=hf; c.fill=hfil; c.alignment=ctr; c.border=thin
    for r in results:
        opts_c = [o for o in r["options"] if not skip(o)]
        ws.append([r["vin"],r["avail"],r["model"],r["version"],", ".join(opts_c),
                   r["colour"], r["list_price"] or "", r["status"], r["breakdown"]])
        ri = ws.max_row
        fill = okf if r["status"]=="OK" else (wnf if r["status"]=="PARTIAL" else erf)
        for ci in range(1,10):
            c=ws.cell(ri,ci); c.border=thin; c.font=Font(name="Arial",size=10)
            c.alignment = ctr if ci in (1,2,3,4,6,8) else (wrp if ci in (5,9) else Alignment(horizontal="right"))
        ws.cell(ri,7).font=Font(name="Arial",size=10,bold=True)
        if r["list_price"]: ws.cell(ri,7).number_format="#,##0"
        ws.cell(ri,8).fill=fill
    for i,w in enumerate([20,12,10,30,35,16,16,12,70],1):
        ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes="A2"
    ws2=wb.create_sheet("Summary")
    ok_c=sum(1 for r in results if r["status"]=="OK")
    wn_c=sum(1 for r in results if r["status"]=="PARTIAL")
    er_c=sum(1 for r in results if r["status"]=="NOT FOUND")
    tv=sum(r["list_price"] for r in results if r["list_price"])
    for row in [["Total vehicles",len(results)],["OK",ok_c],["Partial",wn_c],
                ["Not found",er_c],["Total stock value (Kč)",tv],
                ["Avg list price (Kč)",round(tv/len(results)) if results else 0]]:
        ws2.append(row); ws2.cell(ws2.max_row,1).font=Font(name="Arial",bold=True,size=10)
    ws2.column_dimensions["A"].width=30; ws2.column_dimensions["B"].width=20
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

# ─── Session state ────────────────────────────────────────────────────────────
if "db"      not in st.session_state: st.session_state.db      = copy.deepcopy(DEFAULT_DB)
if "stock"   not in st.session_state: st.session_state.stock   = []
if "results" not in st.session_state: st.session_state.results = []

db = st.session_state.db

# ─── Sidebar ──────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🚗 Dacia Price Calculator")
    st.markdown("---")

    st.markdown("### 1 — Upload stock Excel")
    xlsx = st.file_uploader("", type=["xlsx","xls"], label_visibility="collapsed")
    if xlsx:
        try:
            st.session_state.stock = read_xlsx(xlsx)
            st.success(f"✅ {len(st.session_state.stock)} vehicles loaded")
        except Exception as e:
            st.error(f"Error: {e}")

    st.markdown("### 2 — Calculate")
    calc_disabled = len(st.session_state.stock) == 0
    if st.button("▶  Calculate list prices", type="primary",
                 use_container_width=True, disabled=calc_disabled):
        with st.spinner("Calculating…"):
            st.session_state.results = [calc_row(c, db) for c in st.session_state.stock]
        st.rerun()

    if st.session_state.results:
        r = st.session_state.results
        ok   = sum(1 for x in r if x["status"]=="OK")
        warn = sum(1 for x in r if x["status"]=="PARTIAL")
        err  = sum(1 for x in r if x["status"]=="NOT FOUND")
        st.caption(f"✅ {ok} OK · ⚠️ {warn} partial · ❌ {err} not found")

    st.markdown("### 3 — Export")
    if st.session_state.results:
        xlsx_bytes = make_xlsx(st.session_state.results)
        st.download_button(
            "⬇  Download Excel",
            data=xlsx_bytes,
            file_name="dacia_list_prices.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    else:
        st.button("⬇  Download Excel", disabled=True, use_container_width=True)

    st.markdown("---")
    st.markdown("**Price DB** (valid 12.2.2026)")
    for m, v in db.items():
        st.caption(f"• {m}: {len(v['base_prices'])} prices, {len(v['options'])} options")

# ─── Main tabs ────────────────────────────────────────────────────────────────
tab_res, tab_edit, tab_about = st.tabs(["📊 Results", "✏️ Edit prices", "ℹ️ About"])

# ── TAB: Results ──────────────────────────────────────────────────────────────
with tab_res:
    if not st.session_state.results:
        st.info("👈 Upload an Excel file in the sidebar, then click **Calculate list prices**.")
    else:
        results = st.session_state.results
        ok_c  = sum(1 for r in results if r["status"]=="OK")
        wn_c  = sum(1 for r in results if r["status"]=="PARTIAL")
        er_c  = sum(1 for r in results if r["status"]=="NOT FOUND")
        tv    = sum(r["list_price"] for r in results if r["list_price"])
        avg   = round(tv/len(results)) if results else 0

        c1,c2,c3,c4,c5,c6 = st.columns(6)
        c1.metric("Total",        len(results))
        c2.metric("✅ OK",         ok_c)
        c3.metric("⚠️ Partial",   wn_c)
        c4.metric("❌ Not found", er_c)
        c5.metric("Stock value",  f"{tv:,} Kč")
        c6.metric("Avg price",    f"{avg:,} Kč")

        st.markdown("---")

        # Filters
        fc1, fc2, fc3 = st.columns([2,2,3])
        models   = ["All"] + sorted(set(r["model"] for r in results))
        f_model  = fc1.selectbox("Model",  models,  key="f_model")
        f_status = fc2.selectbox("Status", ["All","OK","PARTIAL","NOT FOUND"], key="f_status")
        f_search = fc3.text_input("Search (VIN, version, colour…)", key="f_search")

        filtered = results
        if f_model  != "All": filtered = [r for r in filtered if r["model"]==f_model]
        if f_status != "All": filtered = [r for r in filtered if r["status"]==f_status]
        if f_search:
            q = f_search.lower()
            filtered = [r for r in filtered if q in (r["vin"] or "").lower()
                        or q in (r["version"] or "").lower()
                        or q in (r["colour"] or "").lower()]

        rows = []
        for r in filtered:
            opts = [o for o in r["options"] if not skip(o)]
            rows.append({
                "VIN":        r["vin"],
                "Model":      r["model"],
                "Version":    r["version"],
                "Colour":     r["colour"],
                "Options":    ", ".join(opts),
                "List price": f"{r['list_price']:,} Kč" if r["list_price"] else "—",
                "Status":     r["status"],
            })

        if rows:
            df = pd.DataFrame(rows)

            def row_color(row):
                if row["Status"] == "OK":       return ["background-color:#dcfce7"]*len(row)
                if row["Status"] == "PARTIAL":  return ["background-color:#fef9c3"]*len(row)
                return ["background-color:#fee2e2"]*len(row)

            st.dataframe(
                df.style.apply(row_color, axis=1),
                use_container_width=True,
                height=480,
                column_config={
                    "VIN":        st.column_config.TextColumn(width=160),
                    "Model":      st.column_config.TextColumn(width=90),
                    "Version":    st.column_config.TextColumn(width=200),
                    "Colour":     st.column_config.TextColumn(width=130),
                    "Options":    st.column_config.TextColumn(width=220),
                    "List price": st.column_config.TextColumn(width=120),
                    "Status":     st.column_config.TextColumn(width=100),
                },
            )
            st.caption(f"Showing {len(filtered)} of {len(results)} vehicles")

            # Breakdown expander
            with st.expander("🔍 Price breakdown (click a row above, then expand here)"):
                sel_vin = st.selectbox("Select VIN", [r["vin"] for r in filtered], key="sel_vin")
                row = next((r for r in filtered if r["vin"]==sel_vin), None)
                if row:
                    parts = row["breakdown"].split(" | ")
                    for p in parts:
                        icon = "✅" if "⚠" not in p else "⚠️"
                        st.markdown(f"{icon} {p}")

# ── TAB: Edit prices ──────────────────────────────────────────────────────────
with tab_edit:
    st.markdown("Edit any price below. Changes apply on the next calculation.")
    col_reset, _ = st.columns([2,6])
    if col_reset.button("↺  Reset to defaults"):
        st.session_state.db = copy.deepcopy(DEFAULT_DB)
        st.rerun()

    for model_name in db:
        with st.expander(f"🚗 **{model_name}**", expanded=False):
            t1, t2, t3 = st.tabs(["Base prices","Options & packages","Colours"])

            with t1:
                for i, bp in enumerate(db[model_name]["base_prices"]):
                    c1,c2,c3 = st.columns([3,3,2])
                    c1.text_input("Version", bp["version"], disabled=True,
                                  key=f"bpv_{model_name}_{i}")
                    c2.text_input("Motor",   bp["motor"],   disabled=True,
                                  key=f"bpm_{model_name}_{i}")
                    new_p = c3.number_input("Price (Kč)", value=bp["price"], step=100,
                                            key=f"bpp_{model_name}_{i}", min_value=0)
                    db[model_name]["base_prices"][i]["price"] = new_p

            with t2:
                for i, op in enumerate(db[model_name]["options"]):
                    c1,c2 = st.columns([5,2])
                    c1.text_input("Option", op["name"], disabled=True,
                                  key=f"opn_{model_name}_{i}")
                    new_p = c2.number_input("Price (Kč)", value=op["price"], step=100,
                                            key=f"opp_{model_name}_{i}", min_value=0)
                    db[model_name]["options"][i]["price"] = new_p

            with t3:
                for i, cl in enumerate(db[model_name]["colours"]):
                    c1,c2 = st.columns([5,2])
                    c1.text_input("Colour", cl["name"], disabled=True,
                                  key=f"cln_{model_name}_{i}")
                    new_p = c2.number_input("Price (Kč)", value=cl["price"], step=100,
                                            key=f"clp_{model_name}_{i}", min_value=0)
                    db[model_name]["colours"][i]["price"] = new_p

# ── TAB: About ────────────────────────────────────────────────────────────────
with tab_about:
    st.markdown("""
    ### How it works

    1. **Upload** your Excel stock file (standard Dacia mix models format — VIN, Model, Version, Options, Colour)
    2. **Calculate** — matches each vehicle's trim + motor to a base price, adds options and colour surcharge
    3. **Review** results — 🟢 green = fully matched, 🟡 yellow = partial (some options not found), 🔴 red = not found
    4. **Download** formatted Excel with full per-vehicle breakdown

    ---

    ### Supported models (prices valid from 12.2.2026)

    | Model | Base prices | Motor options |
    |-------|------------|---------------|
    | **Duster**  | 16 combinations | Eco-G 120, Eco-G 120 auto, mild hybrid 140, hybrid-G 150 4x4, hybrid 155 |
    | **Bigster** | 14 combinations | mild hybrid 140, mild hybrid-G 140, hybrid-G 150 4x4, hybrid 155 |
    | **Jogger**  | 22 combinations | Eco-G 120, TCe 110, Eco-G 120 auto, hybrid 155 · 5 and 7 seat variants |

    ---

    ### Ignored option codes
    Treated as standard CZ equipment (price = 0), never added to total:
    `CZE01` · `DADWA` · `EGSRC` · `tech. krit. 26`

    ---

    ### Updating prices
    Go to **✏️ Edit prices** tab → change any value → click **Calculate** again.
    Use **Reset to defaults** to revert all changes.
    """)
