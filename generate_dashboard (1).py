import pandas as pd
import json, base64
from datetime import datetime

# ═══════════════════════════════════════════════════════════════════
#  CONFIGURATION — update these two lines for every new batch
# ═══════════════════════════════════════════════════════════════════
EXCEL_FILE = "Tech_Batch_9_Leaderboard.xlsx"   # ← change for new batch
BATCH_NAME = "Batch 9"                          # ← change for new batch
# ═══════════════════════════════════════════════════════════════════

LOGO = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 110">
  <ellipse cx="38" cy="72" rx="34" ry="13" transform="rotate(-42 38 72)" fill="#3a6ec8"/>
  <ellipse cx="82" cy="72" rx="34" ry="13" transform="rotate(42 82 72)" fill="#e02b2b"/>
  <ellipse cx="60" cy="30" rx="20" ry="11" fill="#5c1f2e"/>
</svg>"""
LOGO_B64 = "data:image/svg+xml;base64," + base64.b64encode(LOGO.encode()).decode()

# ── READ SHEETS ────────────────────────────────────────────────────
cs_raw = pd.read_excel(EXCEL_FILE, sheet_name="Consolidated_Scores", skiprows=2)
cs_raw.columns = ["SNo","Team","EmpID","Name","Attendance","Task","Assessment",
                  "PublicSpeaking","AboveAndBeyond","Elevate","Mimo"]
cs = cs_raw.dropna(subset=["Name"]).copy()
cs = cs[cs["Name"].str.strip() != ""].reset_index(drop=True)
cs["Team"] = cs["Team"].ffill().fillna("No Team")
for col in ["Task","Assessment","PublicSpeaking","AboveAndBeyond","Elevate","Mimo"]:
    cs[col] = pd.to_numeric(cs[col], errors="coerce").fillna(0)
cs["Total"] = cs[["Task","Assessment","PublicSpeaking","AboveAndBeyond","Elevate","Mimo"]].sum(axis=1)
cs = cs.sort_values("Total", ascending=False).reset_index(drop=True)
cs["Rank"] = cs.index + 1

att_raw = pd.read_excel(EXCEL_FILE, sheet_name="Attendance")
att = att_raw[["Employee Name","Attendance %",
               "Total No.of.Days in Learning labs",
               "Total No.of.Days present"]].copy()
att.columns = ["Name","AttPct","TotalDays","PresentDays"]
att = att.dropna(subset=["Name"])
att = att[pd.to_numeric(att["TotalDays"], errors="coerce").notna()].copy()
for c in ["AttPct","TotalDays","PresentDays"]:
    att[c] = pd.to_numeric(att[c], errors="coerce").fillna(0)

tc_raw = pd.read_excel(EXCEL_FILE, sheet_name="Task_Completion", skiprows=1)
tcc = list(tc_raw.columns)
tc = tc_raw[[tcc[1],tcc[2],tcc[3]]].dropna(subset=[tcc[2]]).copy()
tc.columns = ["EmpID","Name","Score"]
tc = tc[pd.to_numeric(tc["Score"], errors="coerce").notna()].copy()
tc["Score"] = pd.to_numeric(tc["Score"], errors="coerce").fillna(0)
tc = tc.sort_values("Score", ascending=False).reset_index(drop=True)

asmt_raw = pd.read_excel(EXCEL_FILE, sheet_name="Assessment", skiprows=1)
ac = list(asmt_raw.columns)
asmt = asmt_raw[[ac[1],ac[2],ac[3]]].dropna(subset=[ac[2]]).copy()
asmt.columns = ["EmpID","Name","Score"]
asmt = asmt[pd.to_numeric(asmt["Score"], errors="coerce").notna()].copy()
asmt["Score"] = pd.to_numeric(asmt["Score"], errors="coerce").fillna(0)
asmt = asmt.sort_values("Score", ascending=False).reset_index(drop=True)

ps_raw = pd.read_excel(EXCEL_FILE, sheet_name="Public_Speaking", skiprows=2)
pc = list(ps_raw.columns)
ps = ps_raw[[pc[1],pc[2],pc[3]]].dropna(subset=[pc[2]]).copy()
ps.columns = ["EmpID","Name","Score"]
ps = ps[pd.to_numeric(ps["Score"], errors="coerce").notna()].copy()
ps["Score"] = pd.to_numeric(ps["Score"], errors="coerce").fillna(0)
ps = ps.sort_values("Score", ascending=False).reset_index(drop=True)

ab_raw = pd.read_excel(EXCEL_FILE, sheet_name="Above & Beyond", skiprows=1)
ab = ab_raw[["Unnamed: 2","Overall Score","Unnamed: 4","Unnamed: 5","Unnamed: 6","Unnamed: 7"]].copy()
ab.columns = ["Name","Score","P1","S1","P2","S2"]
ab = ab.dropna(subset=["Name"])
ab = ab[pd.to_numeric(ab["Score"], errors="coerce").notna()].copy()
ab["Score"] = pd.to_numeric(ab["Score"], errors="coerce").fillna(0)
ab = ab.sort_values("Score", ascending=False).reset_index(drop=True)

elv_raw = pd.read_excel(EXCEL_FILE, sheet_name="Elevate", skiprows=1)
elv = elv_raw.iloc[:,[2,3]].copy()
elv.columns = ["Name","Days"]
elv = elv.dropna(subset=["Name"])
elv = elv[pd.to_numeric(elv["Days"], errors="coerce").notna()].copy()
elv["Days"] = pd.to_numeric(elv["Days"], errors="coerce").fillna(0)
elv = elv.sort_values("Days", ascending=False).reset_index(drop=True)
max_elv = int(elv_raw.columns[3]) if str(elv_raw.columns[3]).isdigit() else 56

mimo_raw = pd.read_excel(EXCEL_FILE, sheet_name="Mimo_Coding_Streak", skiprows=1)
mimo = mimo_raw.iloc[:,[2,3]].copy()
mimo.columns = ["Name","Score"]
mimo = mimo.dropna(subset=["Name"])
mimo = mimo[pd.to_numeric(mimo["Score"], errors="coerce").notna()].copy()
mimo["Score"] = pd.to_numeric(mimo["Score"], errors="coerce").fillna(0)

# ── ANALYSIS ENGINE ────────────────────────────────────────────────
total_p   = len(cs)
top_name  = cs.iloc[0]["Name"]
avg_total = float(cs["Total"].mean())
p75       = float(cs["Total"].quantile(0.75))
p25       = float(cs["Total"].quantile(0.25))
has_teams = cs["Team"].nunique() > 1 and not (cs["Team"]=="No Team").all()

CAT_MAX = {"Task Completion":1750,"Assessment":515,"Public Speaking":14000,
           "Above & Beyond":1000,"Elevate":max_elv,"Mimo Coding":20}
cat_avgs = {"Task Completion":float(cs["Task"].mean()),
            "Assessment":float(cs["Assessment"].mean()),
            "Public Speaking":float(cs["PublicSpeaking"].mean()),
            "Above & Beyond":float(cs["AboveAndBeyond"].mean()),
            "Elevate":float(cs["Elevate"].mean()),
            "Mimo Coding":float(cs["Mimo"].mean())}
cat_pcts = {k:round(cat_avgs[k]/CAT_MAX[k]*100,1) for k in cat_avgs}
weakest   = min(cat_pcts, key=cat_pcts.get)
strongest = max(cat_pcts, key=cat_pcts.get)
top_perf  = cs[cs["Total"]>=p75]["Name"].tolist()
need_sup  = cs[cs["Total"]<=p25]["Name"].tolist()

def analyse(row):
    pcts = {
        "Task Completion": round(float(row["Task"])/1750*100,1),
        "Assessment":      round(float(row["Assessment"])/515*100,1),
        "Public Speaking": round(float(row["PublicSpeaking"])/14000*100,1),
        "Above & Beyond":  round(float(row["AboveAndBeyond"])/1000*100,1),
        "Elevate":         round(float(row["Elevate"])/max_elv*100,1),
        "Mimo Coding":     round(float(row["Mimo"])/20*100,1),
    }
    strong = max(pcts, key=pcts.get)
    weak   = min(pcts, key=pcts.get)
    vs_top = round(float(row["Total"])/float(cs["Total"].max())*100,1)
    vs_avg = round((float(row["Total"])-avg_total)/avg_total*100,1)
    if float(row["Total"])>=p75:        tier,tc="Top Performer","#0e6b3a"
    elif float(row["Total"])>=avg_total:tier,tc="Above Average","#1a4a8a"
    elif float(row["Total"])>=p25:      tier,tc="On Track","#7a5200"
    else:                               tier,tc="Needs Support","#8a1a1a"
    obs,recs=[],[]
    if pcts["Task Completion"]>=95: obs.append("Excellent task execution — all assignments completed consistently")
    elif pcts["Task Completion"]<70: obs.append("Task completion is below expected levels"); recs.append("Prioritise pending tasks; pair with a buddy for accountability")
    if pcts["Public Speaking"]>=85: obs.append("Strong public speaker — well above batch average")
    elif pcts["Public Speaking"]<70: obs.append("Public speaking scores have room to grow"); recs.append("Practise structured 3-minute talks daily and seek peer feedback")
    if pcts["Assessment"]>=70: obs.append("Sharp in assessments — strong conceptual grasp demonstrated")
    elif pcts["Assessment"]<35: obs.append("Assessment scores are significantly low"); recs.append("Revisit core concepts; attempt daily practice quizzes")
    if pcts["Above & Beyond"]==0: obs.append("No above & beyond contribution recorded yet"); recs.append("Consider pitching a small internal project or knowledge tool")
    elif pcts["Above & Beyond"]>=50: obs.append("Strong initiative — meaningful projects contributed beyond requirements")
    if pcts["Elevate"]>=95: obs.append("Perfect Elevate streak — exemplary consistency and discipline")
    elif pcts["Elevate"]<80: obs.append("Elevate streak has gaps — consistency can improve"); recs.append("Set a daily reminder to complete Elevate activities")
    if not obs: obs.append("Consistent performer across all skill areas")
    if not recs: recs.append("Maintain current momentum and support peers where possible")
    return {"strong":strong,"weak":weak,"strongPct":pcts[strong],"weakPct":pcts[weak],
            "tier":tier,"tierColor":tc,"vsTop":vs_top,"vsAvg":vs_avg,
            "catPcts":pcts,"observations":obs[:3],"recommendations":recs[:2]}

def sv(v):
    s=str(v); return "" if s in ["nan","NaT","None","Not Applicable"] else s

# ── JSON PAYLOADS ──────────────────────────────────────────────────
main_j = json.dumps([{
    "rank":int(r["Rank"]),"name":str(r["Name"]),"team":str(r["Team"]),
    "total":round(float(r["Total"]),1),"task":round(float(r["Task"]),1),
    "assessment":round(float(r["Assessment"]),1),
    "publicSpeaking":round(float(r["PublicSpeaking"]),1),
    "aboveAndBeyond":round(float(r["AboveAndBeyond"]),1),
    "elevate":round(float(r["Elevate"]),1),"mimo":round(float(r["Mimo"]),1),
    "analysis":analyse(r)
} for _,r in cs.iterrows()])

att_j  = json.dumps([{"name":str(r["Name"]),"pct":round(float(r["AttPct"])*100 if float(r["AttPct"])<=1 else float(r["AttPct"]),1),"present":int(r["PresentDays"]),"total":int(r["TotalDays"])} for _,r in att.iterrows()])
task_j = json.dumps([{"name":str(r["Name"]),"score":round(float(r["Score"]),1)} for _,r in tc.iterrows()])
asmt_j = json.dumps([{"name":str(r["Name"]),"score":round(float(r["Score"]),1)} for _,r in asmt.iterrows()])
ps_j   = json.dumps([{"name":str(r["Name"]),"score":round(float(r["Score"]),1)} for _,r in ps.iterrows()])
ab_j   = json.dumps([{"name":str(r["Name"]),"score":round(float(r["Score"]),1),"p1":sv(r["P1"])or"—","p2":sv(r["P2"])or"—"} for _,r in ab.iterrows()])
elv_j  = json.dumps([{"name":str(r["Name"]),"days":int(r["Days"]),"pct":round(float(r["Days"])/max_elv*100,1)} for _,r in elv.iterrows()])
mimo_j = json.dumps([{"name":str(r["Name"]),"score":round(float(r["Score"]),1)} for _,r in mimo.iterrows()])
team_j = json.dumps([{"team":str(t),"count":int(len(g)),"avgTotal":round(float(g["Total"].mean()),1),"topMember":str(g.iloc[0]["Name"]),"avgTask":round(float(g["Task"].mean()),1),"avgPS":round(float(g["PublicSpeaking"].mean()),1)} for t,g in cs.groupby("Team")] if has_teams else [])
ana_j  = json.dumps({"topPerformers":top_perf,"supportNeeded":need_sup,"weakestCat":weakest,"strongestCat":strongest,"weakestPct":cat_pcts[weakest],"strongestPct":cat_pcts[strongest],"catPcts":cat_pcts,"avgTotal":round(avg_total,1),"hasTeams":has_teams,"maxElevateDays":max_elv,"totalParticipants":total_p,"topName":top_name,"batchName":BATCH_NAME})

gen = datetime.now().strftime("%d %b %Y, %I:%M %p")

HTML = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Agilisium — {BATCH_NAME} Performance Dashboard</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
/* ── RESET & BASE ── */
*{{box-sizing:border-box;margin:0;padding:0}}
html{{font-size:14px}}
body{{font-family:'Segoe UI',-apple-system,BlinkMacSystemFont,sans-serif;background:#f0f2f7;color:#1a1e2e;min-height:100vh}}
/* ── LAYOUT ── */
.layout{{display:flex;min-height:100vh}}
/* ── SIDEBAR ── */
.sidebar{{width:230px;background:#ffffff;border-right:1px solid #dde1f0;display:flex;flex-direction:column;position:fixed;top:0;left:0;height:100vh;z-index:100;box-shadow:2px 0 8px rgba(58,110,200,.06)}}
.sidebar-brand{{padding:20px 18px 16px;border-bottom:1px solid #dde1f0}}
.brand-row{{display:flex;align-items:center;gap:10px;margin-bottom:6px}}
.brand-logo{{width:34px;height:34px;flex-shrink:0}}
.brand-name{{font-size:17px;font-weight:800;color:#3a6ec8;letter-spacing:-.4px;line-height:1}}
.brand-name span{{color:#e02b2b}}
.brand-tagline{{font-size:10px;color:#8890a8;letter-spacing:.02em;margin-left:44px}}
.batch-tag{{display:inline-flex;align-items:center;gap:5px;margin:10px 0 0 0;background:linear-gradient(135deg,#3a6ec8,#e02b2b);color:#fff;font-size:10px;font-weight:700;padding:3px 10px 3px 8px;border-radius:99px;letter-spacing:.05em}}
.batch-dot{{width:6px;height:6px;background:#fff;border-radius:50%;opacity:.8}}
.sidebar-nav{{flex:1;overflow-y:auto;padding:10px 0}}
.nav-section{{font-size:9px;font-weight:700;color:#b0b8cc;text-transform:uppercase;letter-spacing:.1em;padding:14px 18px 5px}}
.nav-item{{display:flex;align-items:center;gap:10px;padding:9px 18px;cursor:pointer;color:#4a5070;font-size:13px;font-weight:500;border-left:3px solid transparent;transition:all .15s;text-decoration:none;user-select:none}}
.nav-item:hover{{background:#f0f4ff;color:#3a6ec8;border-left-color:#c8d8f8}}
.nav-item.active{{background:#eef3ff;color:#3a6ec8;border-left-color:#3a6ec8;font-weight:600}}
.nav-icon{{font-size:15px;width:20px;text-align:center;flex-shrink:0}}
.sidebar-footer{{padding:14px 18px;border-top:1px solid #dde1f0;font-size:10px;color:#b0b8cc;line-height:1.5}}
/* ── MAIN ── */
.main{{margin-left:230px;flex:1;display:flex;flex-direction:column;min-height:100vh}}
/* ── TOPBAR ── */
.topbar{{background:#ffffff;border-bottom:1px solid #dde1f0;padding:0 28px;height:56px;display:flex;align-items:center;justify-content:space-between;position:sticky;top:0;z-index:50;box-shadow:0 1px 4px rgba(58,110,200,.06)}}
.topbar-title{{font-size:15px;font-weight:700;color:#1a1e2e}}
.topbar-title span{{color:#3a6ec8}}
.topbar-right{{display:flex;align-items:center;gap:16px}}
.kpi-chip{{display:flex;align-items:center;gap:6px;background:#f5f7ff;border:1px solid #dde1f0;border-radius:8px;padding:5px 12px}}
.kpi-chip-val{{font-size:15px;font-weight:700;line-height:1}}
.kpi-chip-lbl{{font-size:10px;color:#8890a8;line-height:1;margin-top:1px}}
.chip-div{{width:1px;height:20px;background:#dde1f0}}
.theme-toggle{{display:flex;align-items:center;gap:6px;cursor:pointer;background:#f5f7ff;border:1px solid #dde1f0;border-radius:8px;padding:5px 10px;font-size:11px;color:#4a5070;font-weight:500;transition:all .15s}}
.theme-toggle:hover{{background:#eef3ff;border-color:#3a6ec8;color:#3a6ec8}}
/* ── CONTENT ── */
.content{{padding:28px;flex:1}}
.page{{display:none}}
.page.active{{display:block}}
/* ── PAGE HEADER ── */
.page-header{{margin-bottom:24px}}
.page-header h1{{font-size:22px;font-weight:800;color:#1a1e2e;letter-spacing:-.3px}}
.page-header p{{font-size:13px;color:#8890a8;margin-top:4px}}
.page-header-row{{display:flex;align-items:flex-start;justify-content:space-between}}
/* ── STAT CARDS ── */
.stats-grid{{display:grid;gap:14px;margin-bottom:24px}}
.stats-grid.c4{{grid-template-columns:repeat(4,1fr)}}
.stats-grid.c5{{grid-template-columns:repeat(5,1fr)}}
.stats-grid.c3{{grid-template-columns:repeat(3,1fr)}}
.stat-card{{background:#fff;border:1px solid #dde1f0;border-radius:12px;padding:18px 20px;position:relative;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.04)}}
.stat-card::after{{content:'';position:absolute;top:0;left:0;right:0;height:3px;border-radius:12px 12px 0 0}}
.stat-card.blue::after{{background:#3a6ec8}}
.stat-card.red::after{{background:#e02b2b}}
.stat-card.green::after{{background:#0e8f50}}
.stat-card.yellow::after{{background:#c47a10}}
.stat-card.purple::after{{background:#6d35c8}}
.stat-card.maroon::after{{background:#5c1f2e}}
.stat-lbl{{font-size:10px;font-weight:600;color:#8890a8;text-transform:uppercase;letter-spacing:.06em;margin-bottom:6px}}
.stat-val{{font-size:26px;font-weight:800;line-height:1;color:#1a1e2e}}
.stat-sub{{font-size:11px;color:#b0b8cc;margin-top:5px}}
/* ── CARDS ── */
.card{{background:#fff;border:1px solid #dde1f0;border-radius:12px;padding:20px 22px;box-shadow:0 1px 4px rgba(0,0,0,.04);margin-bottom:20px}}
.card-header{{display:flex;align-items:center;justify-content:space-between;margin-bottom:16px}}
.card-title{{font-size:12px;font-weight:700;color:#4a5070;text-transform:uppercase;letter-spacing:.06em;display:flex;align-items:center;gap:7px}}
.card-title-dot{{width:8px;height:8px;border-radius:50%;flex-shrink:0}}
/* ── GRID ── */
.grid2{{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:20px}}
.grid3{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:20px;margin-bottom:20px}}
/* ── RANK LIST ── */
.rank-item{{display:flex;align-items:center;gap:10px;padding:10px 0;border-bottom:1px solid #f0f2f7}}
.rank-item:last-child{{border-bottom:none}}
.rank-num{{font-size:12px;font-weight:700;color:#b0b8cc;width:22px;text-align:right;flex-shrink:0}}
.rank-num.gold{{color:#c47a10}}
.rank-num.silver{{color:#6b7280}}
.rank-num.bronze{{color:#92400e}}
.avatar{{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:700;flex-shrink:0;border:2px solid transparent}}
.av-gold{{background:#fef3c7;color:#92400e;border-color:#fde68a}}
.av-silver{{background:#f1f5f9;color:#475569;border-color:#cbd5e1}}
.av-bronze{{background:#fef9ec;color:#92400e;border-color:#fde68a}}
.av-default{{background:#eef3ff;color:#3a6ec8;border-color:#c8d8f8}}
.rank-name{{flex:1;font-size:13px;font-weight:500;color:#1a1e2e;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}}
.rank-score{{font-size:13px;font-weight:700;color:#1a1e2e;flex-shrink:0}}
.prog-bar{{flex:1;height:5px;background:#eef0f7;border-radius:3px;overflow:hidden;min-width:40px}}
.prog-fill{{height:100%;border-radius:3px;transition:width .5s}}
/* ── BADGES ── */
.badge{{display:inline-flex;align-items:center;font-size:10px;font-weight:700;padding:2px 8px;border-radius:99px;flex-shrink:0}}
.badge-green{{background:#d1fae5;color:#065f46}}
.badge-blue{{background:#dbeafe;color:#1e40af}}
.badge-yellow{{background:#fef3c7;color:#92400e}}
.badge-red{{background:#fee2e2;color:#991b1b}}
.badge-purple{{background:#ede9fe;color:#5b21b6}}
/* ── TABLE ── */
.table-wrap{{overflow-x:auto}}
table{{width:100%;border-collapse:collapse;font-size:12px}}
thead th{{text-align:left;padding:9px 12px;font-size:10px;font-weight:700;color:#8890a8;text-transform:uppercase;letter-spacing:.05em;border-bottom:2px solid #eef0f7;background:#fafbff;white-space:nowrap}}
tbody td{{padding:10px 12px;border-bottom:1px solid #f0f2f7;color:#1a1e2e;vertical-align:middle}}
tbody tr:last-child td{{border-bottom:none}}
tbody tr:hover td{{background:#f8f9ff}}
/* ── TEAM PILL ── */
.team-pill{{font-size:10px;font-weight:700;padding:2px 8px;border-radius:99px}}
/* ── FILTER BUTTONS ── */
.filter-row{{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:16px}}
.filter-btn{{font-size:11px;font-weight:600;padding:5px 14px;border-radius:8px;border:1px solid #dde1f0;background:#fff;cursor:pointer;color:#4a5070;transition:all .15s}}
.filter-btn:hover{{border-color:#3a6ec8;color:#3a6ec8}}
.filter-btn.active{{background:#3a6ec8;color:#fff;border-color:#3a6ec8}}
/* ── ANALYSIS BOXES ── */
.analysis-grid{{display:grid;grid-template-columns:repeat(2,1fr);gap:16px;margin-bottom:24px}}
.analysis-box{{border-radius:12px;padding:18px 20px;border:1px solid}}
.analysis-box.green{{background:#f0fdf7;border-color:#a7f3d0}}
.analysis-box.red{{background:#fff5f5;border-color:#fecaca}}
.analysis-box.yellow{{background:#fffbeb;border-color:#fde68a}}
.analysis-box.blue{{background:#eff6ff;border-color:#bfdbfe}}
.analysis-box h4{{font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.07em;margin-bottom:8px}}
.analysis-box.green h4{{color:#065f46}}
.analysis-box.red h4{{color:#991b1b}}
.analysis-box.yellow h4{{color:#92400e}}
.analysis-box.blue h4{{color:#1e40af}}
.analysis-box p{{font-size:12px;line-height:1.6;color:#1a1e2e}}
/* ── CAT BARS ── */
.cat-bar-row{{display:flex;align-items:center;gap:10px;margin-bottom:10px}}
.cat-bar-label{{font-size:11px;color:#4a5070;width:130px;flex-shrink:0;font-weight:500}}
.cat-bar-bg{{flex:1;height:8px;background:#eef0f7;border-radius:4px;overflow:hidden}}
.cat-bar-fill{{height:100%;border-radius:4px;transition:width .6s}}
.cat-bar-val{{font-size:11px;font-weight:700;color:#1a1e2e;width:40px;text-align:right;flex-shrink:0}}
/* ── INDIVIDUAL ── */
.ind-profile{{background:linear-gradient(135deg,#f0f4ff,#fff5f5);border:1px solid #dde1f0;border-radius:14px;padding:22px 24px;margin-bottom:20px;display:flex;align-items:center;gap:20px;flex-wrap:wrap}}
.ind-avatar-lg{{width:56px;height:56px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:18px;font-weight:800;border:3px solid #3a6ec8;background:#eef3ff;color:#3a6ec8;flex-shrink:0}}
.ind-info h2{{font-size:18px;font-weight:800;color:#1a1e2e}}
.ind-info p{{font-size:12px;color:#8890a8;margin-top:3px}}
.ind-stats{{display:flex;gap:20px;margin-left:auto;flex-wrap:wrap}}
.ind-stat{{text-align:center}}
.ind-stat-val{{font-size:20px;font-weight:800;line-height:1}}
.ind-stat-lbl{{font-size:10px;color:#8890a8;margin-top:2px;white-space:nowrap}}
.ind-tier{{font-size:11px;font-weight:700;padding:5px 14px;border-radius:99px;border:1px solid}}
/* ── OBSERVATION ITEMS ── */
.obs-item{{display:flex;gap:10px;padding:10px 0;border-bottom:1px solid #f0f2f7;align-items:flex-start}}
.obs-item:last-child{{border-bottom:none}}
.obs-icon{{font-size:16px;flex-shrink:0;margin-top:1px}}
.obs-text{{font-size:12px;color:#1a1e2e;line-height:1.6}}
.rec-item{{background:#eff6ff;border-left:3px solid #3a6ec8;padding:9px 12px;border-radius:0 8px 8px 0;margin-bottom:8px;font-size:12px;color:#1a1e2e;line-height:1.5}}
.rec-item:last-child{{margin-bottom:0}}
/* ── SELECT ── */
select{{background:#fff;color:#1a1e2e;border:1px solid #dde1f0;border-radius:8px;padding:7px 14px;font-size:13px;cursor:pointer;outline:none;min-width:260px;font-family:inherit}}
select:focus{{border-color:#3a6ec8;box-shadow:0 0 0 3px rgba(58,110,200,.1)}}
/* ── EMAIL MODAL ── */
.modal-overlay{{display:none;position:fixed;inset:0;background:rgba(26,30,46,.5);z-index:200;align-items:center;justify-content:center;backdrop-filter:blur(2px)}}
.modal-overlay.open{{display:flex}}
.modal{{background:#fff;border-radius:16px;width:700px;max-width:95vw;max-height:88vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(58,110,200,.15)}}
.modal-head{{padding:18px 24px;border-bottom:1px solid #dde1f0;display:flex;align-items:center;justify-content:space-between}}
.modal-head h3{{font-size:15px;font-weight:700;color:#1a1e2e}}
.modal-close{{background:none;border:none;font-size:20px;color:#b0b8cc;cursor:pointer;padding:4px 8px;border-radius:6px;line-height:1}}
.modal-close:hover{{background:#f0f2f7;color:#1a1e2e}}
.modal-body{{padding:20px 24px;overflow-y:auto;flex:1}}
.email-subject{{background:#f5f7ff;border:1px solid #dde1f0;border-radius:8px;padding:10px 14px;font-size:12px;font-weight:600;color:#3a6ec8;margin-bottom:12px}}
.email-body{{background:#fafbff;border:1px solid #dde1f0;border-radius:8px;padding:14px 16px;font-size:12px;line-height:1.8;color:#1a1e2e;white-space:pre-wrap;font-family:'Segoe UI',sans-serif;max-height:400px;overflow-y:auto}}
.modal-foot{{padding:14px 24px;border-top:1px solid #dde1f0;display:flex;gap:10px;justify-content:flex-end}}
.btn{{font-size:12px;font-weight:600;padding:8px 18px;border-radius:8px;border:none;cursor:pointer;transition:all .15s}}
.btn-primary{{background:#3a6ec8;color:#fff}}
.btn-primary:hover{{background:#2d5cb0}}
.btn-secondary{{background:#f0f2f7;color:#4a5070;border:1px solid #dde1f0}}
.btn-secondary:hover{{background:#e8eaf5}}
.btn-red{{background:#e02b2b;color:#fff}}
.btn-red:hover{{background:#c02020}}
/* ── EMAIL TRIGGER ── */
.email-trigger{{display:inline-flex;align-items:center;gap:6px;font-size:11px;font-weight:600;padding:6px 14px;border-radius:8px;border:1px solid #3a6ec8;color:#3a6ec8;background:#fff;cursor:pointer;transition:all .15s}}
.email-trigger:hover{{background:#3a6ec8;color:#fff}}
/* ── CHART CONTAINER ── */
.chart-container{{position:relative;width:100%}}
/* ── DIVIDER ── */
.section-divider{{height:1px;background:#eef0f7;margin:24px 0}}
/* ── SCROLLBAR ── */
::-webkit-scrollbar{{width:5px;height:5px}}
::-webkit-scrollbar-track{{background:transparent}}
::-webkit-scrollbar-thumb{{background:#dde1f0;border-radius:3px}}
::-webkit-scrollbar-thumb:hover{{background:#b0b8cc}}
/* ── DARK MODE ── */
body.dark{{background:#0d1117;color:#e8eaf2}}
body.dark .sidebar{{background:#161b27;border-color:#2a3050}}
body.dark .sidebar-brand{{border-color:#2a3050}}
body.dark .brand-name{{color:#5a8ef7}}
body.dark .nav-item{{color:#a0a8c0}}
body.dark .nav-item:hover{{background:#1e2540;color:#5a8ef7;border-color:#2a3a6a}}
body.dark .nav-item.active{{background:#1a2540;color:#5a8ef7;border-color:#3a6ec8}}
body.dark .nav-section{{color:#4a5070}}
body.dark .sidebar-footer{{border-color:#2a3050;color:#4a5070}}
body.dark .topbar{{background:#161b27;border-color:#2a3050}}
body.dark .topbar-title{{color:#e8eaf2}}
body.dark .kpi-chip{{background:#1e2540;border-color:#2a3050}}
body.dark .theme-toggle{{background:#1e2540;border-color:#2a3050;color:#a0a8c0}}
body.dark .theme-toggle:hover{{background:#1a2540;border-color:#3a6ec8;color:#5a8ef7}}
body.dark .stat-card{{background:#161b27;border-color:#2a3050}}
body.dark .stat-val{{color:#e8eaf2}}
body.dark .card{{background:#161b27;border-color:#2a3050}}
body.dark .rank-item{{border-color:#2a3050}}
body.dark .rank-name{{color:#e8eaf2}}
body.dark .rank-score{{color:#e8eaf2}}
body.dark .prog-bar{{background:#2a3050}}
body.dark .filter-btn{{background:#1e2540;border-color:#2a3050;color:#a0a8c0}}
body.dark .filter-btn:hover{{border-color:#3a6ec8;color:#5a8ef7}}
body.dark .filter-btn.active{{background:#3a6ec8;color:#fff}}
body.dark thead th{{background:#1e2540;color:#606880;border-color:#2a3050}}
body.dark tbody td{{color:#e8eaf2;border-color:#2a3050}}
body.dark tbody tr:hover td{{background:#1e2540}}
body.dark .analysis-box.green{{background:#0d2e1c;border-color:#1a5c3a}}
body.dark .analysis-box.red{{background:#2e0d0d;border-color:#5c1a1a}}
body.dark .analysis-box.yellow{{background:#2e1e06;border-color:#5c3a0a}}
body.dark .analysis-box.blue{{background:#0d1e3a;border-color:#1a3a6a}}
body.dark .analysis-box p{{color:#c8d0e0}}
body.dark .cat-bar-bg{{background:#2a3050}}
body.dark .cat-bar-label{{color:#a0a8c0}}
body.dark .cat-bar-val{{color:#e8eaf2}}
body.dark .ind-profile{{background:linear-gradient(135deg,#1a2540,#2a1a1a);border-color:#2a3050}}
body.dark .ind-info h2{{color:#e8eaf2}}
body.dark .ind-info p{{color:#606880}}
body.dark .ind-stat-lbl{{color:#606880}}
body.dark .obs-text{{color:#c8d0e0}}
body.dark .obs-item{{border-color:#2a3050}}
body.dark .rec-item{{background:#0d1e3a;color:#c8d0e0}}
body.dark select{{background:#1e2540;color:#e8eaf2;border-color:#2a3050}}
body.dark .modal{{background:#161b27}}
body.dark .modal-head{{border-color:#2a3050}}
body.dark .modal-head h3{{color:#e8eaf2}}
body.dark .modal-body{{background:#161b27}}
body.dark .email-subject{{background:#1e2540;border-color:#2a3050}}
body.dark .email-body{{background:#1a2030;border-color:#2a3050;color:#c8d0e0}}
body.dark .modal-foot{{border-color:#2a3050}}
body.dark .btn-secondary{{background:#2a3050;color:#a0a8c0;border-color:#3a4060}}
body.dark .section-divider{{background:#2a3050}}
body.dark .av-default{{background:#1e2540;color:#5a8ef7;border-color:#2a3a6a}}
body.dark .table-wrap{{background:#161b27}}
body.dark .ind-stat-val{{color:#e8eaf2}}
body.dark .badge-green{{background:#0d2e1c;color:#22c87a}}
body.dark .badge-blue{{background:#0d1e3a;color:#5a8ef7}}
body.dark .badge-yellow{{background:#2e1e06;color:#e8971c}}
body.dark .badge-red{{background:#2e0d0d;color:#f25c5c}}
</style>
</head>
<body>
<div class="layout">

<!-- ══ SIDEBAR ══ -->
<aside class="sidebar">
  <div class="sidebar-brand">
    <div class="brand-row">
      <img src="{LOGO_B64}" class="brand-logo" alt="Agilisium"/>
      <div class="brand-name">Agilisi<span>um</span></div>
    </div>
    <div class="brand-tagline">Training Performance Dashboard</div>
    <div class="batch-tag"><span class="batch-dot"></span>{BATCH_NAME}</div>
  </div>
  <nav class="sidebar-nav">
    <div class="nav-section">Dashboard</div>
    <div class="nav-item active" onclick="nav('overview',this)"><span class="nav-icon">📊</span>Overview</div>
    <div class="nav-item" onclick="nav('leaderboard',this)"><span class="nav-icon">🏆</span>Leaderboard</div>
    <div class="nav-section">Analysis</div>
    <div class="nav-item" onclick="nav('batch-analysis',this)"><span class="nav-icon">🔍</span>Batch Analysis</div>
    <div class="nav-item" onclick="nav('individual',this)"><span class="nav-icon">👤</span>Individual</div>
    <div class="nav-section">Categories</div>
    <div class="nav-item" onclick="nav('attendance',this)"><span class="nav-icon">📅</span>Attendance</div>
    <div class="nav-item" onclick="nav('tasks',this)"><span class="nav-icon">📋</span>Tasks & Assessment</div>
    <div class="nav-item" onclick="nav('speaking',this)"><span class="nav-icon">🎤</span>Public Speaking</div>
    <div class="nav-item" onclick="nav('beyond',this)"><span class="nav-icon">⭐</span>Above & Beyond</div>
    <div class="nav-item" onclick="nav('streaks',this)"><span class="nav-icon">🔥</span>Streaks</div>
    <div class="nav-section">Reports</div>
    <div class="nav-item" onclick="openBatchEmail()"><span class="nav-icon">✉️</span>Email Report</div>
  </nav>
  <div class="sidebar-footer">
    Generated {gen}<br/>
    Agilisium Tech Training
  </div>
</aside>

<!-- ══ MAIN ══ -->
<div class="main">

  <!-- TOPBAR -->
  <div class="topbar">
    <div class="topbar-title">Performance <span>Dashboard</span></div>
    <div class="topbar-right">
      <div class="kpi-chip">
        <div><div class="kpi-chip-val" style="color:#3a6ec8" id="kT">{total_p}</div><div class="kpi-chip-lbl">Participants</div></div>
        <div class="chip-div"></div>
        <div><div class="kpi-chip-val" style="color:#0e8f50" id="kTop">—</div><div class="kpi-chip-lbl">Top Scorer</div></div>
        <div class="chip-div"></div>
        <div><div class="kpi-chip-val" style="color:#e02b2b" id="kSup">—</div><div class="kpi-chip-lbl">Need Support</div></div>
        <div class="chip-div"></div>
        <div><div class="kpi-chip-val" style="color:#c47a10;font-size:12px" id="kWeak">—</div><div class="kpi-chip-lbl">Weakest Area</div></div>
      </div>
      <div class="theme-toggle" onclick="toggleTheme()" id="themeBtn">☀️ Light</div>
    </div>
  </div>

  <!-- CONTENT -->
  <div class="content">

    <!-- ═ OVERVIEW ═ -->
    <div id="pg-overview" class="page active">
      <div class="page-header">
        <div class="page-header-row">
          <div>
            <h1>Overview</h1>
            <p>Complete performance snapshot for {BATCH_NAME}</p>
          </div>
          <button class="email-trigger" onclick="openBatchEmail()">✉️ Email this report</button>
        </div>
      </div>
      <div class="stats-grid c5">
        <div class="stat-card blue"><div class="stat-lbl">Participants</div><div class="stat-val" style="color:#3a6ec8">{total_p}</div><div class="stat-sub">Active in {BATCH_NAME}</div></div>
        <div class="stat-card red"><div class="stat-lbl">Top Performer</div><div class="stat-val" style="font-size:15px;padding-top:4px;color:#e02b2b" id="ovTop">—</div><div class="stat-sub">Highest total score</div></div>
        <div class="stat-card green"><div class="stat-lbl">Batch Average</div><div class="stat-val" style="color:#0e8f50" id="ovAvg">—</div><div class="stat-sub">Total score avg</div></div>
        <div class="stat-card yellow"><div class="stat-lbl">Need Support</div><div class="stat-val" style="color:#c47a10" id="ovSup">—</div><div class="stat-sub">Below 25th percentile</div></div>
        <div class="stat-card purple"><div class="stat-lbl">Strongest Skill</div><div class="stat-val" style="font-size:13px;padding-top:5px;color:#6d35c8" id="ovStrong">—</div><div class="stat-sub" id="ovStrongP">—</div></div>
      </div>
      <div class="grid2">
        <div class="card">
          <div class="card-header">
            <div class="card-title"><div class="card-title-dot" style="background:#3a6ec8"></div>Overall Ranking</div>
          </div>
          <div id="ovRankList"></div>
        </div>
        <div class="card">
          <div class="card-header">
            <div class="card-title"><div class="card-title-dot" style="background:#e02b2b"></div>Total Scores — All Participants</div>
          </div>
          <div class="chart-container" style="height:320px"><canvas id="ovChart"></canvas></div>
        </div>
      </div>
    </div>

    <!-- ═ LEADERBOARD ═ -->
    <div id="pg-leaderboard" class="page">
      <div class="page-header">
        <h1>Leaderboard</h1>
        <p>Full scores for all participants — sortable and filterable by team</p>
      </div>
      <div class="card">
        <div class="filter-row" id="lbFilters"></div>
        <div class="table-wrap">
          <table>
            <thead><tr>
              <th>#</th><th>Name</th><th>Team</th><th>Total ▼</th>
              <th>Task</th><th>Assessment</th><th>Pub. Speaking</th>
              <th>Above & Beyond</th><th>Elevate</th><th>Mimo</th><th>Tier</th>
            </tr></thead>
            <tbody id="lbBody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ═ BATCH ANALYSIS ═ -->
    <div id="pg-batch-analysis" class="page">
      <div class="page-header">
        <h1>Batch Analysis</h1>
        <p>Key insights — top performers, support needed, skill gaps, and batch-level trends</p>
      </div>
      <div class="analysis-grid">
        <div class="analysis-box green"><h4>✅ Top Performers</h4><p id="anaTop">—</p></div>
        <div class="analysis-box red"><h4>⚠️ Members Needing Support</h4><p id="anaSupport">—</p></div>
        <div class="analysis-box yellow"><h4>📉 Weakest Skill Area</h4><p id="anaWeak">—</p></div>
        <div class="analysis-box blue"><h4>📈 Strongest Skill Area</h4><p id="anaStrong">—</p></div>
      </div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#3a6ec8"></div>Skill Coverage — Batch Avg % of Max Possible</div></div>
          <div id="anaCatBars"></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#e02b2b"></div>Score Distribution — All Members</div></div>
          <div class="chart-container" style="height:280px"><canvas id="anaRadar"></canvas></div>
        </div>
      </div>
      <div id="anaTeamGrid"></div>
    </div>

    <!-- ═ INDIVIDUAL ═ -->
    <div id="pg-individual" class="page">
      <div class="page-header">
        <div class="page-header-row">
          <div><h1>Individual Analysis</h1><p>Detailed performance profile, observations, and recommendations per member</p></div>
          <button class="email-trigger" onclick="openIndEmail()">✉️ Email this analysis</button>
        </div>
      </div>
      <div style="display:flex;align-items:center;gap:12px;margin-bottom:20px">
        <label style="font-size:12px;font-weight:600;color:#4a5070">Select Member</label>
        <select id="indSel" onchange="renderInd()"></select>
      </div>
      <div class="ind-profile" id="indProfile"></div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#3a6ec8"></div>Performance Radar (% of max per category)</div></div>
          <div class="chart-container" style="height:300px"><canvas id="indRadar"></canvas></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#e02b2b"></div>Category Breakdown</div></div>
          <div id="indCatBars"></div>
        </div>
      </div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#0e8f50"></div>Key Observations</div></div>
          <div id="indObs"></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#c47a10"></div>Recommendations</div></div>
          <div id="indRecs"></div>
        </div>
      </div>
    </div>

    <!-- ═ ATTENDANCE ═ -->
    <div id="pg-attendance" class="page">
      <div class="page-header"><h1>Attendance</h1><p>Days present, attendance percentage, and comparison across members</p></div>
      <div class="stats-grid c3" style="margin-bottom:24px">
        <div class="stat-card green"><div class="stat-lbl">100% Attendance</div><div class="stat-val" style="color:#0e8f50" id="att100">—</div><div class="stat-sub">Members</div></div>
        <div class="stat-card blue"><div class="stat-lbl">Avg Days Present</div><div class="stat-val" style="color:#3a6ec8" id="attAvg">—</div><div class="stat-sub">Per member</div></div>
        <div class="stat-card yellow"><div class="stat-lbl">Below 100%</div><div class="stat-val" style="color:#c47a10" id="attPart">—</div><div class="stat-sub">Members</div></div>
      </div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#3a6ec8"></div>Attendance Details</div></div>
          <div class="table-wrap">
            <table><thead><tr><th>#</th><th>Name</th><th>Days Present</th><th>Total Days</th><th>Status</th></tr></thead>
            <tbody id="attBody"></tbody></table>
          </div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#e02b2b"></div>Days Present Comparison</div></div>
          <div class="chart-container" style="height:300px"><canvas id="attChart"></canvas></div>
        </div>
      </div>
    </div>

    <!-- ═ TASKS ═ -->
    <div id="pg-tasks" class="page">
      <div class="page-header"><h1>Tasks & Assessment</h1><p>Task completion scores and assessment performance across the batch</p></div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#0e8f50"></div>Task Completion Ranking</div></div>
          <div id="taskList"></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#0e8f50"></div>Task Scores</div></div>
          <div class="chart-container" style="height:300px"><canvas id="taskChart"></canvas></div>
        </div>
      </div>
      <div class="section-divider"></div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#6d35c8"></div>Assessment Ranking</div></div>
          <div id="asmtList"></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#6d35c8"></div>Assessment Scores</div></div>
          <div class="chart-container" style="height:300px"><canvas id="asmtChart"></canvas></div>
        </div>
      </div>
    </div>

    <!-- ═ SPEAKING ═ -->
    <div id="pg-speaking" class="page">
      <div class="page-header"><h1>Public Speaking</h1><p>Public speaking scores ranked across all participants</p></div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#3a6ec8"></div>Public Speaking Ranking</div></div>
          <div id="psList"></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#3a6ec8"></div>Public Speaking Scores</div></div>
          <div class="chart-container" style="height:300px"><canvas id="psChart"></canvas></div>
        </div>
      </div>
    </div>

    <!-- ═ BEYOND ═ -->
    <div id="pg-beyond" class="page">
      <div class="page-header"><h1>Above & Beyond</h1><p>Extra project contributions beyond core requirements</p></div>
      <div class="card">
        <div class="table-wrap">
          <table><thead><tr><th>#</th><th>Name</th><th>Team</th><th>Project 1</th><th>Project 2</th><th>Score</th></tr></thead>
          <tbody id="abBody"></tbody></table>
        </div>
      </div>
    </div>

    <!-- ═ STREAKS ═ -->
    <div id="pg-streaks" class="page">
      <div class="page-header"><h1>Streaks</h1><p>Elevate daily habit streaks and Mimo coding consistency</p></div>
      <div class="grid2">
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#e02b2b"></div>Elevate — Days Completed</div></div>
          <div id="elvList"></div>
        </div>
        <div class="card">
          <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#5c1f2e"></div>Mimo Coding Streak</div></div>
          <div id="mimoList"></div>
        </div>
      </div>
      <div class="card">
        <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:#e02b2b"></div>Elevate Streak Chart</div></div>
        <div class="chart-container" style="height:260px"><canvas id="elvChart"></canvas></div>
      </div>
    </div>

  </div><!-- /content -->
</div><!-- /main -->
</div><!-- /layout -->

<!-- EMAIL MODAL -->
<div class="modal-overlay" id="emailModal">
  <div class="modal">
    <div class="modal-head">
      <h3 id="modalTitle">✉️ Email Report</h3>
      <button class="modal-close" onclick="closeModal()">×</button>
    </div>
    <div class="modal-body">
      <div class="email-subject" id="emailSubject"></div>
      <div class="email-body" id="emailBody"></div>
    </div>
    <div class="modal-foot">
      <button class="btn btn-secondary" onclick="closeModal()">Close</button>
      <button class="btn btn-primary" onclick="copyEmail()">📋 Copy to clipboard</button>
    </div>
  </div>
</div>

<script>
const MAIN  = {main_j};
const ATT   = {att_j};
const TASK  = {task_j};
const ASMT  = {asmt_j};
const PS    = {ps_j};
const AB    = {ab_j};
const ELV   = {elv_j};
const MIMO  = {mimo_j};
const TEAMS = {team_j};
const ANA   = {ana_j};

// ── HELPERS ───────────────────────────────────────────────────────
const COLOR_POOL=['#3a6ec8','#e02b2b','#0e8f50','#c47a10','#6d35c8','#0891b2','#d97706','#059669','#be185d','#0369a1'];
let teamColors={{}};
(function(){{ if(TEAMS.length){{TEAMS.forEach((t,i)=>teamColors[t.team]=COLOR_POOL[i%COLOR_POOL.length]);}} }})();
function tc(team){{return teamColors[team]||(teamColors[team]=COLOR_POOL[Object.keys(teamColors).length%COLOR_POOL.length]);}}
const avCls=r=>r===1?'av-gold':r===2?'av-silver':r===3?'av-bronze':'av-default';
const rnCls=r=>r===1?'gold':r===2?'silver':r===3?'bronze':'';
const ini=n=>(n||'').split(' ').slice(0,2).map(w=>w[0]||'').join('').toUpperCase();
const fmt=n=>Math.round(n).toLocaleString();
const maxOf=arr=>Math.max(...arr.map(x=>+x||0))||1;
function progBar(v,mx,c){{return`<div class="prog-bar"><div class="prog-fill" style="width:${{Math.min(100,Math.round(v/mx*100))}}%;background:${{c}}"></div></div>`;}}
function tierBadge(tier){{const m={{'Top Performer':'badge-green','Above Average':'badge-blue','On Track':'badge-yellow','Needs Support':'badge-red'}};return`<span class="badge ${{m[tier]||'badge-blue'}}">${{tier}}</span>`;}}

// ── THEME ─────────────────────────────────────────────────────────
let dark=localStorage.getItem('ag-dark')==='1';
function applyTheme(){{
  document.body.classList.toggle('dark',dark);
  document.getElementById('themeBtn').textContent=dark?'☀️ Light':'🌙 Dark';
  localStorage.setItem('ag-dark',dark?'1':'0');
  setTimeout(refreshChartColors,50);
}}
function toggleTheme(){{dark=!dark;applyTheme();}}
applyTheme();

// ── NAVIGATION ────────────────────────────────────────────────────
function nav(id,el){{
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(n=>n.classList.remove('active'));
  document.getElementById('pg-'+id).classList.add('active');
  if(el)el.classList.add('active');
}}

// ── TOPBAR ────────────────────────────────────────────────────────
document.getElementById('kTop').textContent=MAIN[0]?.name.split(' ')[0]||'—';
document.getElementById('kSup').textContent=ANA.supportNeeded.length;
document.getElementById('kWeak').textContent=ANA.weakestCat;

// ── CHARTS SETUP ──────────────────────────────────────────────────
const allCharts={{}};
function getGridColor(){{return dark?'#2a3050':'#eef0f7';}}
function getTickColor(){{return dark?'#606880':'#8890a8';}}
function chartOpts(){{return{{responsive:true,maintainAspectRatio:false,
  plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:dark?'#1e2540':'#fff',titleColor:dark?'#e8eaf2':'#1a1e2e',bodyColor:dark?'#a0a8c0':'#4a5070',borderColor:dark?'#2a3050':'#dde1f0',borderWidth:1}}}},
  scales:{{x:{{ticks:{{color:getTickColor(),font:{{size:10}},maxRotation:42,autoSkip:false}},grid:{{color:getGridColor()}},border:{{color:getGridColor()}}}},
           y:{{ticks:{{color:getTickColor(),font:{{size:10}}}},grid:{{color:getGridColor()}},border:{{color:getGridColor()}}}}}}
}};}}
function mkBar(id,labels,data,colors){{
  const ctx=document.getElementById(id);if(!ctx)return;
  if(allCharts[id])allCharts[id].destroy();
  allCharts[id]=new Chart(ctx,{{type:'bar',data:{{labels,datasets:[{{data,backgroundColor:colors,borderRadius:6,borderSkipped:false}}]}},options:chartOpts()}});
}}
function refreshChartColors(){{
  Object.values(allCharts).forEach(ch=>{{
    if(!ch)return;
    const o=ch.options;
    if(o.scales?.x){{o.scales.x.ticks.color=getTickColor();o.scales.x.grid.color=getGridColor();o.scales.x.border.color=getGridColor();}}
    if(o.scales?.y){{o.scales.y.ticks.color=getTickColor();o.scales.y.grid.color=getGridColor();o.scales.y.border.color=getGridColor();}}
    if(o.scales?.r){{o.scales.r.grid.color=getGridColor();o.scales.r.pointLabels.color=getTickColor();o.scales.r.angleLines.color=getGridColor();}}
    if(o.plugins?.tooltip){{o.plugins.tooltip.backgroundColor=dark?'#1e2540':'#fff';o.plugins.tooltip.titleColor=dark?'#e8eaf2':'#1a1e2e';o.plugins.tooltip.bodyColor=dark?'#a0a8c0':'#4a5070';o.plugins.tooltip.borderColor=dark?'#2a3050':'#dde1f0';}}
    ch.update();
  }});
}}

// ── OVERVIEW ──────────────────────────────────────────────────────
document.getElementById('ovTop').textContent=MAIN[0]?.name||'—';
document.getElementById('ovAvg').textContent=fmt(ANA.avgTotal);
document.getElementById('kAvg')&&(document.getElementById('kAvg').textContent=fmt(ANA.avgTotal));
document.getElementById('ovSup').textContent=ANA.supportNeeded.length;
document.getElementById('ovStrong').textContent=ANA.strongestCat;
document.getElementById('ovStrongP').textContent=ANA.strongestPct+'% of max';
const maxT=maxOf(MAIN.map(p=>p.total));
const ovRL=document.getElementById('ovRankList');
MAIN.forEach(p=>{{
  const c=tc(p.team);
  ovRL.innerHTML+=`<div class="rank-item">
    <div class="rank-num ${{rnCls(p.rank)}}">${{p.rank}}</div>
    <div class="avatar ${{avCls(p.rank)}}">${{ini(p.name)}}</div>
    <div class="rank-name">${{p.name}}</div>
    ${{progBar(p.total,maxT,c)}}
    <div class="rank-score">${{fmt(p.total)}}</div>
    ${{tierBadge(p.analysis.tier)}}
  </div>`;
}});
mkBar('ovChart',MAIN.map(p=>p.name.split(' ')[0]),MAIN.map(p=>p.total),MAIN.map(p=>tc(p.team)));

// ── LEADERBOARD ───────────────────────────────────────────────────
const lbF=document.getElementById('lbFilters');
lbF.innerHTML=`<button class="filter-btn active" onclick="lbFilter('All',this)">All</button>`;
if(ANA.hasTeams)[...new Set(MAIN.map(p=>p.team))].forEach(t=>{{lbF.innerHTML+=`<button class="filter-btn" onclick="lbFilter('${{t}}',this)">${{t}}</button>`;}});
function lbFilter(team,btn){{
  document.querySelectorAll('#lbFilters .filter-btn').forEach(b=>b.classList.remove('active'));
  btn.classList.add('active');
  const rows=team==='All'?MAIN:MAIN.filter(p=>p.team===team);
  document.getElementById('lbBody').innerHTML=rows.map(p=>{{
    const c=tc(p.team);
    return`<tr>
      <td style="font-weight:700;color:#b0b8cc">${{p.rank}}</td>
      <td><strong>${{p.name}}</strong></td>
      <td><span class="team-pill" style="background:${{c}}18;color:${{c}}">${{p.team}}</span></td>
      <td><strong style="color:#3a6ec8">${{fmt(p.total)}}</strong></td>
      <td>${{fmt(p.task)}}</td><td>${{p.assessment.toFixed(1)}}</td>
      <td>${{fmt(p.publicSpeaking)}}</td><td>${{fmt(p.aboveAndBeyond)}}</td>
      <td>${{p.elevate}}</td><td>${{p.mimo}}</td>
      <td>${{tierBadge(p.analysis.tier)}}</td>
    </tr>`;
  }}).join('');
}}
lbFilter('All',lbF.querySelector('.filter-btn'));

// ── BATCH ANALYSIS ────────────────────────────────────────────────
document.getElementById('anaTop').innerHTML=ANA.topPerformers.map(n=>`<strong>${{n}}</strong>`).join(', ')||'—';
document.getElementById('anaSupport').innerHTML=ANA.supportNeeded.length?ANA.supportNeeded.map(n=>`<strong>${{n}}</strong>`).join(', ')+' — recommend 1:1 coaching sessions':'<strong>None</strong> — all members performing above threshold!';
document.getElementById('anaWeak').innerHTML=`<strong>${{ANA.weakestCat}}</strong> — batch avg <strong>${{ANA.weakestPct}}%</strong> of max possible. Recommend focused sessions for next batch.`;
document.getElementById('anaStrong').innerHTML=`<strong>${{ANA.strongestCat}}</strong> — batch avg <strong>${{ANA.strongestPct}}%</strong> of max. Set as benchmark for future batches.`;
const catColMap={{'Task Completion':'#3a6ec8','Assessment':'#6d35c8','Public Speaking':'#0e8f50','Above & Beyond':'#c47a10','Elevate':'#e02b2b','Mimo Coding':'#5c1f2e'}};
const cb=document.getElementById('anaCatBars');
Object.entries(ANA.catPcts).forEach(([cat,pct])=>{{
  const c=catColMap[cat]||'#3a6ec8';
  cb.innerHTML+=`<div class="cat-bar-row">
    <div class="cat-bar-label">${{cat}}</div>
    <div class="cat-bar-bg"><div class="cat-bar-fill" style="width:${{pct}}%;background:${{c}}"></div></div>
    <div class="cat-bar-val">${{pct}}%</div>
  </div>`;
}});
const rKeys=['task','assessment','publicSpeaking','aboveAndBeyond','elevate','mimo'];
const rMaxes=[1750,515,14000,1000,ANA.maxElevateDays,20];
const rLabels=['Task','Assessment','Pub.Speaking','Above&Beyond','Elevate','Mimo'];
const cPool=['#3a6ec8','#0e8f50','#c47a10','#e02b2b','#6d35c8','#0891b2','#d97706','#059669','#be185d','#0369a1','#5c1f2e','#7c3aed'];
allCharts['anaRadar']=new Chart(document.getElementById('anaRadar'),{{
  type:'radar',
  data:{{labels:rLabels,datasets:MAIN.map((p,i)=>{{const c=cPool[i%cPool.length];return{{label:p.name.split(' ')[0],data:rKeys.map((k,j)=>Math.round(p[k]/rMaxes[j]*100)),borderColor:c,backgroundColor:c+'18',pointBackgroundColor:c,borderWidth:1.5,pointRadius:2}};}})}},
  options:{{responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{position:'right',labels:{{color:getTickColor(),font:{{size:10}},boxWidth:10,padding:8}}}},tooltip:{{backgroundColor:dark?'#1e2540':'#fff',titleColor:dark?'#e8eaf2':'#1a1e2e',bodyColor:dark?'#a0a8c0':'#4a5070',borderColor:dark?'#2a3050':'#dde1f0',borderWidth:1}}}},
    scales:{{r:{{ticks:{{display:false}},grid:{{color:getGridColor()}},pointLabels:{{color:getTickColor(),font:{{size:11}}}},angleLines:{{color:getGridColor()}}}}}}
  }}
}});
if(ANA.hasTeams&&TEAMS.length){{
  const tg=document.getElementById('anaTeamGrid');
  const sorted=[...TEAMS].sort((a,b)=>b.avgTotal-a.avgTotal);
  tg.innerHTML=`<div class="grid3">`;
  sorted.forEach((t,i)=>{{
    const c=tc(t.team);const medal=i===0?'🥇':i===1?'🥈':'🥉';
    tg.innerHTML+=`<div class="card">
      <div class="card-header"><div class="card-title"><div class="card-title-dot" style="background:${{c}}"></div>${{medal}} ${{t.team}}</div></div>
      <table style="width:100%;font-size:12px">
        <tr><td style="color:#8890a8;padding:5px 0">Members</td><td style="font-weight:700;text-align:right">${{t.count}}</td></tr>
        <tr><td style="color:#8890a8;padding:5px 0">Avg total score</td><td style="font-weight:700;color:${{c}};text-align:right">${{fmt(t.avgTotal)}}</td></tr>
        <tr><td style="color:#8890a8;padding:5px 0">Top member</td><td style="font-weight:700;text-align:right;font-size:11px">${{t.topMember}}</td></tr>
        <tr><td style="color:#8890a8;padding:5px 0">Avg task score</td><td style="font-weight:700;text-align:right">${{fmt(t.avgTask)}}</td></tr>
        <tr><td style="color:#8890a8;padding:5px 0">Avg pub. speaking</td><td style="font-weight:700;text-align:right">${{fmt(t.avgPS)}}</td></tr>
      </table>
    </div>`;
  }});
  tg.innerHTML+=`</div>`;
}}

// ── INDIVIDUAL ────────────────────────────────────────────────────
const indSel=document.getElementById('indSel');
MAIN.forEach((p,i)=>{{const o=document.createElement('option');o.value=i;o.textContent=`#${{p.rank}} — ${{p.name}} (${{p.team}})`;indSel.appendChild(o);}});
let indRadarChart=null;
function renderInd(){{
  const p=MAIN[+indSel.value];const a=p.analysis;const c=tc(p.team);
  document.getElementById('indProfile').innerHTML=`
    <div class="ind-avatar-lg" style="border-color:${{c}};color:${{c}};background:${{c}}18">${{ini(p.name)}}</div>
    <div class="ind-info">
      <h2>${{p.name}}</h2>
      <p>Rank <strong style="color:${{c}}">#${{p.rank}}</strong> &nbsp;·&nbsp; Team: <strong style="color:${{c}}">${{p.team}}</strong> &nbsp;·&nbsp; {BATCH_NAME}</p>
    </div>
    <span class="ind-tier" style="background:${{a.tierColor}}18;color:${{a.tierColor}};border-color:${{a.tierColor}}">${{a.tier}}</span>
    <div class="ind-stats">
      <div class="ind-stat"><div class="ind-stat-val" style="color:#3a6ec8">${{fmt(p.total)}}</div><div class="ind-stat-lbl">Total Score</div></div>
      <div class="ind-stat"><div class="ind-stat-val" style="color:#0e8f50">${{a.vsTop}}%</div><div class="ind-stat-lbl">vs Top Scorer</div></div>
      <div class="ind-stat"><div class="ind-stat-val" style="color:${{a.vsAvg>=0?'#0e8f50':'#e02b2b'}}">${{a.vsAvg>=0?'+':''}}${{a.vsAvg}}%</div><div class="ind-stat-lbl">vs Batch Avg</div></div>
    </div>`;
  const rVals=rKeys.map((k,i)=>Math.round(p[k]/rMaxes[i]*100));
  if(indRadarChart)indRadarChart.destroy();
  indRadarChart=new Chart(document.getElementById('indRadar'),{{
    type:'radar',
    data:{{labels:rLabels,datasets:[{{label:p.name,data:rVals,borderColor:c,backgroundColor:c+'28',pointBackgroundColor:c,borderWidth:2.5,pointRadius:4}}]}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:dark?'#1e2540':'#fff',titleColor:dark?'#e8eaf2':'#1a1e2e',bodyColor:dark?'#a0a8c0':'#4a5070',borderColor:dark?'#2a3050':'#dde1f0',borderWidth:1}}}},
      scales:{{r:{{min:0,max:100,ticks:{{display:false}},grid:{{color:getGridColor()}},pointLabels:{{color:getTickColor(),font:{{size:11}}}},angleLines:{{color:getGridColor()}}}}}}
    }}
  }});
  allCharts['indRadar']=indRadarChart;
  const cats=[
    {{label:'Task Completion',pct:a.catPcts['Task Completion'],color:'#3a6ec8'}},
    {{label:'Assessment',pct:a.catPcts['Assessment'],color:'#6d35c8'}},
    {{label:'Public Speaking',pct:a.catPcts['Public Speaking'],color:'#0e8f50'}},
    {{label:'Above & Beyond',pct:a.catPcts['Above & Beyond'],color:'#c47a10'}},
    {{label:'Elevate',pct:a.catPcts['Elevate'],color:'#e02b2b'}},
    {{label:'Mimo Coding',pct:a.catPcts['Mimo Coding'],color:'#5c1f2e'}},
  ];
  document.getElementById('indCatBars').innerHTML=cats.map(cat=>`<div class="cat-bar-row">
    <div class="cat-bar-label">${{cat.label}}</div>
    <div class="cat-bar-bg"><div class="cat-bar-fill" style="width:${{cat.pct}}%;background:${{cat.color}}"></div></div>
    <div class="cat-bar-val">${{cat.pct}}%</div>
  </div>`).join('');
  document.getElementById('indObs').innerHTML=a.observations.map(o=>`<div class="obs-item"><div class="obs-icon">💡</div><div class="obs-text">${{o}}</div></div>`).join('');
  document.getElementById('indRecs').innerHTML=a.recommendations.map(r=>`<div class="rec-item">→ ${{r}}</div>`).join('');
}}
renderInd();

// ── ATTENDANCE ────────────────────────────────────────────────────
const att100=ATT.filter(a=>a.pct>=100).length;
document.getElementById('att100').textContent=att100;
document.getElementById('attAvg').textContent=(ATT.length?(ATT.reduce((s,a)=>s+a.present,0)/ATT.length).toFixed(1):0)+' days';
document.getElementById('attPart').textContent=ATT.length-att100;
document.getElementById('attBody').innerHTML=ATT.map((a,i)=>`<tr>
  <td style="color:#b0b8cc;font-weight:700">${{i+1}}</td><td>${{a.name}}</td>
  <td>${{a.present}}</td><td>${{a.total}}</td>
  <td><span class="badge ${{a.pct>=100?'badge-green':'badge-yellow'}}">${{a.pct>=100?'100%':a.pct+'%'}}</span></td>
</tr>`).join('');
mkBar('attChart',ATT.map(a=>a.name.split(' ')[0]),ATT.map(a=>a.present),ATT.map(()=>'#3a6ec8'));

// ── TASKS ─────────────────────────────────────────────────────────
const tMax=maxOf(TASK.map(t=>t.score));
document.getElementById('taskList').innerHTML=TASK.map((t,i)=>`<div class="rank-item">
  <div class="rank-num ${{rnCls(i+1)}}">${{i+1}}</div><div class="avatar av-default">${{ini(t.name)}}</div>
  <div class="rank-name">${{t.name}}</div>${{progBar(t.score,tMax,'#0e8f50')}}<div class="rank-score">${{fmt(t.score)}}</div>
</div>`).join('');
mkBar('taskChart',TASK.map(t=>t.name.split(' ')[0]),TASK.map(t=>t.score),TASK.map(()=>'#0e8f50'));
const aMax=maxOf(ASMT.map(a=>a.score));
document.getElementById('asmtList').innerHTML=ASMT.map((a,i)=>`<div class="rank-item">
  <div class="rank-num ${{rnCls(i+1)}}">${{i+1}}</div><div class="avatar av-default">${{ini(a.name)}}</div>
  <div class="rank-name">${{a.name}}</div>${{progBar(a.score,aMax,'#6d35c8')}}<div class="rank-score">${{a.score.toFixed(1)}}</div>
</div>`).join('');
mkBar('asmtChart',ASMT.map(a=>a.name.split(' ')[0]),ASMT.map(a=>a.score),ASMT.map(()=>'#6d35c8'));

// ── PUBLIC SPEAKING ───────────────────────────────────────────────
const pMax=maxOf(PS.map(p=>p.score));
document.getElementById('psList').innerHTML=PS.map((p,i)=>`<div class="rank-item">
  <div class="rank-num ${{rnCls(i+1)}}">${{i+1}}</div><div class="avatar ${{avCls(i+1)}}">${{ini(p.name)}}</div>
  <div class="rank-name">${{p.name}}</div>${{progBar(p.score,pMax,'#3a6ec8')}}<div class="rank-score">${{fmt(p.score)}}</div>
</div>`).join('');
mkBar('psChart',PS.map(p=>p.name.split(' ')[0]),PS.map(p=>p.score),PS.map(()=>'#3a6ec8'));

// ── ABOVE & BEYOND ────────────────────────────────────────────────
document.getElementById('abBody').innerHTML=AB.map((a,i)=>{{
  const mp=MAIN.find(p=>p.name===a.name);const c=mp?tc(mp.team):'#888';
  return`<tr>
    <td style="color:#b0b8cc;font-weight:700">${{i+1}}</td><td><strong>${{a.name}}</strong></td>
    <td><span class="team-pill" style="background:${{c}}18;color:${{c}}">${{mp?.team||'—'}}</span></td>
    <td style="color:#4a5070">${{a.p1||'—'}}</td><td style="color:#4a5070">${{a.p2&&a.p2!=='—'?a.p2:'—'}}</td>
    <td><strong style="color:#c47a10">${{fmt(a.score)}}</strong></td>
  </tr>`;
}}).join('');

// ── STREAKS ───────────────────────────────────────────────────────
const eMax=maxOf(ELV.map(e=>e.days));
document.getElementById('elvList').innerHTML=ELV.map((e,i)=>`<div class="rank-item">
  <div class="rank-num ${{rnCls(i+1)}}">${{i+1}}</div><div class="avatar av-default">${{ini(e.name)}}</div>
  <div class="rank-name">${{e.name}}</div>${{progBar(e.days,eMax,'#e02b2b')}}<div class="rank-score">${{e.days}}d</div>
  <span class="badge ${{e.pct>=95?'badge-green':e.pct>=80?'badge-blue':'badge-yellow'}}">${{e.pct}}%</span>
</div>`).join('');
const mMax=maxOf(MIMO.map(m=>m.score));
document.getElementById('mimoList').innerHTML=MIMO.map((m,i)=>`<div class="rank-item">
  <div class="rank-num ${{rnCls(i+1)}}">${{i+1}}</div><div class="avatar av-default">${{ini(m.name)}}</div>
  <div class="rank-name">${{m.name}}</div>${{progBar(m.score,mMax,'#5c1f2e')}}<div class="rank-score">${{m.score}}</div>
</div>`).join('');
mkBar('elvChart',ELV.map(e=>e.name.split(' ')[0]),ELV.map(e=>e.days),ELV.map(()=>'#e02b2b'));

// ── EMAIL ─────────────────────────────────────────────────────────
function buildBatchEmail(){{
  const d=new Date().toLocaleDateString('en-GB',{{day:'2-digit',month:'long',year:'numeric'}});
  const subj=`${{ANA.batchName}} — Training Performance Report | ${{d}}`;
  const body=`Dear [Manager's Name],

Please find below the performance summary for ${{ANA.batchName}} of the Agilisium Tech Training Program.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
BATCH OVERVIEW
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Total Participants : ${{ANA.totalParticipants}}
Batch Avg Score   : ${{fmt(ANA.avgTotal)}}
Top Performer     : ${{MAIN[0]?.name}} (${{fmt(MAIN[0]?.total)}})
Need Support      : ${{ANA.supportNeeded.length}} member(s)

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
LEADERBOARD
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
${{MAIN.map(p=>`${{String(p.rank).padStart(2)}}. ${{p.name.padEnd(34)}} ${{String(fmt(p.total)).padStart(7)}}  [${{p.analysis.tier}}]`).join('\\n')}}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SKILL AREA PERFORMANCE (% of max)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
${{Object.entries(ANA.catPcts).map(([k,v])=>`${{k.padEnd(22)}}: ${{v}}%`).join('\\n')}}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
KEY INSIGHTS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
✅ Top Performers:
   ${{ANA.topPerformers.join(', ')}}

⚠️  Members Needing Support:
   ${{ANA.supportNeeded.length?ANA.supportNeeded.join(', '):'None — all members above threshold'}}
   ${{ANA.supportNeeded.length?'Recommend 1:1 coaching sessions.':''}}

📉 Weakest Skill: ${{ANA.weakestCat}} (${{ANA.weakestPct}}% avg)
   Recommend targeted sessions for next batch.

📈 Strongest Skill: ${{ANA.strongestCat}} (${{ANA.strongestPct}}% avg)
   Set as benchmark for future batches.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Auto-generated by Agilisium BatchBoard | ${{d}}

Best regards,
[Your Name]
Agilisium Training Team`;
  return {{subj,body}};
}}
function buildIndEmail(){{
  const p=MAIN[+document.getElementById('indSel').value];const a=p.analysis;
  const d=new Date().toLocaleDateString('en-GB',{{day:'2-digit',month:'long',year:'numeric'}});
  const subj=`Individual Report — ${{p.name}} | ${{ANA.batchName}} | ${{d}}`;
  const body=`Dear [Manager's Name],

Below is the individual performance analysis for ${{p.name}} from ${{ANA.batchName}}.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
MEMBER PROFILE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Name              : ${{p.name}}
Team              : ${{p.team}}
Batch Rank        : #${{p.rank}} of ${{ANA.totalParticipants}}
Performance Tier  : ${{a.tier}}
Total Score       : ${{fmt(p.total)}}
vs Top Scorer     : ${{a.vsTop}}%
vs Batch Average  : ${{a.vsAvg>=0?'+':''}}${{a.vsAvg}}%

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SKILL BREAKDOWN (% of max possible)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
${{Object.entries(a.catPcts).map(([k,v])=>`${{k.padEnd(22)}}: ${{v}}%`).join('\\n')}}

Strongest Area : ${{a.strong}} (${{a.strongPct}}%)
Area to Improve: ${{a.weak}} (${{a.weakPct}}%)

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
OBSERVATIONS & RECOMMENDATIONS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Observations:
${{a.observations.map(o=>`• ${{o}}`).join('\\n')}}

Recommendations:
${{a.recommendations.map(r=>`→ ${{r}}`).join('\\n')}}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Auto-generated by Agilisium BatchBoard | ${{d}}

Best regards,
[Your Name]
Agilisium Training Team`;
  return {{subj,body}};
}}
function openBatchEmail(){{
  const e=buildBatchEmail();
  document.getElementById('modalTitle').textContent='✉️ Batch Email Report';
  document.getElementById('emailSubject').textContent='Subject: '+e.subj;
  document.getElementById('emailBody').textContent=e.body;
  document.getElementById('emailModal').classList.add('open');
}}
function openIndEmail(){{
  const e=buildIndEmail();
  document.getElementById('modalTitle').textContent='✉️ Individual Report';
  document.getElementById('emailSubject').textContent='Subject: '+e.subj;
  document.getElementById('emailBody').textContent=e.body;
  document.getElementById('emailModal').classList.add('open');
}}
function closeModal(){{document.getElementById('emailModal').classList.remove('open');}}
function copyEmail(){{
  const text=document.getElementById('emailSubject').textContent+'\\n\\n'+document.getElementById('emailBody').textContent;
  navigator.clipboard.writeText(text).then(()=>{{
    const btn=document.querySelector('.btn-primary');
    btn.textContent='✅ Copied!';
    setTimeout(()=>btn.textContent='📋 Copy to clipboard',2000);
  }});
}}
document.getElementById('emailModal').addEventListener('click',e=>{{if(e.target===e.currentTarget)closeModal();}});
</script>
</body>
</html>"""

with open("index.html","w",encoding="utf-8") as f:
    f.write(HTML)

print(f"✅ Dashboard generated successfully!")
print(f"   Batch         : {BATCH_NAME}")
print(f"   Participants  : {total_p}")
print(f"   Top scorer    : {top_name}")
print(f"   Avg score     : {round(avg_total,1)}")
print(f"   Needs support : {', '.join(need_sup) if need_sup else 'None'}")
print(f"   Weakest area  : {weakest} ({cat_pcts[weakest]}%)")
print(f"   Strongest area: {strongest} ({cat_pcts[strongest]}%)")
