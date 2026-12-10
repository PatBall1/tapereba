"""Builds finance/financial-model.xlsx and finance/financial-model.md from one set of inputs.

Run:  python build_model.py
Every number lives in INPUTS below. The workbook holds formulas only; this script
re-computes them independently (mini evaluator) and writes the Markdown from those values.
"""
import os, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
A = "assumption"  # basis tag for group assumptions

# id, label, unit, lean, base, growth, basis
INPUTS = [
    ("H", "Scale: community partnerships", "", None, None, None, ""),
    ("listen_y1", "Partnerships in listening phase, year 1", "n", 1, 1, 1, A),
    ("listen_y2", "Partnerships in listening phase, year 2", "n", 0, 1, 1, A),
    ("listen_y3", "Partnerships in listening phase, year 3", "n", 0, 0, 2, A),
    ("cocre_y1", "Partnerships in co-creation phase, year 1", "n", 0, 0, 0, A + ": no co-creation before a full listening phase"),
    ("cocre_y2", "Partnerships in co-creation phase, year 2", "n", 1, 1, 1, A + ": only if the community says yes"),
    ("cocre_y3", "Partnerships in co-creation phase, year 3", "n", 1, 2, 2, A),
    ("H", "Prices", "", None, None, None, ""),
    ("infl", "Annual inflation on non-staff costs", "%", 0.045, 0.045, 0.045, "Assumption (4-5% a year)"),
    ("sal_infl", "Annual salary adjustment", "%", 0.05, 0.05, 0.05, A),
    ("H", "Community time and decisions", "", None, None, None, ""),
    ("council_n", "Council of Communities members per partnership", "people", 6, 6, 6, A),
    ("council_days_l", "Paid council days per member, listening year", "days", 8, 8, 8, A),
    ("council_days_c", "Paid council days per member, co-creation year", "days", 12, 12, 12, A),
    ("day_rate", "Daily rate for community governance, teaching and interpretation", "R$/day", 335, 335, 335, "Federal per diem for places outside state capitals, R$ 335 (Decreto 11.872/2023); no published community day rate found"),
    ("assembly_cost", "Cost of one community assembly (food, fuel, transport of participants)", "R$", 25000, 25000, 25000, "Assumption: no published village-meeting budget found; ask a partner association for a real one"),
    ("assembly_l", "Assemblies per listening year", "n", 2, 2, 2, A),
    ("assembly_c", "Assemblies per co-creation year (includes yearly agreement review and validation)", "n", 3, 3, 3, A),
    ("fund_l", "Community decision fund per listening year (spent as the community decides)", "R$", 80000, 80000, 80000, A),
    ("fund_c", "Community decision fund per co-creation year", "R$", 100000, 100000, 100000, A),
    ("res_n", "Community researchers per co-creation partnership", "people", 3, 4, 4, A),
    ("res_stipend", "Community researcher monthly stipend, half-time (20 hours a week)", "R$/month", 2200, 2200, 2200, "Half-time, so R$ 4,400 full-time equivalent, above the ISA junior field analyst (R$ 4,223) as charter 9.2 requires. For comparison: Prevfogo brigadista R$ 2,128.50/month (edital 29/06/2026); Funai territorial agent R$ 2,452.50 (2025). Check effect on social benefits before formal hiring"),
    ("interp_l", "Interpretation and translation per listening year", "R$", 20000, 20000, 20000, "Assumption. Only published rate found: indigenous-language interpreting R$ 315.52/hour (agency price, public procurement, 2023)"),
    ("interp_c", "Interpretation and translation per co-creation year", "R$", 25000, 25000, 25000, A),
    ("materials_c", "Community-language materials per co-creation year (book, guide, bulletin, video)", "R$", 30000, 30000, 30000, A),
    ("deleg_n", "Community delegates to conferences per co-creation partnership", "people", 1, 2, 2, A),
    ("deleg_cost", "Cost per delegate (travel, per diem, registration)", "R$", 8000, 8000, 8000, A),
    ("H", "Co-creation programme", "", None, None, None, ""),
    ("trips_l", "Field visits per listening year", "n", 2, 3, 3, A),
    ("trips_c", "Field visits per co-creation year", "n", 3, 4, 4, A),
    ("trip_people", "Team members per visit", "people", 2, 3, 3, A),
    ("trip_cost", "Cost per person per visit (flights, charter or boat share, food, per diem)", "R$", 6500, 6500, 6500, "Estimate built from published parts: domestic flight about R$ 1,100 return, bus Goiania-Canarana R$ 670-940 return, pickup freight about R$ 2,000 per trip (shared), 8 days at the R$ 335 per diem. Boat and fuel not found"),
    ("equip_c", "Prototyping and equipment per co-creation year (technology not yet chosen)", "R$", 50000, 80000, 80000, "Assumption, technology not chosen. Reference prices: air sensor US$ 289, acoustic recorder US$ 80-100, satellite internet kit R$ 499; 60% import duty above US$ 50 (May 2026 rule)"),
    ("power_c", "Power and connectivity per co-creation year", "R$", 20000, 25000, 25000, "Assumption. Satellite internet plan R$ 189-619/month (single secondary source)"),
    ("sustain_pct", "Sustainment fund as share of equipment, power and connectivity", "%", 0.25, 0.25, 0.25, A + ": charter 9.3"),
    ("sustain_fix", "Sustainment fund fixed amount per co-creation year (repair training, spare parts)", "R$", 15000, 15000, 15000, A),
    ("data_c", "Data stewardship per co-creation year (community-controlled storage, security)", "R$", 10000, 15000, 15000, A),
    ("ethics_l", "Ethics, authorisation and legal per listening year", "R$", 15000, 15000, 15000, A),
    ("ethics_c", "Ethics, authorisation and legal per co-creation year", "R$", 8000, 8000, 8000, A),
    ("circle", "Listening circle (two independent people, part-time honorarium), per year", "R$", 12000, 24000, 24000, A + ": charter 5.5"),
    ("eval", "Independent evaluation, per year from year 2", "R$", 15000, 25000, 40000, A),
    ("H", "Core team (monthly gross salary, full-time)", "", None, None, None, ""),
    ("sal_coord", "Executive coordinator", "R$/month", 11500, 11500, 11500, "ISA senior adviser, Rede Xingu+, R$ 11,559 (job ad, 2024)"),
    ("sal_liaison", "Community liaison (employed through the community's own association)", "R$/month", 6000, 6000, 6000, "Top of estimated range R$ 4,200-6,000; ISA junior field analyst R$ 4,223 (job ad, 2025). Set high under charter 9.2"),
    ("sal_tech", "Technologist", "R$/month", 9000, 9000, 9000, "Estimate; ISA mid-level adviser band R$ 7,811-10,620 (job ad, 2025) used as proxy"),
    ("sal_fin", "Finance and administration", "R$/month", 6000, 6000, 6000, "Estimate R$ 5,000-8,000; no published ad found"),
    ("sal_comms", "Communications and popular education", "R$/month", 5900, 5900, 5900, "Instituto Peabiru communications analyst R$ 5,927 (edital 14/08/2026)"),
    ("benefit", "Benefits per full-time employee per month (food voucher)", "R$/month", 1400, 1400, 1400, "ISA job ads 2024-2025: R$ 1,337-1,409 food voucher; health plan not costed"),
    ("oncost", "Employer on-costs on salaries (13th salary, holidays, FGTS, social charges)", "%", 0.55, 0.55, 0.55, "Estimate from statutory rates: 49-52% on 12 salaries, 53-56% with dismissal provision; no social-security immunity assumed"),
    ("fte_coord", "FTE: executive coordinator", "FTE", 0.5, 0.8, 1.0, A),
    ("fte_liaison", "FTE: community liaison", "FTE", 0.5, 1.0, 2.0, A),
    ("fte_tech", "FTE: technologist", "FTE", 0.2, 0.3, 0.8, A),
    ("fte_fin", "FTE: finance and administration", "FTE", 0.0, 0.4, 0.6, A + ": lean scenario relies on the host organisation"),
    ("fte_comms", "FTE: communications", "FTE", 0.0, 0.2, 0.4, A),
    ("team_y1", "Share of the core team in post, year 1 (listening year)", "%", 0.5, 0.5, 0.5, A + ": the team grows only after a community says yes"),
    ("team_y2", "Share of the core team in post, year 2", "%", 1.0, 1.0, 1.0, A),
    ("team_y3", "Share of the core team in post, year 3", "%", 1.0, 1.0, 1.0, A),
    ("H", "Organisation", "", None, None, None, ""),
    ("acct", "Accountant, per month", "R$/month", 0, 1600, 1600, "Estimate R$ 800-2,500/month; no published fee for associations found"),
    ("audit", "External audit, per year from year 2", "R$", 0, 15000, 20000, "Weak proxy: R$ 7,000-15,000 for small companies (2026); get quotes. Charter 5.4"),
    ("insurance", "Travel and liability insurance, per year", "R$", 6000, 10000, 15000, A),
    ("it", "Website, hosting, software, per year", "R$", 3000, 5000, 8000, "Assumption; .br domain R$ 40/year, office software free or low-cost for non-profits"),
    ("reg", "Registration and legal set-up (one-off, year 2 in base case)", "R$", 0, 6000, 6000, "Estimate; press figure R$ 750-2,500 plus lawyer; registry fee table not extracted. Charter 11.4"),
    ("intl", "International travel for members abroad, per year", "R$", 13000, 26000, 39000, "London-Brasilia return R$ 4,500-7,200 (aggregators, late 2026); 2, 4 or 6 trips at R$ 6,500"),
    ("report", "Report-back and open accounts (accessible annual report in each community), per year", "R$", 8000, 12000, 18000, A + ": charter 9.5"),
    ("host_pct", "Host organisation fee as share of other spending", "%", 0.08, 0.08, 0.0, "Assumption. One Brazilian fund caps the host share at 5%; a federal pricing annex uses 6%"),
    ("cont_pct", "Contingency as share of spending", "%", 0.07, 0.07, 0.07, A),
    ("reserve_pct", "Contribution to operating reserve as share of spending", "%", 0.03, 0.05, 0.05, "Target 3 months of core costs (common guidance 3-6 months). Restricted grants rarely allow this: needs unrestricted income. Charter 9.7"),
    ("hosted_y1", "Hosted by another organisation in year 1 (1 = yes)", "0/1", 1, 1, 0, A),
    ("hosted_y2", "Hosted by another organisation in year 2 (1 = yes)", "0/1", 1, 1, 0, A),
    ("hosted_y3", "Hosted by another organisation in year 3 (1 = yes)", "0/1", 1, 0, 0, A),
]

# Income pipeline: label, type, y1, y2, y3, probability, basis
INCOME = [
    ("UK-Brazil workshop and partnership grants", "Seed", 200000, 0, 0, 0.35, "British Council Amazonia workshop grants: up to GBP 55,000 per proposal in the 2025 round; a 2027 round is not confirmed. R$ 7.42 per GBP (PTAX 09/12/2026)"),
    ("Small grants from Brazilian socio-environmental and rights funds", "Community funds", 60000, 120000, 120000, 0.45, "Fundo Casa and Fundo Brasil: up to about R$ 60,000 each; the community association applies in its own name and Osibar supports the application"),
    ("Climate philanthropy call, through the host organisation", "Philanthropy", 0, 300000, 300000, 0.25, "Instituto Clima e Sociedade calls: R$ 200,000-700,000 over 18 months; asks for two years of accounts, hence the host"),
    ("UK-led biodiversity capacity grant, Osibar as local partner", "Research", 0, 550000, 550000, 0.20, "Darwin Initiative Capability and Capacity: GBP 75,000-250,000, UK university leads; whether the Upper Xingu is eligible is not confirmed. GBP 150,000 assumed"),
    ("Brazilian research consortium with a community partner", "Research", 0, 250000, 250000, 0.20, "Amazonia+10 Expedicoes (2023): minimum R$ 400,000 per project over 36 months; a research institution must lead and a community member must be on the team"),
    ("Connectivity and conservation-technology grants", "Technology", 0, 200000, 0, 0.25, "Internet Society Foundation: up to US$ 50,000 over 12 months; R$ 5.69 per USD (PTAX 09/12/2026)"),
    ("Fundo Amazonia small grants through intermediaries", "Community funds", 0, 0, 250000, 0.20, "Re-granting ceilings seen: R$ 150,000 over 18 months (2021) and R$ 250,000 over 12 months (2026)"),
    ("Foundations that fund by invitation only", "Philanthropy", 0, 0, 600000, 0.10, "Assumption. These do not take applications; counted at 10% until a relationship exists"),
    ("Individual donors and crowdfunding", "Donations", 15000, 30000, 50000, 0.70, "Assumption"),
]

SCEN = ["Lean (hosted, part-time)", "Base", "Growth"]
YEARS = ["Year 1", "Year 2", "Year 3"]
YC = ["C", "D", "E"]  # year columns on Budget

# ---------------------------------------------------------------- workbook
wb = Workbook()
ARIAL = "Arial"
f_norm = Font(name=ARIAL, size=10)
f_bold = Font(name=ARIAL, size=10, bold=True)
f_title = Font(name=ARIAL, size=14, bold=True)
f_in = Font(name=ARIAL, size=10, color="0000FF")
f_link = Font(name=ARIAL, size=10, color="008000")
f_head = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
fill_head = PatternFill("solid", fgColor="0F3A2C")
fill_sec = PatternFill("solid", fgColor="E7EFE9")
fill_key = PatternFill("solid", fgColor="FFFF00")
fill_tot = PatternFill("solid", fgColor="F3E3C3")
thin = Side(style="thin", color="999999")
MONEY = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
wrap = Alignment(wrap_text=True, vertical="top")


def head(ws, row, labels):
    for i, l in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=l)
        c.font, c.fill, c.alignment = f_head, fill_head, Alignment(wrap_text=True, vertical="center")


# --- Assumptions
wa = wb.active
wa.title = "Assumptions"
wa["A1"] = "Osibar financial model: assumptions (all amounts in Brazilian reais, R$)"
wa["A1"].font = f_title
wa["A3"] = "Scenario selected (1 = Lean, 2 = Base, 3 = Growth)"
wa["A3"].font = f_bold
wa["C3"] = 2
wa["C3"].font, wa["C3"].fill = f_in, fill_key
wa["D3"] = '=INDEX(D5:F5,1,$C$3)'
wa["D3"].font = f_bold
head(wa, 5, ["Input", "Unit", "", SCEN[0], SCEN[1], SCEN[2], "Selected", "Basis (source and date, or assumption)"])
ROW = {}
r = 6
for iid, label, unit, lo, ba, gr, basis in INPUTS:
    if iid == "H":
        c = wa.cell(row=r, column=1, value=label)
        c.font = f_bold
        for col in range(1, 9):
            wa.cell(row=r, column=col).fill = fill_sec
    else:
        ROW[iid] = r
        wa.cell(row=r, column=1, value=label).font = f_norm
        wa.cell(row=r, column=2, value=unit).font = f_norm
        fmt = PCT if unit == "%" else ('0.0' if unit == "FTE" else MONEY)
        for col, v in zip((4, 5, 6), (lo, ba, gr)):
            c = wa.cell(row=r, column=col, value=v)
            c.font, c.number_format = f_in, fmt
        c = wa.cell(row=r, column=7, value=f"=INDEX(D{r}:F{r},1,$C$3)")
        c.font, c.number_format = f_bold, fmt
        c = wa.cell(row=r, column=8, value=basis)
        c.font, c.alignment = f_norm, wrap
        wa.cell(row=r, column=1).alignment = wrap
    r += 1
for col, w in zip("ABCDEFGH", (62, 10, 4, 14, 12, 12, 12, 60)):
    wa.column_dimensions[col].width = w
wa.freeze_panes = "A6"


def a(iid):
    return f"Assumptions!$G${ROW[iid]}"


# --- Budget
wbud = wb.create_sheet("Budget")
wbud["A1"] = "Osibar three-year budget (R$), selected scenario"
wbud["A1"].font = f_title
wbud["A2"] = "=Assumptions!D3"
wbud["A2"].font = f_link
head(wbud, 4, ["Budget line", "Community-controlled? (1 = yes)", "Year 1", "Year 2", "Year 3", "Total", "How it is calculated"])
wbud["A5"], wbud["A6"] = "Price index, non-staff", "Price index, salaries"
wbud["C5"], wbud["C6"] = 1, 1
wbud["D5"], wbud["E5"] = f"=C5*(1+{a('infl')})", f"=D5*(1+{a('infl')})"
wbud["D6"], wbud["E6"] = f"=C6*(1+{a('sal_infl')})", f"=D6*(1+{a('sal_infl')})"
for cell in ("A5", "A6", "C5", "C6", "D5", "D6", "E5", "E6"):
    wbud[cell].font = f_norm
    if cell[0] != "A":
        wbud[cell].number_format = "0.000"


def L(y):
    return a(f"listen_y{y}")


def C(y):
    return a(f"cocre_y{y}")


def lc(y, per_l, per_c):  # per-partnership cost in listening and co-creation phases
    parts = []
    if per_l:
        parts.append(f"{L(y)}*({per_l})")
    if per_c:
        parts.append(f"{C(y)}*({per_c})")
    return "(" + "+".join(parts) + ")"


def staff(role, scaled=True):
    return lambda y, col: f"=({a('sal_' + role)}*(1+{a('oncost')})+{a('benefit')})*12*{a('fte_' + role)}*{col}$6" + (f"*{a(f'team_y{y}')}" if scaled else "")


def infl(expr):
    return lambda y, col: f"={expr(y)}*{col}$5"


Y2 = lambda amount: (lambda y: amount if y >= 2 else "0")
SECTIONS = [
    ("A. Community-controlled", 1, [
        ("Council of Communities: paid time", infl(lambda y: lc(y, f"{a('council_n')}*{a('council_days_l')}*{a('day_rate')}", f"{a('council_n')}*{a('council_days_c')}*{a('day_rate')}")), "members x paid days x daily rate"),
        ("Community assemblies", infl(lambda y: lc(y, f"{a('assembly_l')}*{a('assembly_cost')}", f"{a('assembly_c')}*{a('assembly_cost')}")), "assemblies x cost each"),
        ("Community decision fund", infl(lambda y: lc(y, a('fund_l'), a('fund_c'))), "fixed amount per partnership, spent as the community decides"),
        ("Community researchers", infl(lambda y: lc(y, "", f"{a('res_n')}*12*{a('res_stipend')}")), "researchers x 12 months x half-time stipend"),
        ("Interpretation and translation", infl(lambda y: lc(y, a('interp_l'), a('interp_c'))), "per partnership"),
        ("Community-language materials", infl(lambda y: lc(y, "", a('materials_c'))), "per co-creation partnership"),
        ("Community delegates to conferences", infl(lambda y: lc(y, "", f"{a('deleg_n')}*{a('deleg_cost')}")), "delegates x cost each"),
        ("Community liaison (employed through the community's association)", staff("liaison", False), "(salary x (1 + on-costs) + benefits) x 12 x FTE"),
        ("Sustainment fund (ring-fenced, handed to the community)", infl(lambda y: lc(y, "", f"{a('sustain_pct')}*({a('equip_c')}+{a('power_c')})+{a('sustain_fix')}")), "share of equipment and connectivity, plus fixed amount"),
    ]),
    ("B. Co-creation programme", 0, [
        ("Field visits", infl(lambda y: lc(y, f"{a('trips_l')}*{a('trip_people')}*{a('trip_cost')}", f"{a('trips_c')}*{a('trip_people')}*{a('trip_cost')}")), "visits x people x cost per person"),
        ("Prototyping and equipment", infl(lambda y: lc(y, "", a('equip_c'))), "per co-creation partnership; technology chosen in co-creation"),
        ("Power and connectivity", infl(lambda y: lc(y, "", a('power_c'))), "per co-creation partnership"),
        ("Data stewardship", infl(lambda y: lc(y, "", a('data_c'))), "per co-creation partnership"),
        ("Ethics, authorisation and legal", infl(lambda y: lc(y, a('ethics_l'), a('ethics_c'))), "per partnership"),
        ("Listening circle", infl(lambda y: a('circle')), "per year"),
        ("Independent evaluation", infl(Y2(a('eval'))), "per year from year 2"),
    ]),
    ("C. Core team", 0, [
        ("Executive coordinator", staff("coord"), "(salary x (1 + on-costs) + benefits) x 12 x FTE x share of team in post"),
        ("Technologist", staff("tech"), "as above"),
        ("Finance and administration", staff("fin"), "as above"),
        ("Communications and popular education", staff("comms"), "as above"),
    ]),
    ("D. Organisation", 0, [
        ("Accountant", infl(lambda y: f"{a('acct')}*12*(1-{a(f'hosted_y{y}')})"), "monthly fee x 12, only when not hosted"),
        ("External audit", infl(Y2(a('audit'))), "per year from year 2"),
        ("Insurance", infl(lambda y: a('insurance')), "per year"),
        ("Website, hosting, software", infl(lambda y: a('it')), "per year"),
        ("Registration and legal set-up", lambda y, col: (f"={a('reg')}*{col}$5" if y == 2 else "=0"), "one-off in year 2"),
        ("International travel", infl(lambda y: a('intl')), "per year"),
        ("Report-back and open accounts", infl(lambda y: a('report')), "per year"),
    ]),
]
BROW, SUBROW = {}, {}
r = 8
for title, flag, lines in SECTIONS:
    wbud.cell(row=r, column=1, value=title).font = f_bold
    for col in range(1, 8):
        wbud.cell(row=r, column=col).fill = fill_sec
    r += 1
    first = r
    for label, fn, how in lines:
        BROW[label] = r
        wbud.cell(row=r, column=1, value=label).font = f_norm
        wbud.cell(row=r, column=2, value=flag).font = f_norm
        for y, col in zip((1, 2, 3), YC):
            c = wbud[f"{col}{r}"]
            c.value, c.font, c.number_format = fn(y, col), f_norm, MONEY
        c = wbud[f"F{r}"]
        c.value, c.font, c.number_format = f"=SUM(C{r}:E{r})", f_norm, MONEY
        wbud.cell(row=r, column=7, value=how).font = f_norm
        r += 1
    SUBROW[title] = r
    wbud.cell(row=r, column=1, value="Subtotal " + title).font = f_bold
    for col in YC + ["F"]:
        c = wbud[f"{col}{r}"]
        c.value, c.font, c.number_format, c.fill = f"=SUM({col}{first}:{col}{r-1})", f_bold, MONEY, fill_tot
    r += 2

subs = list(SUBROW.values())
R_DIRECT = r
wbud.cell(row=r, column=1, value="Spending before fee, contingency and reserve").font = f_bold
for col in YC + ["F"]:
    c = wbud[f"{col}{r}"]
    c.value, c.font, c.number_format = "=" + "+".join(f"{col}{s}" for s in subs), f_bold, MONEY
r += 1
R_HOST = r
wbud.cell(row=r, column=1, value="Host organisation fee").font = f_norm
for y, col in zip((1, 2, 3), YC):
    c = wbud[f"{col}{r}"]
    c.value, c.font, c.number_format = f"={col}{R_DIRECT}*{a('host_pct')}*{a(f'hosted_y{y}')}", f_norm, MONEY
wbud[f"F{r}"] = f"=SUM(C{r}:E{r})"
wbud.cell(row=r, column=7, value="share of spending in hosted years").font = f_norm
r += 1
R_CONT = r
wbud.cell(row=r, column=1, value="Contingency").font = f_norm
for col in YC:
    c = wbud[f"{col}{r}"]
    c.value, c.font, c.number_format = f"={col}{R_DIRECT}*{a('cont_pct')}", f_norm, MONEY
wbud[f"F{r}"] = f"=SUM(C{r}:E{r})"
r += 1
R_RES = r
wbud.cell(row=r, column=1, value="Contribution to operating reserve").font = f_norm
for col in YC:
    c = wbud[f"{col}{r}"]
    c.value, c.font, c.number_format = f"={col}{R_DIRECT}*{a('reserve_pct')}", f_norm, MONEY
wbud[f"F{r}"] = f"=SUM(C{r}:E{r})"
r += 1
R_TOTAL = r
wbud.cell(row=r, column=1, value="TOTAL FUNDING NEEDED").font = f_bold
for col in YC + ["F"]:
    c = wbud[f"{col}{r}"]
    c.value, c.font, c.number_format, c.fill = f"=SUM({col}{R_DIRECT}:{col}{R_RES})", f_bold, MONEY, fill_tot
for rr in (R_HOST, R_CONT, R_RES):
    wbud[f"F{rr}"].font, wbud[f"F{rr}"].number_format = f_norm, MONEY
for col, w in zip("ABCDEFG", (58, 16, 14, 14, 14, 14, 62)):
    wbud.column_dimensions[col].width = w
wbud.freeze_panes = "C5"

# --- Income
wi = wb.create_sheet("Income")
wi["A1"] = "Funding pipeline (R$): amounts asked for, weighted by chance of success"
wi["A1"].font = f_title
head(wi, 3, ["Source", "Type", "Year 1 ask", "Year 2 ask", "Year 3 ask", "Chance of success", "Year 1 weighted", "Year 2 weighted", "Year 3 weighted", "Basis"])
r = 4
IFIRST = r
for label, typ, y1, y2, y3, p, basis in INCOME:
    wi.cell(row=r, column=1, value=label).font = f_norm
    wi.cell(row=r, column=1).alignment = wrap
    wi.cell(row=r, column=2, value=typ).font = f_norm
    for col, v in zip("CDE", (y1, y2, y3)):
        wi[f"{col}{r}"].value, wi[f"{col}{r}"].font, wi[f"{col}{r}"].number_format = v, f_in, MONEY
    wi[f"F{r}"].value, wi[f"F{r}"].font, wi[f"F{r}"].number_format = p, f_in, PCT
    for src, dst in zip("CDE", "GHI"):
        wi[f"{dst}{r}"].value, wi[f"{dst}{r}"].font, wi[f"{dst}{r}"].number_format = f"={src}{r}*$F{r}", f_norm, MONEY
    wi.cell(row=r, column=10, value=basis).font = f_norm
    r += 1
ILAST = r - 1
R_ITOT = r
wi.cell(row=r, column=1, value="Total").font = f_bold
for col in "CDEGHI":
    c = wi[f"{col}{r}"]
    c.value, c.font, c.number_format, c.fill = f"=SUM({col}{IFIRST}:{col}{ILAST})", f_bold, MONEY, fill_tot
r += 2
R_NEED, R_GAP, R_GAPFULL = r, r + 1, r + 2
wi.cell(row=R_NEED, column=1, value="Funding needed (from Budget)").font = f_norm
wi.cell(row=R_GAP, column=1, value="Gap against weighted pipeline (negative = shortfall)").font = f_bold
wi.cell(row=R_GAPFULL, column=1, value="Gap if every ask succeeds").font = f_norm
for ycol, wcol, acol in zip(YC, "GHI", "CDE"):
    c = wi[f"{wcol}{R_NEED}"]
    c.value, c.font, c.number_format = f"=Budget!{ycol}{R_TOTAL}", f_link, MONEY
    c = wi[f"{wcol}{R_GAP}"]
    c.value, c.font, c.number_format = f"={wcol}{R_ITOT}-{wcol}{R_NEED}", f_bold, MONEY
    c = wi[f"{wcol}{R_GAPFULL}"]
    c.value, c.font, c.number_format = f"={acol}{R_ITOT}-{wcol}{R_NEED}", f_norm, MONEY
for col, w in zip("ABCDEFGHIJ", (64, 16, 13, 13, 13, 12, 14, 14, 14, 90)):
    wi.column_dimensions[col].width = w

# --- Summary
ws = wb.create_sheet("Summary")
ws["A1"] = "Osibar financial model: summary (R$)"
ws["A1"].font = f_title
ws["A2"] = "=Assumptions!D3"
ws["A2"].font = f_link
head(ws, 4, ["", "Year 1", "Year 2", "Year 3", "Total", "Charter rule"])
SROWS = [
    ("A. Community-controlled", lambda c: f"=Budget!{c}{SUBROW['A. Community-controlled']}", MONEY, ""),
    ("B. Co-creation programme", lambda c: f"=Budget!{c}{SUBROW['B. Co-creation programme']}", MONEY, ""),
    ("C. Core team", lambda c: f"=Budget!{c}{SUBROW['C. Core team']}", MONEY, ""),
    ("D. Organisation", lambda c: f"=Budget!{c}{SUBROW['D. Organisation']}", MONEY, ""),
    ("Host fee, contingency, reserve", lambda c: f"=Budget!{c}{R_HOST}+Budget!{c}{R_CONT}+Budget!{c}{R_RES}", MONEY, ""),
    ("Total funding needed", lambda c: f"=Budget!{c}{R_TOTAL}", MONEY, ""),
    ("Community-controlled share of total", lambda c: f"=IF(Budget!{c}{R_TOTAL}=0,0,Budget!{c}{SUBROW['A. Community-controlled']}/Budget!{c}{R_TOTAL})", PCT, "At least 40% (9.1)"),
    ("Indirect share (organisation + host fee) of total", lambda c: f"=IF(Budget!{c}{R_TOTAL}=0,0,(Budget!{c}{SUBROW['D. Organisation']}+Budget!{c}{R_HOST})/Budget!{c}{R_TOTAL})", PCT, "At most 15% (9.7)"),
    ("Core team share of total", lambda c: f"=IF(Budget!{c}{R_TOTAL}=0,0,Budget!{c}{SUBROW['C. Core team']}/Budget!{c}{R_TOTAL})", PCT, ""),
]
SR = {}
r = 5
for label, fn, fmt, rule in SROWS:
    SR[label] = r
    ws.cell(row=r, column=1, value=label).font = f_bold if "Total" in label or "share" in label else f_norm
    for bc, sc in zip(YC + ["F"], "BCDE"):
        c = ws[f"{sc}{r}"]
        c.value, c.font, c.number_format = fn(bc), f_link, fmt
    ws.cell(row=r, column=6, value=rule).font = f_norm
    r += 1
r += 1
SR["weighted"], SR["gap"] = r, r + 1
ws.cell(row=r, column=1, value="Weighted funding pipeline").font = f_norm
ws.cell(row=r + 1, column=1, value="Gap (negative = shortfall)").font = f_bold
for wcol, sc in zip("GHI", "BCD"):
    c = ws[f"{sc}{r}"]
    c.value, c.font, c.number_format = f"=Income!{wcol}{R_ITOT}", f_link, MONEY
    c = ws[f"{sc}{r+1}"]
    c.value, c.font, c.number_format = f"=Income!{wcol}{R_GAP}", f_link, MONEY
for rr in (r, r + 1):
    c = ws[f"E{rr}"]
    c.value, c.font, c.number_format = f"=SUM(B{rr}:D{rr})", f_bold, MONEY
r += 3
SR["reserve"] = r
ws.cell(row=r, column=1, value="Operating reserve at year end").font = f_norm
ws[f"B{r}"] = f"=Budget!C{R_RES}"
ws[f"C{r}"] = f"=B{r}+Budget!D{R_RES}"
ws[f"D{r}"] = f"=C{r}+Budget!E{R_RES}"
SR["months"] = r + 1
ws.cell(row=r + 1, column=1, value="Reserve in months of core costs (team + organisation)").font = f_norm
for bc, sc in zip(YC, "BCD"):
    ws[f"{sc}{r}"].font, ws[f"{sc}{r}"].number_format = f_norm, MONEY
    c = ws[f"{sc}{r+1}"]
    core = f"(Budget!{bc}{SUBROW['C. Core team']}+Budget!{bc}{SUBROW['D. Organisation']})"
    c.value, c.font, c.number_format = f"=IF({core}=0,0,{sc}{r}/({core}/12))", f_norm, "0.0"
ws.cell(row=r + 1, column=6, value="Target: 3 months (9.7)").font = f_norm
for col, w in zip("ABCDEF", (52, 14, 14, 14, 14, 26)):
    ws.column_dimensions[col].width = w

# --- Pilot: one listening year with one community (independent of the scenario selector)
wp = wb.create_sheet("Pilot")
wp["A1"] = "Pilot: one listening year with one community (R$)"
wp["A1"].font = f_title
wp["A2"] = "Twelve months, hosted, no equipment bought. Prices come from the Lean column of Assumptions; the pilot's own inputs are the blue cells below."
wp["A2"].font = f_norm
head(wp, 4, ["Pilot input", "Value", "", "Basis"])
PILOT_IN = [
    ("p_fund", "Community decision fund for the pilot year", 60000, MONEY, "Assumption: spent as the community decides; lean scenario uses 80,000"),
    ("p_fte_liaison", "FTE: community liaison (employed through the community's association)", 0.5, "0.00", "Assumption: half-time for the year"),
    ("p_fte_coord", "FTE: coordinator", 0.2, "0.00", "Assumption: one day a week"),
    ("p_fte_tech", "FTE: technologist", 0.1, "0.00", "Assumption: listens and advises, builds nothing"),
    ("p_trips", "Field visits", 2, "0", "Assumption: one to hear the invitation, one to report back"),
    ("p_people", "Team members per visit", 2, "0", "Assumption"),
    ("p_intl", "International travel", 6500, MONEY, "One return trip for a member abroad"),
    ("p_host", "Host organisation fee as share of spending", 0.08, PCT, "Same as the lean scenario"),
    ("p_cont", "Contingency as share of spending", 0.07, PCT, "Same as the lean scenario; no reserve, since seed grants rarely allow one"),
]
PIN = {}
r = 5
for iid, label, v, fmt, basis in PILOT_IN:
    PIN[iid] = f"$B${r}"
    wp.cell(row=r, column=1, value=label).font = f_norm
    c = wp.cell(row=r, column=2, value=v)
    c.font, c.number_format = f_in, fmt
    wp.cell(row=r, column=4, value=basis).font = f_norm
    r += 1
r += 1
head(wp, r, ["Budget line", "Amount", "Community-controlled? (1 = yes)", "How it is calculated"])
r += 1


def lean(iid):
    return f"Assumptions!$D${ROW[iid]}"


def pstaff(role, fte):
    return f"=({lean('sal_' + role)}*(1+{lean('oncost')})+{lean('benefit')})*12*{PIN[fte]}"


PILOT = [
    ("A. Community-controlled", 1, [
        ("Council of Communities: paid time", f"={lean('council_n')}*{lean('council_days_l')}*{lean('day_rate')}", "members x paid days x daily rate"),
        ("Community assemblies", f"={lean('assembly_l')}*{lean('assembly_cost')}", "assemblies x cost each"),
        ("Community decision fund", f"={PIN['p_fund']}", "spent as the community decides"),
        ("Interpretation and translation", f"={lean('interp_l')}", "listening year"),
        ("Community liaison (employed through the community's association)", pstaff("liaison", "p_fte_liaison"), "(salary x (1 + on-costs) + benefits) x 12 x FTE"),
    ]),
    ("B. Co-creation programme", 0, [
        ("Field visits", f"={PIN['p_trips']}*{PIN['p_people']}*{lean('trip_cost')}", "visits x people x cost per person"),
        ("Ethics, authorisation and legal", f"={lean('ethics_l')}", "listening year"),
        ("Listening circle", f"={lean('circle')}", "two independent people, part-time"),
    ]),
    ("C. Core team", 0, [
        ("Coordinator", pstaff("coord", "p_fte_coord"), "(salary x (1 + on-costs) + benefits) x 12 x FTE"),
        ("Technologist", pstaff("tech", "p_fte_tech"), "as above"),
    ]),
    ("D. Organisation", 0, [
        ("Insurance", f"={lean('insurance')}", "per year"),
        ("Website, hosting, software", f"={lean('it')}", "per year"),
        ("International travel", f"={PIN['p_intl']}", "one trip"),
        ("Report-back and open accounts", f"={lean('report')}", "accessible report presented in the community"),
    ]),
]
PROW, PSUB = {}, {}
for title, flag, lines in PILOT:
    wp.cell(row=r, column=1, value=title).font = f_bold
    for col in range(1, 5):
        wp.cell(row=r, column=col).fill = fill_sec
    r += 1
    first = r
    for label, formula, how in lines:
        PROW[label] = r
        wp.cell(row=r, column=1, value=label).font = f_norm
        c = wp.cell(row=r, column=2, value=formula)
        c.font, c.number_format = (f_link if formula.startswith("=Assumptions") else f_norm), MONEY
        wp.cell(row=r, column=3, value=flag).font = f_norm
        wp.cell(row=r, column=4, value=how).font = f_norm
        r += 1
    PSUB[title] = r
    wp.cell(row=r, column=1, value="Subtotal " + title).font = f_bold
    c = wp.cell(row=r, column=2, value=f"=SUM(B{first}:B{r-1})")
    c.font, c.number_format, c.fill = f_bold, MONEY, fill_tot
    r += 2
PR = {}
tail = [
    ("direct", "Spending before fee and contingency", "=" + "+".join(f"B{x}" for x in PSUB.values()), MONEY, f_bold, ""),
    ("host", "Host organisation fee", None, MONEY, f_norm, "share of spending"),
    ("cont", "Contingency", None, MONEY, f_norm, "share of spending"),
    ("total", "TOTAL FOR THE PILOT YEAR", None, MONEY, f_bold, ""),
    ("share", "Community-controlled share of total", None, PCT, f_bold, "At least 40% (charter 9.1)"),
    ("indirect", "Indirect share (organisation + host fee) of total", None, PCT, f_bold, "At most 15% (charter 9.7)"),
    ("ratio", "Highest full-time salary as a multiple of the lowest paid rate (full-time equivalent)", None, "0.0", f_bold, "At most 3 (charter 9.4); lowest is the community researcher stipend, doubled from half-time"),
    ("asks", "Year-1 asks in the funding pipeline (Income sheet)", None, MONEY, f_norm, "if every year-1 application succeeded"),
    ("weighted", "Year-1 pipeline weighted by chance of success", None, MONEY, f_norm, ""),
    ("gap_all", "Gap if every year-1 ask succeeds (negative = shortfall)", None, MONEY, f_bold, ""),
    ("gap_w", "Gap against the weighted pipeline (negative = shortfall)", None, MONEY, f_bold, ""),
]
for key, label, formula, fmt, font, note in tail:
    if key == "asks":
        r += 1
    PR[key] = r
    if key == "host":
        formula = f"=B{PR['direct']}*{PIN['p_host']}"
    elif key == "cont":
        formula = f"=B{PR['direct']}*{PIN['p_cont']}"
    elif key == "total":
        formula = f"=SUM(B{PR['direct']}:B{PR['cont']})"
    elif key == "share":
        formula = f"=IF(B{PR['total']}=0,0,B{PSUB['A. Community-controlled']}/B{PR['total']})"
    elif key == "indirect":
        formula = f"=IF(B{PR['total']}=0,0,(B{PSUB['D. Organisation']}+B{PR['host']})/B{PR['total']})"
    elif key == "ratio":
        formula = f"={lean('sal_coord')}/({lean('res_stipend')}*2)"
    elif key == "asks":
        formula = f"=Income!C{R_ITOT}"
    elif key == "weighted":
        formula = f"=Income!G{R_ITOT}"
    elif key == "gap_all":
        formula = f"=B{PR['asks']}-B{PR['total']}"
    elif key == "gap_w":
        formula = f"=B{PR['weighted']}-B{PR['total']}"
    wp.cell(row=r, column=1, value=label).font = font
    c = wp.cell(row=r, column=2, value=formula)
    c.font, c.number_format = (f_link if key in ("asks", "weighted") else font), fmt
    if key == "total":
        c.fill = fill_tot
    wp.cell(row=r, column=4, value=note).font = f_norm
    r += 1
for col, w in zip("ABCD", (72, 14, 16, 78)):
    wp.column_dimensions[col].width = w

# --- Read me
wr = wb.create_sheet("Read me", 0)
notes = [
    ("Osibar financial model (draft 0.1, 10 December 2026)", f_title),
    ("Draft for discussion by Grupo Taperebá. Not a funded budget. Nothing here has been agreed with any community.", f_norm),
    ("", f_norm),
    ("How to use it", f_bold),
    ("1. Change inputs only on the Assumptions sheet. Blue text marks an input. The yellow cell selects the scenario.", f_norm),
    ("2. Budget, Income and Summary are formulas. Black text is a calculation; green text is a link to another sheet.", f_norm),
    ("3. On the Income sheet, the asks and chances of success (blue) are placeholders to replace with real applications.", f_norm),
    ("4. Each input has a Basis column: a source with a date, or the word 'assumption'. Replace assumptions with quotes as they arrive.", f_norm),
    ("", f_norm),
    ("What the model is built to show", f_bold),
    ("- A listening phase with its own budget that can end in 'no' (charter 6.3).", f_norm),
    ("- Money controlled by the community as its own category, with a 40% floor (charter 9.1).", f_norm),
    ("- The cost of 'after the project' set aside before equipment is bought (charter 9.3).", f_norm),
    ("- Costs driven by the number of partnerships, so the technology line stays open until co-creation.", f_norm),
    ("", f_norm),
    ("The Pilot sheet", f_bold),
    ("One listening year with one community, about the size of a single seed grant. It does not depend on the scenario selector; change its blue cells on the Pilot sheet itself.", f_norm),
    ("", f_norm),
    ("The Upper Xingu is used only as the worked example for travel costs. Amounts are in Brazilian reais at December 2026 prices.", f_norm),
]
for i, (t, f) in enumerate(notes, 1):
    wr.cell(row=i, column=1, value=t).font = f
wr.column_dimensions["A"].width = 120

OUT = os.path.join(HERE, "financial-model.xlsx")


# ---------------------------------------------------------------- independent evaluator
def evaluate(book, scenario):
    cache = {}

    def val(sheet, ref):
        ref = ref.replace("$", "")
        key = (sheet, ref)
        if key in cache:
            return cache[key]
        v = book[sheet][ref].value
        if sheet == "Assumptions" and ref == "C3":
            v = scenario
        if isinstance(v, str) and v.startswith("="):
            v = calc(sheet, v[1:])
        cache[key] = 0 if v is None else v
        return cache[key]

    def rng(sheet, a1, b1):
        a1, b1 = a1.replace("$", ""), b1.replace("$", "")
        ca, ra = re.match(r"([A-Z]+)(\d+)", a1).groups()
        cb, rb = re.match(r"([A-Z]+)(\d+)", b1).groups()
        from openpyxl.utils import column_index_from_string as ci
        return [val(sheet, f"{get_column_letter(c)}{rw}") for rw in range(int(ra), int(rb) + 1) for c in range(ci(ca), ci(cb) + 1)]

    def calc(sheet, expr):
        ref = r"\$?[A-Z]{1,2}\$?\d+"
        sh = r"(?:(?:'([^']+)'|([A-Za-z_]+))!)?"
        expr = re.sub(sh + f"({ref}):({ref})", lambda m: f"R({(m.group(1) or m.group(2) or sheet)!r},{m.group(3)!r},{m.group(4)!r})", expr)
        expr = re.sub(sh + f"(?<![\\w'])({ref})(?![\\w'(])", lambda m: f"V({(m.group(1) or m.group(2) or sheet)!r},{m.group(3)!r})", expr)
        expr = expr.replace("=", "==")
        env = {"R": rng, "V": val, "SUM": lambda *xs: sum(sum(x) if isinstance(x, list) else x for x in xs),
               "INDEX": lambda lst, _r, n: lst[int(n) - 1], "IF": lambda c, t, f: t if c else f}
        return eval(expr, {"__builtins__": {}}, env)

    return val


def md_money(x):
    return f"{x:,.0f}"


if __name__ == "__main__":
    from openpyxl.workbook.properties import CalcProperties
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(OUT)
    res = {}
    for s in (1, 2, 3):
        v = evaluate(wb, s)
        d = {"cat": {}, "lines": {}}
        for title in SUBROW:
            d["cat"][title] = [v("Budget", f"{c}{SUBROW[title]}") for c in YC + ["F"]]
        for label, row in BROW.items():
            d["lines"][label] = [v("Budget", f"{c}{row}") for c in YC + ["F"]]
        d["other"] = [sum(v("Budget", f"{c}{rr}") for rr in (R_HOST, R_CONT, R_RES)) for c in YC + ["F"]]
        d["total"] = [v("Budget", f"{c}{R_TOTAL}") for c in YC + ["F"]]
        d["share"] = [v("Summary", f"{c}{SR['Community-controlled share of total']}") for c in "BCDE"]
        d["indirect"] = [v("Summary", f"{c}{SR['Indirect share (organisation + host fee) of total']}") for c in "BCDE"]
        d["team"] = [v("Summary", f"{c}{SR['Core team share of total']}") for c in "BCDE"]
        d["weighted"] = [v("Income", f"{c}{R_ITOT}") for c in "GHI"]
        d["asks"] = [v("Income", f"{c}{R_ITOT}") for c in "CDE"]
        d["gap"] = [v("Income", f"{c}{R_GAP}") for c in "GHI"]
        d["months"] = [v("Summary", f"{c}{SR['months']}") for c in "BCD"]
        res[s] = d
    v = evaluate(wb, 1)
    res["pilot"] = {
        "lines": {k: v("Pilot", f"B{r_}") for k, r_ in PROW.items()},
        "cat": {k: v("Pilot", f"B{r_}") for k, r_ in PSUB.items()},
        **{k: v("Pilot", f"B{r_}") for k, r_ in PR.items()},
    }
    import json
    json.dump(res, open(os.path.join(HERE, "model-values.json"), "w"), indent=1)
    b = res[2]
    out = []
    out.append("# Osibar: financial model (draft 0.1)\n")
    out.append("**Status.** Draft for discussion by Grupo Taperebá, 10 December 2026. It is not a funded budget and nothing in it has been agreed with any community. The workbook is [financial-model.xlsx](financial-model.xlsx); this page is generated from the same inputs by `build_model.py`. Charter: [../charter/charter.md](../charter/charter.md).\n")
    out.append("All amounts are in Brazilian reais (R$) at December 2026 prices, with yearly adjustments.\n")
    pl = res["pilot"]
    out.append("## Start here: a one-year pilot\n")
    out.append(f"The first thing to fund is one listening year with one community: twelve months, hosted by an existing organisation, no equipment bought. It costs about **R$ {md_money(round(pl['total'], -3))}**, of which {pl['share']:.0%} is controlled by the community or paid directly to it; indirect costs are {pl['indirect']:.0%}. If the community says no, that is a result and the spending stops there.\n")
    out.append("| Pilot year | R$ |\n|---|--:|")
    for title, flag, lines in PILOT:
        out.append(f"| **{title}** | **{md_money(pl['cat'][title])}** |")
        for label, _f, _h in lines:
            out.append(f"| {label} | {md_money(pl['lines'][label])} |")
    out.append(f"| Host organisation fee | {md_money(pl['host'])} |")
    out.append(f"| Contingency | {md_money(pl['cont'])} |")
    out.append(f"| **Total** | **{md_money(pl['total'])}** |")
    out.append("")
    out.append(f"The year-1 applications in the pipeline below add up to R$ {md_money(pl['asks'])} if all succeed (R$ {md_money(pl['weighted'])} weighted by chance), so the pilot is not yet covered: the shortfall is R$ {md_money(-pl['gap_all'])} even if every application succeeds. Closing it means asking the seed grant for an amount nearer its ceiling, or cutting the decision fund and visits. The pilot's own inputs are on the Pilot sheet of the workbook.\n")
    out.append("## Three scenarios for what could follow\n")
    out.append("| | Year 1 | Year 2 | Year 3 | Three years | Community-controlled share | Indirect share |\n|---|--:|--:|--:|--:|--:|--:|")
    for s in (1, 2, 3):
        d = res[s]
        out.append(f"| {SCEN[s-1]} | {md_money(d['total'][0])} | {md_money(d['total'][1])} | {md_money(d['total'][2])} | {md_money(d['total'][3])} | {d['share'][3]:.0%} | {d['indirect'][3]:.0%} |")
    out.append("")
    out.append("- **Lean:** run inside a host organisation with a part-time team and one partnership.\n- **Base:** a full-time coordinator and community liaison; one partnership in co-creation from year 2 and a second from year 3; registration as an association in year 2, independent from year 3.\n- **Growth:** an independent organisation from the start with a larger team, two partnerships in co-creation and two more in the listening phase by year 3.\n")
    out.append("## Base case by category\n")
    out.append("| Category | Year 1 | Year 2 | Year 3 | Three years |\n|---|--:|--:|--:|--:|")
    for title in SUBROW:
        out.append(f"| {title} | " + " | ".join(md_money(x) for x in b["cat"][title]) + " |")
    out.append("| Host fee, contingency, reserve | " + " | ".join(md_money(x) for x in b["other"]) + " |")
    out.append("| **Total funding needed** | " + " | ".join(f"**{md_money(x)}**" for x in b["total"]) + " |")
    out.append("| Community-controlled share | " + " | ".join(f"{x:.0%}" for x in b["share"]) + " |")
    out.append("| Core team share | " + " | ".join(f"{x:.0%}" for x in b["team"]) + " |")
    out.append("| Indirect share | " + " | ".join(f"{x:.0%}" for x in b["indirect"]) + " |")
    out.append("")
    out.append("## Base case by line\n")
    out.append("| Line | Year 1 | Year 2 | Year 3 | Three years |\n|---|--:|--:|--:|--:|")
    for title, flag, lines in SECTIONS:
        out.append(f"| **{title}** | | | | |")
        for label, _fn, _how in lines:
            out.append(f"| {label} | " + " | ".join(md_money(x) for x in b["lines"][label]) + " |")
    out.append("")
    out.append("## Funding pipeline against the base case\n")
    out.append("| | Year 1 | Year 2 | Year 3 |\n|---|--:|--:|--:|")
    out.append("| Asked for | " + " | ".join(md_money(x) for x in b["asks"]) + " |")
    out.append("| Weighted by chance of success | " + " | ".join(md_money(x) for x in b["weighted"]) + " |")
    out.append("| Funding needed | " + " | ".join(md_money(x) for x in b["total"][:3]) + " |")
    out.append("| Gap against weighted pipeline | " + " | ".join(md_money(x) for x in b["gap"]) + " |")
    out.append("")
    wsum, asum = sum(b["weighted"]), sum(b["asks"])
    out.append(f"Over three years the weighted pipeline is R$ {md_money(wsum)}: {wsum/res[1]['total'][3]:.0%} of the lean scenario and {wsum/b['total'][3]:.0%} of the base case. If every application succeeded it would be R$ {md_money(asum)}: {asum/res[1]['total'][3]:.0%} of lean and {asum/b['total'][3]:.0%} of base.")
    out.append("")
    out.append("| Source | Year 1 ask | Year 2 ask | Year 3 ask | Chance | Basis |\n|---|--:|--:|--:|--:|---|")
    for label, typ, y1, y2, y3, pr, basis in INCOME:
        out.append(f"| {label} | {md_money(y1)} | {md_money(y2)} | {md_money(y3)} | {pr:.0%} | {basis} |")
    out.append("")
    out.append(open(os.path.join(HERE, "narrative.md"), encoding="utf-8").read() if os.path.exists(os.path.join(HERE, "narrative.md")) else "")
    open(os.path.join(HERE, "financial-model.md"), "w", encoding="utf-8").write("\n".join(out))
    print("Pilot", {k: round(x, 3) for k, x in res["pilot"].items() if not isinstance(x, dict)})
    for s in (1, 2, 3):
        d = res[s]
        print(SCEN[s-1], [round(x) for x in d["total"]], "share", [round(x, 3) for x in d["share"]], "indirect", [round(x, 3) for x in d["indirect"]], "gap", [round(x) for x in d["gap"]], "months", [round(x, 1) for x in d["months"]])
