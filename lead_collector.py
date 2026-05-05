"""
Lead Generation Automation Script
Collects NGO/nonprofit lead data from public sources,
cleans it, generates guessed emails, and exports to Excel.
"""
import requests, re, time, logging
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
log = logging.getLogger(__name__)

# ── 1. DATA SOURCES ───────────────────────────────────────────────────────────

CURATED = [
    {"Name":"Amnesty International","Website":"https://www.amnesty.org","Location":"London, UK","Email":"contactus@amnesty.org","LinkedIn":"https://linkedin.com/company/amnesty-international","Description":"Global human rights organisation","Source":"Curated"},
    {"Name":"Médecins Sans Frontières","Website":"https://www.msf.org","Location":"Geneva, Switzerland","Email":"office-gva@geneva.msf.org","LinkedIn":"https://linkedin.com/company/msf","Description":"International medical humanitarian organisation","Source":"Curated"},
    {"Name":"WWF International","Website":"https://www.worldwildlife.org","Location":"Gland, Switzerland","Email":"wwf@wwf.org","LinkedIn":"https://linkedin.com/company/wwf","Description":"Leading conservation organisation","Source":"Curated"},
    {"Name":"Oxfam International","Website":"https://www.oxfam.org","Location":"Oxford, UK","Email":"enquiries@oxfam.org.uk","LinkedIn":"https://linkedin.com/company/oxfam","Description":"Confederation fighting poverty and injustice","Source":"Curated"},
    {"Name":"CARE International","Website":"https://www.care-international.org","Location":"Geneva, Switzerland","Email":"info@care-international.org","LinkedIn":"https://linkedin.com/company/care-international","Description":"Humanitarian aid organisation","Source":"Curated"},
    {"Name":"Save the Children","Website":"https://www.savethechildren.org","Location":"London, UK","Email":"info@savethechildren.org","LinkedIn":"https://linkedin.com/company/save-the-children","Description":"Children's rights and aid NGO","Source":"Curated"},
    {"Name":"Human Rights Watch","Website":"https://www.hrw.org","Location":"New York, USA","Email":"hrwpress@hrw.org","LinkedIn":"https://linkedin.com/company/human-rights-watch","Description":"Independent human rights research organisation","Source":"Curated"},
    {"Name":"BRAC","Website":"https://www.brac.net","Location":"Dhaka, Bangladesh","Email":"info@brac.net","LinkedIn":"https://linkedin.com/company/brac","Description":"World's largest development NGO","Source":"Curated"},
    {"Name":"International Rescue Committee","Website":"https://www.rescue.org","Location":"New York, USA","Email":"irc@rescue.org","LinkedIn":"https://linkedin.com/company/international-rescue-committee","Description":"Refugee and crisis response","Source":"Curated"},
    {"Name":"Doctors Without Borders USA","Website":"https://www.doctorswithoutborders.org","Location":"New York, USA","Email":"info@newyork.msf.org","LinkedIn":"https://linkedin.com/company/doctors-without-borders","Description":"Medical aid in conflict zones","Source":"Curated"},
    {"Name":"UNICEF","Website":"https://www.unicef.org","Location":"New York, USA","Email":"info@unicef.org","LinkedIn":"https://linkedin.com/company/unicef","Description":"UN children's fund","Source":"Curated"},
    {"Name":"UNHCR","Website":"https://www.unhcr.org","Location":"Geneva, Switzerland","Email":"hqpi00@unhcr.org","LinkedIn":"https://linkedin.com/company/unhcr","Description":"UN Refugee Agency","Source":"Curated"},
    {"Name":"World Food Programme","Website":"https://www.wfp.org","Location":"Rome, Italy","Email":"wfpinfo@wfp.org","LinkedIn":"https://linkedin.com/company/world-food-programme","Description":"UN agency fighting hunger","Source":"Curated"},
    {"Name":"Greenpeace International","Website":"https://www.greenpeace.org","Location":"Amsterdam, Netherlands","Email":"supporter.services@greenpeace.org","LinkedIn":"https://linkedin.com/company/greenpeace","Description":"Environmental campaigning organisation","Source":"Curated"},
    {"Name":"ActionAid International","Website":"https://www.actionaid.org","Location":"Johannesburg, South Africa","Email":"mail@actionaid.org","LinkedIn":"https://linkedin.com/company/actionaid","Description":"Anti-poverty and social justice NGO","Source":"Curated"},
    {"Name":"Plan International","Website":"https://plan-international.org","Location":"Woking, UK","Email":"info@plan-international.org","LinkedIn":"https://linkedin.com/company/plan-international","Description":"Children's rights and equality NGO","Source":"Curated"},
    {"Name":"Islamic Relief Worldwide","Website":"https://www.islamic-relief.org","Location":"Birmingham, UK","Email":"info@islamic-relief.org","LinkedIn":"https://linkedin.com/company/islamic-relief","Description":"Humanitarian and development organisation","Source":"Curated"},
    {"Name":"PATH","Website":"https://www.path.org","Location":"Seattle, USA","Email":"info@path.org","LinkedIn":"https://linkedin.com/company/path-global","Description":"Global health innovation nonprofit","Source":"Curated"},
    {"Name":"Mercy Corps","Website":"https://www.mercycorps.org","Location":"Portland, USA","Email":"info@mercycorps.org","LinkedIn":"https://linkedin.com/company/mercy-corps","Description":"Humanitarian aid in difficult places","Source":"Curated"},
    {"Name":"Global Fund","Website":"https://www.theglobalfund.org","Location":"Geneva, Switzerland","Email":"info@theglobalfund.org","LinkedIn":"https://linkedin.com/company/the-global-fund","Description":"Financing AIDS/TB/Malaria programs","Source":"Curated"},
    {"Name":"Transparency International","Website":"https://www.transparency.org","Location":"Berlin, Germany","Email":"ti@transparency.org","LinkedIn":"https://linkedin.com/company/transparency-international","Description":"Anti-corruption NGO","Source":"Curated"},
    {"Name":"International Federation of Red Cross","Website":"https://www.ifrc.org","Location":"Geneva, Switzerland","Email":"secretariat@ifrc.org","LinkedIn":"https://linkedin.com/company/ifrc","Description":"Humanitarian network","Source":"Curated"},
    {"Name":"Partners in Health","Website":"https://www.pih.org","Location":"Boston, USA","Email":"info@pih.org","LinkedIn":"https://linkedin.com/company/partners-in-health","Description":"Global health equity organisation","Source":"Curated"},
    {"Name":"International Crisis Group","Website":"https://www.crisisgroup.org","Location":"Brussels, Belgium","Email":"brussels@crisisgroup.org","LinkedIn":"https://linkedin.com/company/international-crisis-group","Description":"Conflict prevention research","Source":"Curated"},
    {"Name":"Global Witness","Website":"https://www.globalwitness.org","Location":"London, UK","Email":"mail@globalwitness.org","LinkedIn":"https://linkedin.com/company/global-witness","Description":"Investigations into corruption","Source":"Curated"},
    {"Name":"One Campaign","Website":"https://www.one.org","Location":"Washington DC, USA","Email":"info@one.org","LinkedIn":"https://linkedin.com/company/one-campaign","Description":"Advocacy for ending extreme poverty","Source":"Curated"},
    {"Name":"Direct Relief","Website":"https://www.directrelief.org","Location":"Santa Barbara, USA","Email":"info@directrelief.org","LinkedIn":"https://linkedin.com/company/direct-relief","Description":"Emergency medical aid nonprofit","Source":"Curated"},
    {"Name":"Natural Resources Defense Council","Website":"https://www.nrdc.org","Location":"New York, USA","Email":"nrdcinfo@nrdc.org","LinkedIn":"https://linkedin.com/company/natural-resources-defense-council","Description":"Environmental advocacy","Source":"Curated"},
    {"Name":"Engineers Without Borders","Website":"https://www.ewb-international.org","Location":"London, UK","Email":"info@ewb-international.org","LinkedIn":"https://linkedin.com/company/ewb-international","Description":"Engineering solutions for communities","Source":"Curated"},
    {"Name":"Habitat for Humanity International","Website":"https://www.habitat.org","Location":"Atlanta, USA","Email":"publicinfo@habitat.org","LinkedIn":"https://linkedin.com/company/habitat-for-humanity","Description":"Housing nonprofit","Source":"Curated"},
]

def scrape_wikipedia_ngos() -> list:
    leads = []
    url = "https://en.wikipedia.org/wiki/List_of_non-governmental_organizations"
    try:
        r = requests.get(url, timeout=12, headers={"User-Agent": "LeadGenBot/1.0"})
        soup = BeautifulSoup(r.text, "html.parser")
        content = soup.find("div", {"class": "mw-content-text"})
        for li in (content.find_all("li") if content else [])[:80]:
            a = li.find("a", href=True)
            if not a or not a["href"].startswith("/wiki/"):
                continue
            name = a.get_text(strip=True)
            if not name or len(name) < 5 or "List" in name:
                continue
            leads.append({
                "Name": name, "Website": "https://en.wikipedia.org" + a["href"],
                "Location": "", "Email": "", "LinkedIn": "",
                "Description": li.get_text(strip=True)[:100], "Source": "Wikipedia",
            })
    except Exception as e:
        log.warning(f"Wikipedia scrape skipped: {e}")
    return leads

# ── 2. EMAIL GENERATION ───────────────────────────────────────────────────────

EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+\.[a-zA-Z]{2,}$")

def guess_email(website: str) -> str:
    if not website:
        return ""
    m = re.search(r"https?://(?:www\.)?([^/]+)", str(website))
    if not m:
        return ""
    domain = m.group(1)
    if any(s in domain for s in ("wikipedia.org", "github.com", "linkedin.com")):
        return ""
    return f"info@{domain}"

# ── 3. DATA CLEANING ──────────────────────────────────────────────────────────

def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["Email"] = df.apply(
        lambda r: r["Email"] if (r["Email"] and str(r["Email"]).strip() not in ("", "nan"))
                  else guess_email(r["Website"]), axis=1)
    df["Email"] = df["Email"].apply(
        lambda e: e if (e and EMAIL_RE.match(str(e).strip())) else "")
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].astype(str).str.strip().replace("nan", "")
    df.replace("", pd.NA, inplace=True)
    df["Location"]    = df["Location"].fillna("Unknown")
    df["Description"] = df["Description"].fillna("N/A")
    for col in ["Email", "Website", "LinkedIn"]:
        df[col] = df[col].fillna("")
    df["_key"] = df["Name"].str.lower().str.strip()
    df = df.drop_duplicates(subset="_key", keep="first").drop(columns="_key")
    return df.reset_index(drop=True)

# ── 4. EXCEL EXPORT ───────────────────────────────────────────────────────────

COLS       = ["Name","Email","Website","LinkedIn","Location","Description","Source"]
COL_WIDTHS = [30, 34, 40, 40, 24, 52, 14]
H_FILL = PatternFill("solid", start_color="1F4E79")
H_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=11)
A_FILL = PatternFill("solid", start_color="D6E4F0")
L_FONT = Font(color="1155CC", underline="single", name="Arial", size=10)
B_FONT = Font(name="Arial", size=10)
BD_FONT= Font(bold=True, name="Arial", size=10)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THN    = Side(style="thin", color="AAAAAA")
BDR    = Border(left=THN, right=THN, top=THN, bottom=THN)

def export_excel(df: pd.DataFrame, path: str):
    df_out = df.reindex(columns=COLS).fillna("")
    df_out.to_excel(path, index=False, sheet_name="Leads")
    wb = load_workbook(path)
    ws = wb["Leads"]
    for i, (_, w) in enumerate(zip(COLS, COL_WIDTHS), 1):
        c = ws.cell(row=1, column=i)
        c.font, c.fill, c.alignment, c.border = H_FONT, H_FILL, CENTER, BDR
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 22
    for ri in range(2, ws.max_row + 1):
        fill = A_FILL if ri % 2 == 0 else PatternFill()
        for ci in range(1, len(COLS)+1):
            c = ws.cell(row=ri, column=ci)
            c.fill, c.border, c.alignment = fill, BDR, LEFT
            if ci in (3,4) and c.value and str(c.value).startswith("http"):
                c.hyperlink, c.font = str(c.value), L_FONT
            else:
                c.font = B_FONT
        ws.row_dimensions[ri].height = 18
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Lead Generation Report"
    ws2["A1"].font = Font(bold=True, size=14, color="1F4E79", name="Arial")
    rows = [
        ("Generated on",     datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Total Leads",      len(df_out)),
        ("With Email",       int((df_out["Email"]!="").sum())),
        ("With Website",     int((df_out["Website"]!="").sum())),
        ("With LinkedIn",    int((df_out["LinkedIn"]!="").sum())),
        ("Unique Locations", int(df_out["Location"].nunique())),
    ]
    r = 3
    for lbl, val in rows:
        ws2.cell(row=r,column=1,value=lbl).font = BD_FONT
        ws2.cell(row=r,column=2,value=val).font  = B_FONT
        r += 1
    r += 1
    ws2.cell(row=r,column=1,value="Sources Breakdown").font = BD_FONT
    r += 1
    for src, cnt in df_out["Source"].value_counts().items():
        ws2.cell(row=r,column=1,value=src).font  = B_FONT
        ws2.cell(row=r,column=2,value=int(cnt)).font = B_FONT
        r += 1
    ws2.column_dimensions["A"].width = 24
    ws2.column_dimensions["B"].width = 30
    wb.save(path)
    log.info(f"✅ {len(df_out)} leads saved → {path}")

# ── 5. PIPELINE ───────────────────────────────────────────────────────────────

def run(output_path="ngo_leads_output.xlsx"):
    log.info("Collecting data…")
    raw = list(CURATED) + scrape_wikipedia_ngos()
    log.info(f"Raw records: {len(raw)}")
    df = clean(pd.DataFrame(raw))
    log.info(f"After clean/dedup: {len(df)}")
    export_excel(df, output_path)
    return df

if __name__ == "__main__":
    df = run()
    print(df[["Name","Email","Location","Source"]].to_string(index=False))
