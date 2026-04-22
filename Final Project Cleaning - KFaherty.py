# DS5230 Final Project - Data Cleaning
# Kaylee Faherty
#
# Loads and cleans the AGC Career Data Excel file and a supplemental O*NET CSV,
# consolidates into 6 DataFrames, and exports to Excel.
#
# Output sheets:
#   ONet Codes            - construction occupations with descriptions
#   Apprenticeships       - AGC programs with RAPIDS + standard O*NET codes
#   Companies             - AGC members and DOT contractors merged
#   Education Programs    - community college and university programs combined
#   Workforce Initiatives - short-term training/funding programs (unchanged)
#   Job Boards            - Maine and national job boards (unchanged)

import re
import pandas as pd
from openpyxl import load_workbook

EXCEL_PATH = "Career Drive Project Data Sources.xlsx"
ONET_PATH  = "Jobs_Titles_Master_Complete(in).csv"


# ── Helper functions

def _strip(val):
    # Normalize cell values - convert to string, strip whitespace, return None if empty
    if val is None:
        return None
    s = str(val).strip()
    return s if s else None

def _load_sheet_raw(wb, sheet_name):
    # Read a sheet and return non-empty rows as a list of cleaned string tuples
    ws   = wb[sheet_name]
    rows = []
    for row in ws.iter_rows(values_only=True):
        cleaned = tuple(_strip(c) for c in row)
        if any(v is not None for v in cleaned):
            rows.append(cleaned)
    return rows


# ── Parsing functions

def parse_onet_codes(wb):
    # Sheet has 3 sections (Building Construction / Heavy Highway / Construction Managers)
    # separated by bold header rows - track current section as we loop through
    rows = _load_sheet_raw(wb, "Construction ONet Codes")

    SECTOR_ALIASES = {
        "Building Construction":      "Building Construction",
        "Heay Highway Construction":  "Heavy Highway Construction",  # typo in source
        "Heavy Highway Construction": "Heavy Highway Construction",
        "Construction Managers":      "Construction Managers",
    }

    records       = []
    current_sector = None

    for row in rows:
        first = row[0]
        if first is None:
            continue
        if first.rstrip() in SECTOR_ALIASES:
            current_sector = SECTOR_ALIASES[first.rstrip()]
            continue
        if first.lower() in ("o*net code", "onet code"):
            continue

        onet_code = row[0]
        title     = row[1] if len(row) > 1 else None
        role_desc = row[2] if len(row) > 2 else None

        if onet_code is None or title is None:
            continue

        records.append({
            "onet_code":        onet_code,
            "title":            title,
            "role_description": role_desc,
            "sector":           current_sector,
        })

    df = pd.DataFrame(records)
    # Drop duplicate code+sector pairs only - some codes appear in multiple sectors
    df = df.drop_duplicates(subset=["onet_code", "sector"]).reset_index(drop=True)
    return df


def hours_to_years(s):
    # Convert training hours to years (2000 hrs = 1 year)
    # Handles both single values (6000) and ranges (4500 - 5000)
    if "-" in str(s):
        parts    = re.findall(r"\d+", str(s))
        low      = int(parts[0]) / 2000
        high     = int(parts[1]) / 2000
        low_str  = str(int(low))  if low  == int(low)  else str(low)
        high_str = str(int(high)) if high == int(high) else str(high)
        return f"{low_str} - {high_str}"
    else:
        m = re.search(r"\d+", str(s))
        if m:
            years = int(m.group()) / 2000
            return int(years) if years == int(years) else years
        return None


def parse_apprenticeships(wb):
    rows    = _load_sheet_raw(wb, "AGC Sponsored Apprenticeships ")
    records = []

    for row in rows:
        if row[0] is None or row[0].lower() in ("onet code", "title"):
            continue
        onet_code  = str(row[0]).strip()
        title      = row[1] if len(row) > 1 else None
        term_hours = str(row[2]).strip() if len(row) > 2 and row[2] else None
        if title is None:
            continue
        records.append({
            "onet_code_rapids":     onet_code,  # RAPIDS codes - different from standard O*NET
            "apprenticeship_title": title,
            "term_length_hours":    term_hours,
            "career_paths":         "experiential,career_pivot",
        })

    df = pd.DataFrame(records)
    df = df.drop_duplicates(subset=["apprenticeship_title"]).reset_index(drop=True)
    df["term_length_years"] = df["term_length_hours"].apply(hours_to_years)
    return df


def parse_agc_members(wb):
    rows        = _load_sheet_raw(wb, "AGC Member list ")
    valid_types = {"General Contractors", "Specialty Contractors",
                   "Suppliers", "Service Providers", "Developer"}
    records     = []

    for row in rows:
        member_type = row[0]
        member_name = row[1] if len(row) > 1 else None
        if member_type not in valid_types or member_name is None:
            continue
        records.append({"member_type": member_type, "member_name": member_name})

    df = pd.DataFrame(records)
    df = df.drop_duplicates().sort_values(["member_type", "member_name"]).reset_index(drop=True)
    return df


def parse_dot_prequal(wb):
    # Reload without read_only to access the hyperlinks in the website column
    wb_links = load_workbook(EXCEL_PATH)
    ws       = wb_links["JobBoards -DOT Prequal List"]

    SKIP_STARTS    = ("company name", "*this list")
    GENERIC_BOARDS = ("indeed", "glassdoor", "zip recruiter",
                      "simplyhired", "career one stop", "no specific")
    records = []

    for row in ws.iter_rows():
        company   = _strip(row[0].value)
        site_cell = row[1]

        site = site_cell.hyperlink.target if site_cell.hyperlink else _strip(site_cell.value)

        if company is None:
            continue
        if any(company.lower().startswith(s) for s in SKIP_STARTS):
            continue

        has_own_site = site is not None and not any(b in site.lower() for b in GENERIC_BOARDS)
        records.append({
            "company_name": company,
            "website_note": site,
            "has_own_site": has_own_site,
        })

    df = pd.DataFrame(records)
    df = df.drop_duplicates(subset=["company_name"]).reset_index(drop=True)
    return df


def parse_community_college(wb):
    # Sheet has two tables stacked - degree programs on top, workforce initiatives below
    # Switch to initiatives section when we hit that header row
    rows        = _load_sheet_raw(wb, "Community College Programs")
    programs    = []
    initiatives = []
    section     = "programs"

    for row in rows:
        first = row[0]
        if first is None:
            continue
        fl = first.lower()

        if "workforce" in fl and "initiative" in fl:
            section = "initiatives"
            continue
        if fl in ("college", "initiative", "maine community college"):
            continue

        if section == "programs":
            college    = row[0]
            program    = row[1] if len(row) > 1 else None
            credential = row[2] if len(row) > 2 else None
            if college is None or program is None:
                continue
            programs.append({
                "college":      college,
                "program_name": program,
                "credentials":  credential,
                "career_paths": "college,career_pivot",
            })
        else:
            name        = row[0]
            description = row[1] if len(row) > 1 else None
            best_for    = row[2] if len(row) > 2 else None
            if name is None:
                continue
            initiatives.append({
                "initiative_name": name,
                "description":     description,
                "best_for":        best_for,
                "career_paths":    "experiential,career_pivot",
            })

    df_programs    = pd.DataFrame(programs).drop_duplicates().reset_index(drop=True)
    df_initiatives = pd.DataFrame(initiatives).drop_duplicates().reset_index(drop=True)
    return df_programs, df_initiatives


def parse_university_programs(wb):
    rows    = _load_sheet_raw(wb, "Umaine Programs")
    records = []

    for row in rows:
        campus = row[0]
        if campus is None:
            continue
        if "university of maine" in campus.lower() or campus.lower() == "campus":
            continue
        program = row[3] if len(row) > 3 else None
        if program is None:
            continue
        records.append({
            "campus":           campus,
            "program_category": row[1] if len(row) > 1 else None,
            "degree_type":      row[2] if len(row) > 2 else None,
            "program_name":     program,
            "career_paths":     "college",
        })

    return pd.DataFrame(records).drop_duplicates().reset_index(drop=True)


def parse_job_boards(wb):
    # Maine-specific boards are listed first, then national
    rows    = _load_sheet_raw(wb, "General Job Websites")
    records = []
    scope   = "maine"

    for row in rows:
        first = row[0]
        if first is None:
            continue
        if "national job boards" in first.lower():
            scope = "national"
            continue
        if first.lower() in ("category", "maine specific job boards"):
            continue
        org = row[1] if len(row) > 1 else None
        if org is None:
            continue
        records.append({
            "scope":         scope,
            "category":      row[0],
            "org_name":      org,
            "primary_focus": row[2] if len(row) > 2 else None,
            "best_for":      row[3] if len(row) > 3 else None,
        })

    return pd.DataFrame(records).drop_duplicates().reset_index(drop=True)


# ── Supplemental O*NET data 

def load_onet_data(onet_path=ONET_PATH):
    # latin-1 encoding needed for special characters in this file
    df = pd.read_csv(onet_path, encoding="latin-1")
    df.columns = df.columns.str.strip()
    return df


# ── Consolidation 

def merge_onet_with_supp(df_onet, df_supp):
    # Add the longer descriptions from the supplemental file to the ONet codes table
    supp_onet = (
        df_supp[df_supp["source_sheet"] == "Construction ONet Codes"]
        [["onet_code", "job_description"]]
        .rename(columns={"job_description": "full_description"})
        .drop_duplicates(subset=["onet_code"])
    )
    merged = df_onet.merge(supp_onet, on="onet_code", how="left")
    return merged[["onet_code", "title", "sector", "role_description", "full_description"]].reset_index(drop=True)


def merge_apprenticeships_with_supp(df_appr, df_supp):
    # Supplemental file matched each apprenticeship to a standard O*NET code
    # (original data uses RAPIDS codes which are a different numbering system)
    supp_appr = (
        df_supp[df_supp["source_sheet"] == "AGC Sponsored Apprenticeships"]
        [["onet_code", "job_title", "job_description"]]
        .rename(columns={"job_title":       "apprenticeship_title",
                         "onet_code":       "onet_code_standard",
                         "job_description": "role_description"})
        .drop_duplicates(subset=["apprenticeship_title"])
    )
    merged = df_appr.merge(supp_appr, on="apprenticeship_title", how="left")
    cols   = ["onet_code_rapids", "onet_code_standard", "apprenticeship_title",
              "term_length_hours", "term_length_years", "role_description", "career_paths"]
    return merged.reindex(columns=cols).reset_index(drop=True)


def merge_company_lists(df_agc, df_dot):
    # Merge AGC members and DOT prequal contractors into one list
    # Normalize company names before matching to handle punctuation/suffix differences
    def normalize(s):
        s = str(s).lower().strip()
        s = re.sub(r"[,\.&'\"()]", "", s)
        s = re.sub(r"\s+", " ", s)
        for suffix in [" inc", " llc", " corp", " co", " ltd", " company",
                       " corporation", " contractors", " construction"]:
            if s.endswith(suffix):
                s = s[:-len(suffix)].strip()
        return s

    df_agc        = df_agc.copy()
    df_dot        = df_dot.copy()
    df_agc["_key"] = df_agc["member_name"].apply(normalize)
    df_dot["_key"] = df_dot["company_name"].apply(normalize)

    dot_keys = set(df_dot["_key"])
    agc_keys = set(df_agc["_key"])
    records  = []

    for _, row in df_agc.iterrows():
        source    = "Both" if row["_key"] in dot_keys else "AGC Member"
        dot_match = df_dot[df_dot["_key"] == row["_key"]]
        records.append({
            "company_name": row["member_name"],
            "member_type":  row["member_type"],
            "source":       source,
            "website":      dot_match["website_note"].values[0] if len(dot_match) > 0 else None,
            "has_own_site": dot_match["has_own_site"].values[0]  if len(dot_match) > 0 else None,
        })

    # Add DOT-only companies not already in the AGC list
    for _, row in df_dot.iterrows():
        if row["_key"] not in agc_keys:
            records.append({
                "company_name": row["company_name"],
                "member_type":  None,
                "source":       "DOT Prequal",
                "website":      row["website_note"],
                "has_own_site": row["has_own_site"],
            })

    df = pd.DataFrame(records, columns=["company_name", "member_type",
                                        "source", "website", "has_own_site"])
    return df.sort_values(["source", "company_name"]).reset_index(drop=True)


def merge_education_programs(df_cc, df_uni, df_supp):
    # Stack CC and university programs into one table and add O*NET codes from supplemental file
    # Exclude workforce initiative rows from the CC sheet - those stay in their own table
    INITIATIVE_NAMES = {
        "Maine Construction Academy (MCA)", "Alfond Center: Trades Track",
        "Transfer ME (Pre-Engineering)", "TREC Program",
        "Maine Workforce Development Compact", "Advanced Technology Centers",
    }

    supp_cc = (
        df_supp[
            (df_supp["source_sheet"] == "Community College Programs") &
            (~df_supp["job_title"].isin(INITIATIVE_NAMES))
        ]
        [["onet_code", "job_title", "job_description"]]
        .rename(columns={"job_title": "program_name", "job_description": "program_description"})
        .drop_duplicates(subset=["program_name"])
    )

    supp_uni = (
        df_supp[df_supp["source_sheet"] == "Umaine Programs"]
        [["onet_code", "job_title", "job_description"]]
        .rename(columns={"job_title": "program_name", "job_description": "program_description"})
        .drop_duplicates(subset=["program_name"])
    )

    cc = df_cc.copy()
    cc = cc.rename(columns={"college": "institution", "credentials": "degree_type"})
    cc["institution_type"] = "Community College"
    cc["program_category"]  = None
    cc = cc.merge(supp_cc, on="program_name", how="left")

    uni = df_uni.copy()
    uni = uni.rename(columns={"campus": "institution"})
    uni["institution_type"] = "University"
    uni = uni.merge(supp_uni, on="program_name", how="left")

    keep = ["institution_type", "institution", "program_category", "program_name",
            "degree_type", "onet_code", "program_description", "career_paths"]

    return (
        pd.concat([cc.reindex(columns=keep), uni.reindex(columns=keep)], ignore_index=True)
        .sort_values(["institution_type", "institution", "program_name"])
        .reset_index(drop=True)
    )


# ── Load all 

def load_all(excel_path=EXCEL_PATH, onet_path=ONET_PATH):
    print(f"Loading: {excel_path}")
    wb = load_workbook(excel_path, read_only=True)

    print(f"Loading supplemental O*NET data: {onet_path}")
    df_supp = load_onet_data(onet_path)

    df_onet        = parse_onet_codes(wb)
    df_appr        = parse_apprenticeships(wb)
    df_agc         = parse_agc_members(wb)
    df_dot         = parse_dot_prequal(wb)
    df_cc, df_init = parse_community_college(wb)
    df_uni         = parse_university_programs(wb)
    df_boards      = parse_job_boards(wb)

    data = {
        "onet_codes":            merge_onet_with_supp(df_onet, df_supp),
        "apprenticeships":       merge_apprenticeships_with_supp(df_appr, df_supp),
        "companies":             merge_company_lists(df_agc, df_dot),
        "education_programs":    merge_education_programs(df_cc, df_uni, df_supp),
        "workforce_initiatives": df_init,
        "job_boards":            df_boards,
    }

    for name, df in data.items():
        print(f"  check  {name:25s}  ({len(df):3d} rows)")

    print("Done!\n")
    return data


# ── Query helpers 

class CareerData:
    """
    Helper class for filtering the cleaned data without rewriting the same boolean indexing over
    and over. Load the data, pass it in, and use the methods to pull what you need.

    Example:
        data = load_all()
        cd   = CareerData(data)

        cd.onet_by_sector("Heavy Highway Construction")
        cd.apprenticeships(min_hours=4000)
        cd.companies_by_source("Both")
        cd.companies_by_type("General Contractors")
        cd.programs_by_path("career_pivot")
        cd.programs_by_institution_type("University")
        cd.workforce_initiatives()
        cd.job_boards(scope="maine")
    """

    def __init__(self, data):
        self.onet        = data["onet_codes"]
        self.apprentice  = data["apprenticeships"]
        self.companies   = data["companies"]
        self.education   = data["education_programs"]
        self.initiatives = data["workforce_initiatives"]
        self.boards      = data["job_boards"]

    def onet_by_sector(self, sector=None):
        if sector:
            return self.onet[self.onet["sector"] == sector].reset_index(drop=True)
        return self.onet.copy()

    def onet_sectors(self):
        return self.onet["sector"].dropna().unique().tolist()

    def apprenticeships(self, min_hours=None):
        df = self.apprentice.copy()
        if min_hours is not None:
            def first_num(s):
                m = re.search(r"\d+", str(s))
                return int(m.group()) if m else 0
            df = df[df["term_length_hours"].apply(first_num) >= min_hours]
        return df.reset_index(drop=True)

    def companies_by_source(self, source):
        # source: 'AGC Member', 'DOT Prequal', or 'Both'
        return self.companies[self.companies["source"] == source].reset_index(drop=True)

    def companies_by_type(self, member_type):
        return self.companies[self.companies["member_type"] == member_type].reset_index(drop=True)

    def company_source_counts(self):
        return (
            self.companies.groupby("source").size()
            .rename("count").sort_values(ascending=False).reset_index()
        )

    def programs_by_path(self, career_path):
        return (
            self.education[
                self.education["career_paths"].str.contains(career_path, na=False, case=False)
            ].reset_index(drop=True)
        )

    def programs_by_institution_type(self, institution_type):
        # institution_type: 'Community College' or 'University'
        return self.education[self.education["institution_type"] == institution_type].reset_index(drop=True)

    def programs_by_onet(self, onet_code):
        return self.education[self.education["onet_code"] == onet_code].reset_index(drop=True)

    def workforce_initiatives(self, career_path=None):
        df = self.initiatives.copy()
        if career_path:
            df = df[df["career_paths"].str.contains(career_path, na=False)]
        return df.reset_index(drop=True)

    def job_boards(self, scope=None, category=None):
        df = self.boards.copy()
        if scope:
            df = df[df["scope"] == scope]
        if category:
            df = df[df["category"] == category]
        return df.reset_index(drop=True)


# ── Run 

if __name__ == "__main__":
    data = load_all()
    cd   = CareerData(data)

    print("1. ONet codes - Building Construction sector:")
    print(cd.onet_by_sector("Building Construction"), "\n")

    print("2. Apprenticeships with standard O*NET codes:")
    print(cd.apprenticeships().head(), "\n")

    print("3. Company source counts:")
    print(cd.company_source_counts(), "\n")

    print("4. Companies on both lists:")
    print(cd.companies_by_source("Both"), "\n")

    print("5. Education programs (college path, first 5):")
    print(cd.programs_by_path("college").head(), "\n")

    print("6. University programs:")
    print(cd.programs_by_institution_type("University"), "\n")

    with pd.ExcelWriter("AGC_Data_Cleaned.xlsx") as writer:
        data["onet_codes"].to_excel(writer,            sheet_name="ONet Codes",           index=False)
        data["apprenticeships"].to_excel(writer,       sheet_name="Apprenticeships",       index=False)
        data["companies"].to_excel(writer,             sheet_name="Companies",             index=False)
        data["education_programs"].to_excel(writer,    sheet_name="Education Programs",    index=False)
        data["workforce_initiatives"].to_excel(writer, sheet_name="Workforce Initiatives", index=False)
        data["job_boards"].to_excel(writer,            sheet_name="Job Boards",            index=False)

    print("Exported to AGC_Data_Cleaned.xlsx")
