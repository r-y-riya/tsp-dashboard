import pandas as pd
import re
from pathlib import Path
import numpy as np

#mail import
import smtplib
import ssl
import os
from email.message import EmailMessage
import json

#end


# =========================
# CONFIG
# =========================
INPUT_FILE = "data.xlsx"
# SHEET_NAME = "TSP"
OUTPUT_DIR = Path("backend_output")
OUTPUT_DIR.mkdir(exist_ok=True)

# =========================
# LOAD DATA


# =========================
df = pd.read_excel(INPUT_FILE)
amt_df = pd.read_csv("backend_output/amount_received_history.csv")
amt_df["date"] = pd.to_datetime(amt_df["date"])
end_df = pd.read_csv("backend_output/end_date_history.csv")
end_df["end_date"] = pd.to_datetime(end_df["end_date"], errors="coerce")

#email pending
def process_email_queue():
    queue_path = OUTPUT_DIR / "email_queue.csv"

    if not queue_path.exists():
        return

    email_df = pd.read_csv(queue_path)

    for idx, row in email_df.iterrows():

        if row["sent_status"] != "PENDING":
            continue

        if not is_internet_available():
            return   # stop if internet goes off again

        send_email(
            to=row["mail"],
            subject=row["email_subject"],
            body=row["email_body"]
        )

        email_df.loc[idx, "sent_status"] = "SENT"
        email_df.loc[idx, "last_attempt_date"] = pd.Timestamp.today().date()

    email_df.to_csv(queue_path, index=False)

def send_email(to_email, subject, body):

    sender_email = os.getenv("EMAIL_USER")
    sender_password = os.getenv("EMAIL_PASS")

    if not sender_email or not sender_password:
        raise Exception("Email credentials not found")

    msg = EmailMessage()
    msg["From"] = sender_email
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.set_content(body)

    context = ssl.create_default_context()

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as server:
        server.login(sender_email, sender_password)
        server.send_message(msg)
#endmail
# ---- Normalize column names (CRITICAL) ----
df.columns = (
    df.columns.astype(str)
    .str.strip()
    .str.lower()
    .str.replace("\n", " ", regex=False)
    .str.replace(r"[^\w\s]", "", regex=True)
    .str.replace(" ", "_", regex=False)
)

print("📌 Columns detected:")
print(df.columns.tolist())

PROJECT_COL = "project_no"

#=========================
#LOADER
#=========================
# =========================
# MASTER LOADER (SINGLE SOURCE OF TRUTH)
# =========================

def load_project_data(input_file):
    df = pd.read_excel(input_file)

    # Normalize columns
    df.columns = (
        df.columns.astype(str)
        .str.strip()
        .str.lower()
        .str.replace("\n", " ", regex=False)
        .str.replace(r"[^\w\s]", "", regex=True)
        .str.replace(" ", "_", regex=False)
    )

    # Parse dates ONCE
    df["start_date"] = pd.to_datetime(df["start_date"], errors="coerce", dayfirst=True)
    df["closure_date"] = pd.to_datetime(df["closure_date"], errors="coerce", dayfirst=True)

    return df


# 🔑 LOAD EVERYTHING ONCE
df = load_project_data(INPUT_FILE)

# Load derived history files
amt_df = pd.read_csv(OUTPUT_DIR / "amount_received_history.csv")
amt_df["date"] = pd.to_datetime(amt_df["date"])

end_df = pd.read_csv(OUTPUT_DIR / "end_date_history.csv")
end_df["end_date"] = pd.to_datetime(end_df["end_date"], errors="coerce")
#ENDS

def collapse_project_rows(group):
    """
    For duplicate project rows:
    - Keep latest non-null values
    - Never overwrite with NaN
    """
    result = {}

    for col in group.columns:
        if col == "project_no":
            result[col] = group[col].iloc[0]
        else:
            non_null = group[col].dropna()
            result[col] = non_null.iloc[-1] if not non_null.empty else None

    return pd.Series(result)


# ---- Create canonical project master ----
project_master_df = (
    df.groupby("project_no", as_index=False)
      .apply(collapse_project_rows)
)

# 🔎 Audit: which projects were duplicated
duplicate_audit = (
    df.groupby("project_no")
      .size()
      .reset_index(name="row_count")
      .query("row_count > 1")
)

duplicate_audit.to_csv(
    OUTPUT_DIR / "duplicate_project_rows_detected.csv",
    index=False
)

print(f"🔍 Duplicate projects detected: {len(duplicate_audit)}")


import socket

def is_internet_available():
    try:
        socket.create_connection(("8.8.8.8", 53), timeout=3)
        return True
    except OSError:
        return False

# =========================
# LOAD END DATE HISTORY
# =========================
end_history_df = pd.read_csv(OUTPUT_DIR / "end_date_history.csv")

end_history_df["end_date"] = pd.to_datetime(
    end_history_df["end_date"],
    errors="coerce"
)

# 🔑 latest end date per project
latest_end_date_df = (
    end_history_df
    .sort_values("revision_index")
    .groupby("project_no", as_index=False)
    .last()[["project_no", "end_date"]]
)
#end 
# =========================
# HELPERS
# =========================






def graph_style(height=450):
    return {
        "height": f"{height}px",
        "width": "100%"
    }

#for total project cost newly starteed project
def get_year_bucket(date, mode):
    if pd.isna(date):
        return None
    if mode == "CY":
        return str(date.year)
    else:  # FY
        return f"{date.year}-{date.year+1}" if date.month >= 4 else f"{date.year-1}-{date.year}"
#end
#helper for a amount recieved new year
def get_cy(date):
    if pd.isna(date):
        return None
    return date.year


def get_fy(date):
    if pd.isna(date):
        return None
    return f"{date.year}-{date.year+1}" if date.month >= 4 else f"{date.year-1}-{date.year}"
#end 


def get_year_end(year, mode="FY"):
    if mode == "FY":
        return pd.Timestamp(year + 1, 3, 31)
    else:
        return pd.Timestamp(year, 12, 31)

def get_year_end(year, mode="FY"):
    """
    Returns last date of the year.
    FY: 31 March
    CY: 31 December
    """
    if mode == "FY":
        return pd.Timestamp(year + 1, 3, 31)
    else:
        return pd.Timestamp(year, 12, 31)

def split_items(cell):
    """Split by newline or semicolon"""
    if pd.isna(cell):
        return []
    return [x.strip() for x in re.split(r"[;\n]", str(cell)) if x.strip()]


def parse_dates(cell):
    if pd.isna(cell):
        return []

    # Convert everything to string
    text = str(cell)

    # Remove quotes
    text = text.replace('"', '').replace("'", "")

    # Split on semicolon OR newline
    parts = re.split(r"[;\n]", text)

    dates = []

    for p in parts:
        # Aggressive cleaning
        p = p.strip()
        p = p.replace("\r", "")
        p = p.replace("\t", "")
        p = p.strip(";")

        if not p:
            continue

        d = pd.to_datetime(p, errors="coerce", dayfirst=True)

        if not pd.isna(d):
            dates.append(d.date())

    # Remove duplicates + sort
    return sorted(set(dates))



def parse_amount_date(cell):
    """
    Handles:
    1,00,000 (15-03-2021)
    50000 (2021-05-10)
    """
    records = []
    for item in split_items(cell):
        match = re.search(r"([\d,]+)\s*\(([^)]+)\)", item)
        if match:
            amount = float(match.group(1).replace(",", ""))
            date = pd.to_datetime(match.group(2), errors="coerce", dayfirst=True)
            if not pd.isna(date):
                records.append((date.date(), amount))
    return sorted(records, key=lambda x: x[0])


def build_cumulative_status_df(project_df, end_df, mode="FY"):

    # ---- Determine year range ----
    min_year = project_df["start_date"].dt.year.min()
    max_year = pd.Timestamp.today().year

    # ---- Latest end date per project ----
    latest_end = (
        end_df.sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    base_df = project_df.merge(latest_end, on="project_no", how="left")

    base_df["closure_date"] = pd.to_datetime(
        base_df["closure_date"], errors="coerce", dayfirst=True
    )

    rows = []

    for year in range(min_year, max_year + 1):

        year_end = get_year_end(year, mode)

        # ✅ IMPORTANT: only projects that have started
        eligible = base_df[
            base_df["start_date"] <= year_end
        ]

        completed = (
            eligible["closure_date"].notna()
            & (eligible["closure_date"] <= year_end)
        ).sum()

        pending = (
            eligible["closure_date"].isna()
            & eligible["latest_end_date"].notna()
            & (eligible["latest_end_date"] < year_end)
        ).sum()

        ongoing = (
            eligible["closure_date"].isna()
            & (
                eligible["latest_end_date"].isna()
                | (eligible["latest_end_date"] >= year_end)
            )
        ).sum()

        label = f"{year}-{year+1}" if mode == "FY" else str(year)

        rows.append({
            "year": label,
            "Completed": completed,
            "Pending for Closure": pending,
            "Ongoing": ongoing
        })

    return pd.DataFrame(rows)

#end date history

end_rows = []

for _, row in df.iterrows():   # 🔥 IMPORTANT: raw df
    project_no = row.get("project_no")
    dates = parse_dates(row.get("end_date"))

    for d in dates:
        end_rows.append({
            "project_no": project_no,
            "end_date": d
        })

end_df_raw = pd.DataFrame(end_rows)

# ---- Remove duplicate same-date entries ----
end_df_clean = (
    end_df_raw
    .drop_duplicates(subset=["project_no", "end_date"])
    .sort_values(["project_no", "end_date"])
)

# ---- Assign revision index per project ----
end_df_clean["revision_index"] = (
    end_df_clean
    .groupby("project_no")
    .cumcount()
)

end_df_clean.to_csv(
    OUTPUT_DIR / "end_date_history.csv",
    index=False
)


amt_rows = []

for _, row in project_master_df.iterrows():

    for d, amt in parse_amount_date(row.get("amount_received")):
        if pd.notna(amt) and pd.notna(d):
            amt_rows.append({
                "project_no": row["project_no"],
                "date": d,
                "amount_received": amt
            })

amt_df_raw = pd.DataFrame(amt_rows)

# ---- DEDUP LOGIC ----
amt_df_clean = (
    amt_df_raw
    .drop_duplicates(
        subset=["project_no", "date", "amount_received"]
    )
    .sort_values(["project_no", "date"])
)

amt_df_clean.to_csv(
    OUTPUT_DIR / "amount_received_history.csv",
    index=False
)


# =========================
# LAB SHARE HISTORY
# =========================
lab_rows = []

for _, row in project_master_df.iterrows():

    for d, amt in parse_amount_date(row.get("laboratory_share_generated")):
        lab_rows.append({
            "project_no": row.get("project_no"),
            "date": d.isoformat(),
            "lab_share_amount": amt
        })

pd.DataFrame(lab_rows).to_csv(
    OUTPUT_DIR / "lab_share_history.csv", index=False
)

#=========================
#total project cost
# =========================
# TOTAL PROJECT COST TIMELINE (CLEAN EXTENSIONS ONLY)
# =========================
# =========================
# TOTAL PROJECT COST TIMELINE (INITIAL + EXTENSIONS)
# =========================

cost_rows = []

for _, row in project_master_df.iterrows():
    parsed = parse_amount_date(row.get("total_project_cost"))

    # ❌ Ignore projects with no revisions
    if len(parsed) <= 1:
        continue

    parsed = sorted(parsed, key=lambda x: x[0])

    # ---- Initial cost ----
    init_date, init_amt = parsed[0]
    cost_rows.append({
        "project_no": row["project_no"],
        "stage": "Initial Amount",
        "revision_order": 0,
        "revision_date": init_date,
        "total_cost": init_amt
    })

    # ---- Revisions ----
    for idx, (d, amt) in enumerate(parsed[1:], start=1):
        cost_rows.append({
            "project_no": row["project_no"],
            "stage": f"Updated Amount {idx}",
            "revision_order": idx,
            "revision_date": d,
            "total_cost": amt
        })

cost_timeline_df = pd.DataFrame(cost_rows)

cost_timeline_df["revision_date"] = pd.to_datetime(
    cost_timeline_df["revision_date"], errors="coerce"
)

cost_timeline_df["cost_lakhs"] = cost_timeline_df["total_cost"] / 1_00_000

cost_timeline_df.to_csv(
    OUTPUT_DIR / "total_project_cost_history.csv",
    index=False
)


#ends

#for the number of times cost increases vs number of times duration increases
import pandas as pd
from pathlib import Path

# =========================
# PATHS
# =========================
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "backend_output"

COST_FILE = OUTPUT_DIR / "total_project_cost_history.csv"
END_FILE = OUTPUT_DIR / "end_date_history.csv"
MASTER_FILE = BASE_DIR / "data.xlsx"   # original project list

OUT_FILE = OUTPUT_DIR / "cost_vs_duration_increase.csv"

# =========================
# 1. LOAD BASE PROJECT LIST
# =========================
# -----------------------------------
# SAFE alias for base project dataframe
# -----------------------------------
project_df_safe = df.copy()

project_df = pd.read_excel(MASTER_FILE)

base_projects = (
    # project_df[["project_no"]]
    project_df_safe[["project_no"]]

    .drop_duplicates()
    .copy()
)

# =========================
# 2. COST INCREASE COUNTS
# =========================
cost_hist = pd.read_csv(COST_FILE)

cost_hist["revision_date"] = pd.to_datetime(
    cost_hist["revision_date"], errors="coerce"
)

cost_increases = (
    cost_hist
    .sort_values("revision_date")
    .groupby("project_no")["total_cost"]
    .apply(lambda s: (s.diff() > 0).sum())
    .reset_index(name="cost_increase_count")
)

# =========================
# 3. DURATION INCREASE COUNTS
# =========================
end_hist = pd.read_csv(END_FILE)

end_hist["end_date"] = pd.to_datetime(
    end_hist["end_date"], errors="coerce"
)

duration_increases = (
    end_hist
    .sort_values("revision_index")
    .groupby("project_no")["end_date"]
    .apply(lambda s: (s.diff() > pd.Timedelta(0)).sum())
    .reset_index(name="duration_increase_count")
)

# =========================
# 4. MERGE EVERYTHING
# =========================
final_df = (
    base_projects
    .merge(cost_increases, on="project_no", how="left")
    .merge(duration_increases, on="project_no", how="left")
)

# fill projects with no revisions
final_df[["cost_increase_count", "duration_increase_count"]] = (
    final_df[["cost_increase_count", "duration_increase_count"]]
    .fillna(0)
    .astype(int)
)

# =========================
# 5. SAVE CSV
# =========================
final_df.to_csv(OUT_FILE, index=False)

print("✅ Preprocessing complete")
print(f"📁 File saved to: {OUT_FILE}")
print(f"📊 Total projects: {len(final_df)}")

print("Columns in Excel:", project_df.columns.tolist())

#it ends



# =========================
# PROJECT FEE HISTORY
# =========================
fee_rows = []

for _, row in project_master_df.iterrows():

    for d, amt in parse_amount_date(row.get("project_fee_generated")):
        fee_rows.append({
            "project_no": row.get("project_no"),
            "date": d.isoformat(),
            "project_fee_amount": amt
        })

pd.DataFrame(fee_rows).to_csv(
    OUTPUT_DIR / "project_fee_history.csv", index=False
)

print("\n✅ Backend preprocessing completed successfully.")
print("📁 Files created in:", OUTPUT_DIR.resolve())


# code for graph 1
from dash import Dash, dcc, html, Input, Output
import pandas as pd
import plotly.express as px
import webbrowser
from threading import Timer

# -------------------------------
# Helper functions
# -------------------------------
#graph6 helper
def get_pending_projects_with_delay(df, end_df):
    today = pd.Timestamp.today().normalize()

    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    base_df = df[["project_no", "closure_date", "mail"]].drop_duplicates().copy()

    base_df["closure_date"] = pd.to_datetime(
        base_df["closure_date"], errors="coerce", dayfirst=True
    )

    base_df = base_df.merge(latest_end, on="project_no", how="left")

    pending_df = base_df[
        base_df["closure_date"].isna() &
        base_df["latest_end_date"].notna() &
        (base_df["latest_end_date"] < today)
    ].copy()

    if pending_df.empty:
        return pending_df

    pending_df["delay_days"] = (
        today - pending_df["latest_end_date"]
    ).dt.days

    return pending_df.sort_values("delay_days", ascending=False)

#end helper
def get_financial_year(date):
    year = date.year
    if date.month >= 4:
        return f"{year}-{year+1}"
    else:
        return f"{year-1}-{year}"

def get_calendar_year(date):
    return str(date.year)

# -------------------------------
# Load project data
# -------------------------------
# df = pd.read_excel("data.xlsx")

# Normalize column names
df.columns = (
    df.columns.astype(str)
    .str.strip()
    .str.lower()
    .str.replace("\n", " ", regex=False)
    .str.replace(r"[^\w\s]", "", regex=True)
    .str.replace(" ", "_", regex=False)
)

# Parse start date
df["start_date"] = pd.to_datetime(
    df["start_date"],
    errors="coerce",
    dayfirst=True
)

df = df.dropna(subset=["start_date"])

#sdfg
dcc_store = dcc.Store(id="current-view", data="HOME")

# -------------------------------
# Dash App
# -------------------------------
from dash import Dash, html, dcc, Input, Output, ctx

app = Dash(__name__, suppress_callback_exceptions=True)


#formails
# =========================
# EMAIL QUEUE GENERATION
# =========================

EMAIL_QUEUE_FILE = OUTPUT_DIR / "email_queue.csv"

today = pd.Timestamp.today().normalize()

# Latest end date per project
latest_end = (
    end_df
    .sort_values("revision_index")
    .groupby("project_no", as_index=False)
    .last()[["project_no", "end_date"]]
    .rename(columns={"end_date": "latest_end_date"})
)

email_base_df = df.merge(latest_end, on="project_no", how="left")

email_base_df["closure_date"] = pd.to_datetime(
    email_base_df["closure_date"],
    errors="coerce",
    dayfirst=True
)

# Select ONLY pending-for-closure projects WITH email IDs
pending_email_df = email_base_df[
    email_base_df["closure_date"].isna() &
    email_base_df["latest_end_date"].notna() &
    (email_base_df["latest_end_date"] < today) &
    email_base_df["mail"].notna()
].copy()

# Calculate delay
pending_email_df["delay_days"] = (
    today - pending_email_df["latest_end_date"]
).dt.days

# Email content
pending_email_df["email_subject"] = "Reminder: Project Pending for Closure"

pending_email_df["email_body"] = pending_email_df.apply(
    lambda r: (
        f"Dear Project Investigator,\n\n"
        f"Your project {r['project_no']} is pending for closure "
        f"by {r['delay_days']} days.\n\n"
        f"End Date: {r['latest_end_date'].date()}\n\n"
        f"Kindly take the necessary action.\n\n"
        f"Regards,\nProject Management Office"
    ),
    axis=1
)

pending_email_df["sent_status"] = "PENDING"
pending_email_df["last_attempt_date"] = ""

email_queue_df = pending_email_df[
    [
        "project_no",
        "mail",
        "delay_days",
        "latest_end_date",
        "email_subject",
        "email_body",
        "sent_status",
        "last_attempt_date"
    ]
]

email_queue_df.to_csv(EMAIL_QUEUE_FILE, index=False)

print(f"📧 Email queue generated: {EMAIL_QUEUE_FILE}")
#end mails if not working

#for styling
def card_style():
    return {
        "backgroundColor": "white",
        "borderRadius": "16px",
        "padding": "20px",
        "boxShadow": "0 6px 16px rgba(0,0,0,0.08)",
        "height": "auto",           # IMPORTANT
        "overflow": "hidden"        # PREVENTS GROWTH
    }

def page_grid(cols="1fr 1fr"):
    return {
        "display": "grid",
        "gridTemplateColumns": cols,
        "gap": "40px",
        "marginTop": "50px"
    }
#delete if not work styles 
def section_header(title, description):
    return html.Div([
        html.Div(
            className="section-header-wrapper",
            children=[
                html.Div(
                    className="section-gradient-wrapper",
                    children=[
                        html.Div(
                            className="section-header",
                            children=html.H2(title, className="section-title")
                        )
                    ]
                )
            ]
        ),
        html.P(description, className="section-description")
    ])



def home_layout():
    return html.Div(
        className="home-container",
        children=[

            # ---------- TITLE ----------
            html.Div(
                className="home-title-wrapper",
                children=[
                    html.H1("TSP Project Analytics Dashboard", className="home-title")
                ]
            ),

            # ---------- CARD GRID ----------
            html.Div(
                className="card-grid",
                children=[

                    # 1️⃣ Project Overview
                    html.Button(
                        className="home-card purple",
                        id="btn-overview",
                        children=[
                            html.Div("📊", className="card-icon"),
                            html.H3("Project Overview"),
                            html.P("Shows project start trends, overall progress, and completion status.Helps quickly understand how projects are performing over time."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),

                    # 2️⃣ Financial Summary
                    html.Button(
                        className="home-card red",
                        id="btn-financial",
                        children=[
                            html.Div("💰", className="card-icon"),
                            html.H3("Financial Summary"),
                            html.P("Displays funds received and average project costs over the years.Helps track financial trends and compare project funding easily."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),

                    # 3️⃣ Closure & Deadlines
                    html.Button(
                        className="home-card green",
                        id="btn-closure",
                        children=[
                            html.Div("⏱", className="card-icon"),
                            html.H3("Closure & Deadlines"),
                            html.P("Shows projects pending closure and upcoming deadlines.Helps ensure projects are completed on time."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),

                    # 4️⃣ Project Revisions
                    html.Button(
                        className="home-card yellow",
                        id="btn-revisions",
                        children=[
                            html.Div("🔁", className="card-icon"),
                            html.H3("Project Revisions"),
                            html.P("Highlights time extensions, cost changes, and duration updates.Helps understand how revisions affect projects."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),

                    # 5️⃣ Client Overview
                    html.Button(
                        className="home-card blue",
                        id="btn-client",
                        children=[
                            html.Div("🏢", className="card-icon"),
                            html.H3("Client Overview"),
                            html.P("Shows different client categories and sector participation.Helps understand client involvement in projects."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),

                ]
            )
        ]
    )

#pages
def overview_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[

        html.Button("⬅ Back", id="back-home-1"),

     
        section_header(
             "Project Overview",
             "Provides a comprehensive view of project initiation patterns, yearly trends, and overall progress.This section helps in understanding project lifecycles, completion status, and long-term execution behavior across different time periods."
            ),


        html.Div(style=page_grid(), children=[

            html.Div(style=card_style(), children=[
                html.H4("Projects Started per Year"),
                html.P("This graph shows the number of new CSIR projects started in each financial year. It helps identify trends in project initiation over time and shows steady project activity across years."),
                dcc.RadioItems(
                    id="year-type-toggle",
                    options=[{"label": "FY", "value": "FY"}, {"label": "CY", "value": "CY"}],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="projects-year-graph", style=graph_style())
            ]),

            html.Div(style=card_style(), children=[
                html.H4("Project Completion Status"),
                html.P("This graph shows the current status of all projects as pending for closure, ongoing, or closed. It highlights that most projects are still awaiting formal closure."),
                dcc.Graph(id="project-status-graph", style=graph_style())
            ])
        ]),

        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Cumulative Project Status"),
                html.P("This graph shows the total number of closed, ongoing, and pending projects over the years. It helps understand how the overall project workload has grown and how closures compare to new additions."),
                dcc.RadioItems(
                    id="status-year-radio",
                    options=[{"label": "FY", "value": "FY"}, {"label": "CY", "value": "CY"}],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="cumulative-status-graph", style=graph_style())
            ])
        ])
    ])

#pages
def financial_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[

        html.Button("⬅ Back", id="back-home-2"),

   
        section_header(
          "Financial Summary",
           "Presents a detailed analysis of funds received, average project costs, and yearly financial trends.This section enables monitoring of funding distribution, financial growth, and comparison of project budgets over different financial cycles."
        ),


        html.Div(style=page_grid(), children=[

            html.Div(style=card_style(), children=[
                html.H4("Total Amount Received per Year"),
                html.P("This graph shows the year-wise total funding received, highlighting trends and fluctuations in financial inflow over time."),
                dcc.RadioItems(
                    id="amount-year-radio",
                    options=[{"label": "FY", "value": "FY"}, {"label": "CY", "value": "CY"}],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="amount-year-graph", style=graph_style())
            ]),

            html.Div(style=card_style(), children=[
                html.H4("Average Amount per Project"),
                html.P("This graph represents the average funding received per project each year, indicating changes in project scale and funding intensity."),
                dcc.RadioItems(
                    id="ratio-year-radio",
                    options=[{"label": "FY", "value": "FY"}, {"label": "CY", "value": "CY"}],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="amount-project-ratio-graph", style=graph_style())
            ])
        ]),

        html.Div(style=page_grid(), children=[

            html.Div(style=card_style(), children=[
                html.H4("Amount Received from Newly Started Projects"),
                html.P("This graph illustrates the funding generated from projects initiated in each year, reflecting the financial impact of new project starts."),
                dcc.RadioItems(
                    id="new-project-amount-year-type",
                    options=[{"label": "FY", "value": "FY"}, {"label": "CY", "value": "CY"}],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="new-project-amount-graph", style=graph_style())
            ]),

            html.Div(style=card_style(), children=[
                html.H4("Total Project Cost of Newly Started Projects"),
                html.P("This graph displays the total cost of newly started projects per year, providing insight into annual investment and resource allocation patterns."),
                dcc.RadioItems(
                    id="new-project-cost-year-type",
                    options=[{"label": "FY", "value": "FY"}, {"label": "CY", "value": "CY"}],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="new-project-cost-graph", style=graph_style())
            ])
        ])
    ])
#pages
def closure_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[

        html.Button("⬅ Back", id="back-home-3"),

     
        section_header(
            "Closure & Deadlines",
            "Highlights projects that are pending closure along with upcoming and overdue deadlines.It assists in tracking timely project completion and identifying areas where administrative or operational follow-ups are required."
        ),


        html.Div(style=page_grid(), children=[

            html.Div(style=card_style(), children=[
                html.H4("Closure Delay"),
                html.P("This graph shows the number of days projects pending for closure are overdue, helping identify projects with significant closure delays."),
                dcc.Dropdown(id="pending-project-select"),
                html.Button("Send Reminder Email", id="send-pending-mail-btn"),
                html.Div(id="pending-mail-status"),
                dcc.Graph(id="delay-days-graph", style=graph_style())
            ]),

            html.Div(style=card_style(), children=[
                html.H4("Upcoming Deadlines (Next 3 Months)"),
                html.P("This graph displays the remaining days until project end dates, highlighting projects with approaching deadlines in the near term."),
                dcc.Graph(id="upcoming-deadlines-graph", style=graph_style())
            ])
        ])
    ])
#pages
def revisions_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[

        html.Button("⬅ Back", id="back-home-4"),


        section_header(
            "Project Revisions",
            "Analyzes project revisions including time extensions, cost escalations, and duration changes.This section helps assess the impact of revisions on project timelines and financial planning, supporting better decision-making."
        ),


        html.Div(style=page_grid(), children=[

            html.Div(style=card_style(), children=[
                html.H4("Project-wise Extension Count"),
                html.P("This graph shows the number of time extensions approved for each project, highlighting projects with repeated schedule revisions."),
                dcc.Graph(id="extension-count-graph", style=graph_style())
            ]),

            html.Div(style=card_style(), children=[
                html.H4("Project Cost Revision Timeline"),
                html.P("This graph tracks changes in project cost over time for selected projects, illustrating the pattern and magnitude of cost revisions."),
                dcc.Graph(id="project-cost-timeline-graph", style=graph_style())
            ])
        ]),

        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Cost Increase vs Duration Increase"),
                html.P("This graph compares the number of cost increases with duration extensions across projects, helping identify relationships between budget escalation and schedule delays."),
                dcc.Graph(id="cost-vs-duration-graph", style=graph_style())
            ])
        ])
    ])
#pages
def client_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[

        html.Button("⬅ Back", id="back-home-5"),

        section_header(
            "Client Overview",
            "Provides insights into client categories, sector-wise participation, and private sector involvement.This section helps understand client distribution patterns and collaboration trends across different project stakeholders."
        ),


        html.Div(style=page_grid(), children=[

            html.Div(style=card_style(), children=[
                html.H4("Client Category Breakdown"),
                html.P("This graph shows the distribution of projects across client categories, providing insight into the overall client composition."),
                dcc.RadioItems(
                    id="client-type-radio-8b",
                    options=[
                        {"label": "Government", "value": "Government"},
                        {"label": "Private", "value": "Private"}
                    ],
                    value="Government",
                    inline=True
                ),
                dcc.Dropdown(
                    id="client-view-mode",
                    options=[
                        {"label": "Overall", "value": "OVERALL"},
                        {"label": "CY", "value": "CY"},
                        {"label": "FY", "value": "FY"}
                    ],
                    value="OVERALL"
                ),
                dcc.Graph(id="client-subtype-graph", style=graph_style())
            ])
        ]),

  

    ])



app.layout = html.Div(
    style={
        "minHeight": "100vh",
        "backgroundImage": "url('/assets/texture.png')",
        "backgroundRepeat": "repeat",
        "padding": "30px"
    },
    children=[

        # 🔑 Controls which page is visible
        dcc.Store(id="current-view", data="HOME"),

        # ================= HOME =================
        html.Div(
            id="section-home",
            children=home_layout()
        ),

        # ================= PROJECT OVERVIEW =================
        html.Div(
            id="section-overview",
            style={"display": "none"},
            children=overview_layout()
        ),

        # ================= FINANCIAL SUMMARY =================
        html.Div(
            id="section-financial",
            style={"display": "none"},
            children=financial_layout()
        ),

        # ================= CLOSURE & DEADLINES =================
        html.Div(
            id="section-closure",
            style={"display": "none"},
            children=closure_layout()
        ),

        # ================= PROJECT REVISIONS =================
        html.Div(
            id="section-revisions",
            style={"display": "none"},
            children=revisions_layout()
        ),

        # ================= CLIENT OVERVIEW =================
        html.Div(
            id="section-client",
            style={"display": "none"},
            children=client_layout()
        ),
     

    ]
)





        


        


#-------------------
#CALLBACKS
#-------------------
#page calling callback
@app.callback(
    Output("section-home", "style"),
    Output("section-overview", "style"),
    Output("section-financial", "style"),
    Output("section-closure", "style"),
    Output("section-revisions", "style"),
    Output("section-client", "style"),
  
    Input("current-view", "data")
)
def toggle_sections(view):

    hidden = {"display": "none"}
    visible = {"display": "block"}

    return (
        visible if view == "HOME" else hidden,
        visible if view == "OVERVIEW" else hidden,
        visible if view == "FINANCIAL" else hidden,
        visible if view == "CLOSURE" else hidden,
        visible if view == "REVISIONS" else hidden,
        visible if view == "CLIENT" else hidden,
      
    )
#button
@app.callback(
    Output("current-view", "data"),

    # -------- HOME BUTTONS --------
    Input("btn-overview", "n_clicks"),
    Input("btn-financial", "n_clicks"),
    Input("btn-closure", "n_clicks"),
    Input("btn-revisions", "n_clicks"),
    Input("btn-client", "n_clicks"),

    # -------- BACK BUTTONS --------
    Input("back-home-1", "n_clicks"),
    Input("back-home-2", "n_clicks"),
    Input("back-home-3", "n_clicks"),
    Input("back-home-4", "n_clicks"),
    Input("back-home-5", "n_clicks"),



    prevent_initial_call=True
)
def switch_view(*_):

    trigger = ctx.triggered_id

    # -------- HOME → SECTION --------
    if trigger == "btn-overview":
        return "OVERVIEW"

    if trigger == "btn-financial":
        return "FINANCIAL"

    if trigger == "btn-closure":
        return "CLOSURE"

    if trigger == "btn-revisions":
        return "REVISIONS"

    if trigger == "btn-client":
        return "CLIENT"
  


    # -------- BACK → HOME --------
    return "HOME"


#graph callbakcs
@app.callback(
    Output("projects-year-graph", "figure"),
    Input("year-type-toggle", "value")
)
def update_projects_year_graph(year_type):

    temp_df = df.copy()

    if year_type == "CY":
        temp_df["year_group"] = temp_df["start_date"].apply(get_calendar_year)
        title = "Total Number of Projects Started per Calendar Year"
        x_label = "Calendar Year"
    else:
        temp_df["year_group"] = temp_df["start_date"].apply(get_financial_year)
        title = "Total Number of Projects Started per Financial Year"
        x_label = "Financial Year"

    year_counts = (
        temp_df
        .groupby("year_group")["project_no"]
        .nunique()
        .reset_index(name="project_count")
        .sort_values("year_group")
    )

    fig = px.bar(
        year_counts,
        x="year_group",
        y="project_count",
        title=title,
        labels={
            "year_group": x_label,
            "project_count": "Number of Projects"
        }
    )

    fig.update_layout(
        template="plotly_white",
        xaxis_tickangle=-45,
        yaxis=dict(dtick=1)
    )

    return fig
from dash import dcc
from dash import State, dcc

@app.callback(
    Output("download-projects-data", "data"),
    Input("download-projects-btn", "n_clicks"),   # ✅ ONLY trigger
    State("year-type-toggle", "value"),           # ✅ read-only
    prevent_initial_call=True
)
def download_projects_year_data(n_clicks, year_type):

    temp_df = df.copy()

    if year_type == "CY":
        temp_df["year_group"] = temp_df["start_date"].apply(get_calendar_year)
        filename = "projects_started_calendar_year.csv"
    else:
        temp_df["year_group"] = temp_df["start_date"].apply(get_financial_year)
        filename = "projects_started_financial_year.csv"

    export_df = (
        temp_df[["project_no", "year_group"]]
        .sort_values(["year_group", "project_no"])
    )

    return dcc.send_data_frame(
        export_df.to_csv,
        filename,
        index=False
    )




@app.callback(
    Output("amount-year-graph", "figure"),
    Input("amount-year-radio", "value")
)
def update_amount_year_graph(year_type):

    temp_df = amt_df.copy()

    if year_type == "CY":
        temp_df["year_group"] = temp_df["date"].dt.year.astype(str)
        title = "Total Amount Received per Calendar Year (₹ Lakhs)"
    else:
        temp_df["year_group"] = temp_df["date"].apply(get_financial_year)
        title = "Total Amount Received per Financial Year (₹ Lakhs)"

    summary = (
        temp_df
        .groupby("year_group")["amount_received"]
        .sum()
        .reset_index()
        .sort_values("year_group")
    )

    # Convert to Lakhs
    summary["amount_lakhs"] = summary["amount_received"] / 1_00_000

    fig = px.bar(
        summary,
        x="year_group",
        y="amount_lakhs",
        title=title,
        labels={
            "year_group": "Year",
            "amount_lakhs": "Amount Received (₹ Lakhs)"
        },
        color_discrete_sequence=["#ff7f0e"]
    )

    fig.update_layout(
        template="plotly_white",
        yaxis_title="Amount Received (₹ Lakhs)"
    )

    fig.update_traces(
        hovertemplate="Year: %{x}<br>Amount: ₹ %{y:.2f} Lakhs<extra></extra>"
    )

    return fig
# graph 2 download callback
from dash import State, dcc
from dash import State, dcc

@app.callback(
    Output("download-amount-data", "data"),
    Input("download-amount-btn", "n_clicks"),     # ✅ only trigger
    State("amount-year-radio", "value"),          # FY / CY
    prevent_initial_call=True
)
def download_amount_year_detailed(n_clicks, year_type):

    temp_df = amt_df.copy()

    # -------------------------
    # Assign year bucket
    # -------------------------
    if year_type == "CY":
        temp_df["year_group"] = temp_df["date"].dt.year.astype(str)
        filename = "amount_received_calendar_year_detailed.csv"
    else:
        temp_df["year_group"] = temp_df["date"].apply(get_financial_year)
        filename = "amount_received_financial_year_detailed.csv"

    # -------------------------
    # Prepare detailed export
    # -------------------------
    export_df = temp_df[[
        "year_group",
        "project_no",
        "date",
        "amount_received"
    ]].copy()

    export_df.rename(columns={
        "date": "payment_date",
        "amount_received": "amount_rupees"
    }, inplace=True)

    # Convert to Lakhs (for readability)
    export_df["amount_lakhs"] = (
        export_df["amount_rupees"] / 1_00_000
    )

    # Sort nicely
    export_df = export_df.sort_values(
        ["year_group", "project_no", "payment_date"]
    )

    # -------------------------
    # Download
    # -------------------------
    return dcc.send_data_frame(
        export_df.to_csv,
        filename,
        index=False
    )


#graph 3 calback
@app.callback(
    Output("amount-project-ratio-graph", "figure"),
    Input("ratio-year-radio", "value")
)
def update_amount_project_ratio(year_type):

    # ----- Amount aggregation -----
    temp_amt = amt_df.copy()
    if year_type == "CY":
        temp_amt["year_group"] = temp_amt["date"].dt.year.astype(str)
        title = "Average Amount per Project (Calendar Year, ₹ Lakhs)"
    else:
        temp_amt["year_group"] = temp_amt["date"].apply(get_financial_year)
        title = "Average Amount per Project (Financial Year, ₹ Lakhs)"

    amt_summary = temp_amt.groupby("year_group")["amount_received"].sum()

    # ----- Project count -----
    temp_proj = df.copy()
    if year_type == "CY":
        temp_proj["year_group"] = temp_proj["start_date"].dt.year.astype(str)
    else:
        temp_proj["year_group"] = temp_proj["start_date"].apply(get_financial_year)

    proj_count = temp_proj.groupby("year_group")["project_no"].nunique()

    # ----- Combine -----
    ratio_df = pd.concat([amt_summary, proj_count], axis=1).dropna()
    ratio_df["avg_amount_lakhs"] = (
        ratio_df["amount_received"] / ratio_df["project_no"] / 1_00_000
    )

    ratio_df = ratio_df.reset_index()

    fig = px.bar(
        ratio_df,
        x="year_group",
        y="avg_amount_lakhs",
        title=title,
        labels={
            "year_group": "Year",
            "avg_amount_lakhs": "Avg Amount / Project (₹ Lakhs)"
        },
        color_discrete_sequence=["#2ca02c"]
    )

    fig.update_layout(
        template="plotly_white",
        yaxis_title="Avg Amount / Project (₹ Lakhs)"
    )

    return fig
#download callback
from dash import ctx
from dash.exceptions import PreventUpdate
import io

@app.callback(
    Output("download-ratio-data", "data"),
    Input("download-ratio-btn", "n_clicks"),
    Input("ratio-year-radio", "value"),
    prevent_initial_call=True
)
def download_avg_amount_per_project(n_clicks, year_type):

    if ctx.triggered_id != "download-ratio-btn":
        raise PreventUpdate

    # ----- Amount side -----
    temp_amt = amt_df.copy()
    if year_type == "CY":
        temp_amt["year"] = temp_amt["date"].dt.year.astype(str)
        year_label = "Calendar Year"
    else:
        temp_amt["year"] = temp_amt["date"].apply(get_financial_year)
        year_label = "Financial Year"

    amt_summary = temp_amt.groupby("year")["amount_received"].sum()

    # ----- Project count side -----
    temp_proj = df.copy()
    if year_type == "CY":
        temp_proj["year"] = temp_proj["start_date"].dt.year.astype(str)
    else:
        temp_proj["year"] = temp_proj["start_date"].apply(get_financial_year)

    proj_count = temp_proj.groupby("year")["project_no"].nunique()

    # ----- Combine -----
    out_df = pd.concat([amt_summary, proj_count], axis=1).dropna()
    out_df = out_df.reset_index()
    out_df["average_amount_per_project_lakhs"] = (
        out_df["amount_received"] / out_df["project_no"] / 1_00_000
    )

    out_df.rename(columns={
        "year": year_label,
        "project_no": "Number of Projects",
        "amount_received": "Total Amount Received",
        "average_amount_per_project_lakhs": "Avg Amount per Project (₹ Lakhs)"
    }, inplace=True)

    return dcc.send_data_frame(
        out_df.to_excel,
        filename=f"Average_Amount_per_Project_{year_type}.xlsx",
        index=False
    )


#graph 4 callback
@app.callback(
    Output("project-status-graph", "figure"),
    Input("project-status-graph", "figure")
)
def update_project_status(_):

    # -------------------------------
    # Base project list
    # -------------------------------
    base_df = df[["project_no", "closure_date"]].drop_duplicates().copy()

    base_df["closure_date"] = pd.to_datetime(
        base_df["closure_date"], errors="coerce", dayfirst=True
    )

    # -------------------------------
    # Latest end date per project
    # -------------------------------
    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    base_df = base_df.merge(latest_end, on="project_no", how="left")

    # -------------------------------
    # TODAY (dynamic baseline)
    # -------------------------------
    today = pd.Timestamp.today().normalize()

    # -------------------------------
    # Derive status
    # -------------------------------
    def derive_status(row):
        if pd.notna(row["closure_date"]):
            return "Closed"
        if pd.isna(row["latest_end_date"]):
            return "Ongoing"
        if row["latest_end_date"] >= today:
            return "Ongoing"
        return "Pending for Closure"

    base_df["derived_status"] = base_df.apply(derive_status, axis=1)

    # -------------------------------
    # Count statuses
    # -------------------------------
    status_count = (
        base_df["derived_status"]
        .value_counts()
        .rename_axis("status")
        .reset_index(name="count")
    )

    if status_count.empty:
        return px.bar(title="No Project Status Data Available")

    # -------------------------------
    # Plot
    # -------------------------------
    fig = px.bar(
        status_count,
        x="status",
        y="count",
        title="Project Status (Dynamic w.r.t Current Date)",
        labels={
            "status": "Project Status",
            "count": "Number of Projects"
        },
        color="status",
        color_discrete_map={
            "Closed": "#2ca02c",
            "Ongoing": "#1f77b4",
            "Pending for Closure": "#ff7f0e"
        }
    )

    fig.update_layout(
        template="plotly_white",
        yaxis=dict(dtick=1)
    )

    return fig


#graph 5

@app.callback(
    Output("cumulative-status-graph", "figure"),
    Input("status-year-radio", "value")
)
def update_cumulative_status_graph(year_mode):

    status_df = build_cumulative_status_df(
        project_df=df,
        end_df=end_df,
        mode=year_mode
    ).copy()

    # 🔑 DISPLAY-ONLY rename (logic untouched)
    status_df = status_df.rename(columns={
        "Completed": "Closed"
    })

    fig = px.bar(
        status_df,
        x="year",
        y=["Closed", "Pending for Closure", "Ongoing"],
        barmode="group",
        title="Cumulative Project Status Over Time",
        labels={
            "value": "Number of Projects",
            "year": "Year",
            "variable": "Project Status"
        },
        color_discrete_map={
            "Closed": "#2ca02c",
            "Ongoing": "#1f77b4",
            "Pending for Closure": "#ff7f0e"
        }
    )

    fig.update_layout(
        template="plotly_white",
        xaxis_tickangle=-45,
        yaxis=dict(dtick=1)
    )

    return fig

  

#download callback
@app.callback(
    Output("download-cumulative-status-data", "data"),
    Input("download-cumulative-status-btn", "n_clicks"),
    Input("status-year-radio", "value"),
    prevent_initial_call=True
)
def download_cumulative_project_status(n_clicks, year_type):

    if ctx.triggered_id != "download-cumulative-status-btn":
        raise PreventUpdate

    today = pd.Timestamp.today().normalize()

    base_df = df[["project_no", "start_date", "closure_date"]].drop_duplicates().copy()
    base_df["start_date"] = pd.to_datetime(base_df["start_date"], errors="coerce", dayfirst=True)
    base_df["closure_date"] = pd.to_datetime(base_df["closure_date"], errors="coerce", dayfirst=True)

    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    base_df = base_df.merge(latest_end, on="project_no", how="left")

    if year_type == "CY":
        base_df["year"] = base_df["start_date"].dt.year
        year_label = "Calendar Year"
    else:
        base_df["year"] = base_df["start_date"].apply(get_financial_year)
        year_label = "Financial Year"

    years = sorted(base_df["year"].dropna().unique())

    rows = []

    for y in years:
        subset = base_df[base_df["year"] <= y]

        completed = subset["closure_date"].notna().sum()

        pending = subset[
            subset["closure_date"].isna() &
            subset["latest_end_date"].notna() &
            (subset["latest_end_date"] < today)
        ].shape[0]

        ongoing = subset[
            subset["closure_date"].isna() &
            (
                subset["latest_end_date"].isna() |
                (subset["latest_end_date"] >= today)
            )
        ].shape[0]

        rows.append({
            year_label: y,
            "Completed": completed,
            "Pending for Closure": pending,
            "Ongoing": ongoing
        })

    out_df = pd.DataFrame(rows)

    return dcc.send_data_frame(
        out_df.to_excel,
        filename=f"Cumulative_Project_Status_{year_type}.xlsx",
        index=False
    )

# #graph 6 callback

@app.callback(
    Output("delay-days-graph", "figure"),
    Input("delay-days-graph", "id")   # run once on load
)
def update_delay_days_graph(_):

    # --------------------------------------------------
    # Get pending projects (business logic)
    # --------------------------------------------------
    pending_df = get_pending_projects_with_delay(df, end_df)

    # --------------------------------------------------
    # EMPTY STATE (this is what you're seeing right now)
    # --------------------------------------------------
    if pending_df.empty:
        fig = px.bar(title="Closure Delay (Overdue Projects Pending for Closure)")

        fig.update_layout(
            template="plotly_white",
            height=300,
            xaxis=dict(visible=False),
            yaxis=dict(visible=False),
            annotations=[
                dict(
                    text="🎉 No projects are currently pending for closure",
                    xref="paper",
                    yref="paper",
                    x=0.5,
                    y=0.5,
                    showarrow=False,
                    font=dict(size=14)
                )
            ],
            margin=dict(l=40, r=40, t=60, b=40)
        )

        return fig

    # --------------------------------------------------
    # NORMAL CASE (when pending projects exist)
    # --------------------------------------------------
    pending_df = pending_df.sort_values("delay_days", ascending=True)

    fig = px.bar(
        pending_df,
        x="delay_days",
        y="project_no",
        orientation="h",
        title="Closure Delay (Overdue Projects Pending for Closure)",
        labels={
            "delay_days": "Delay (Days)",
            "project_no": "Project Number"
        }
    )

    fig.update_layout(
        template="plotly_white",

         # 🔑 dynamic height
                                  # 🔑 slim bars

        yaxis=dict(
            autorange="reversed",
            automargin=True,
            tickmode="array"
        ),

        margin=dict(
            l=80,
            r=40,
            t=60,
            b=50
        )
    )

    fig.update_traces(
        hovertemplate=(
            "Project: %{y}<br>"
            "Delay: %{x} days<extra></extra>"
        )
    )

    return fig

@app.callback(
    Output("download-delay-days-data", "data"),
    Input("download-delay-days-btn", "n_clicks"),
    prevent_initial_call=True
)
def download_delay_days_data(_):

    pending_df = get_pending_projects_with_delay(df, end_df)

    export_df = pending_df[[
        "project_no",
        "mail",
        "latest_end_date",
        "delay_days"
    ]]

    return dcc.send_data_frame(
        export_df.to_excel,
        "Pending_Project_Delay_Days.xlsx",
        index=False
    )
@app.callback(
    Output("pending-project-select", "options"),
    Input("delay-days-graph", "figure")
)
def populate_pending_projects(_):

    pending_df = get_pending_projects_with_delay(df, end_df)

    return [
        {
            "label": f"{r.project_no} — {r.delay_days} days pending",
            "value": r.project_no
        }
        for _, r in pending_df.iterrows()
    ]
@app.callback(
    Output("pending-mail-status", "children"),
    Input("send-pending-mail-btn", "n_clicks"),
    State("pending-project-select", "value"),
    prevent_initial_call=True
)
def send_pending_project_mail(_, project_no):

    if not project_no:
        return "Please select a project first."

    pending_df = get_pending_projects_with_delay(df, end_df)

    row = pending_df[pending_df["project_no"] == project_no].iloc[0]

    email_body = f"""
Dear Project Investigator,

Your project {project_no} is pending for closure by {row.delay_days} days.

Latest End Date: {row.latest_end_date.date()}

Kindly take the necessary action.

Regards,
Project Monitoring Office
"""

    email_row = {
        "project_no": project_no,
        "mail": row.mail,
        "delay_days": row.delay_days,
        "latest_end_date": row.latest_end_date,
        "email_subject": "Reminder: Project Pending for Closure",
        "email_body": email_body.strip(),
        "sent_status": "PENDING",
        "last_attempt_date": pd.Timestamp.today().date()
    }

    queue_path = OUTPUT_DIR / "email_queue.csv"

    queue_df = (
        pd.read_csv(queue_path)
        if queue_path.exists()
        else pd.DataFrame(columns=email_row.keys())
    )

    queue_df = pd.concat(
        [queue_df, pd.DataFrame([email_row])],
        ignore_index=True
    )

    queue_df.to_csv(queue_path, index=False)

    return f"Email queued for project {project_no}"

#graph 7 calllback
@app.callback(
    Output("extension-count-graph", "figure"),
    Input("extension-count-graph", "id")  # run once on load
)
def update_extension_count_graph(_):

    # Count number of end dates per project
    ext_df = (
        end_df
        .groupby("project_no")
        .agg(
            total_end_dates=("end_date", "count"),
            latest_end_date=("end_date", "max")
        )
        .reset_index()
    )

    # Extensions = total end dates - 1
    ext_df["extensions_count"] = ext_df["total_end_dates"] - 1

    # Keep only projects with extensions
    ext_df = ext_df[ext_df["extensions_count"] > 0]

    if ext_df.empty:
        return px.bar(title="No Projects with Extensions")

    # Sort descending
    ext_df = ext_df.sort_values("extensions_count", ascending=True)

    fig = px.bar(
        ext_df,
        x="extensions_count",
        y="project_no",
        orientation="h",
        title="Number of Extensions per Project",
        labels={
            "extensions_count": "Number of Extensions",
            "project_no": "Project Number"
        }
    )

    
    fig.update_layout(
    template="plotly_white",
    xaxis=dict(
        tickmode="linear",
        tick0=0,
        dtick=1
        )
    )

    fig.update_traces(
        hovertemplate=(
            "Project: %{y}<br>"
            "Extensions: %{x}<br>"
            "Latest End Date: %{customdata[0]}<extra></extra>"
        ),
        customdata=ext_df[["latest_end_date"]].values
    )

    return fig
#download
@app.callback(
    Output("download-extension-count-data", "data"),
    Input("download-extension-count-btn", "n_clicks"),
    prevent_initial_call=True
)
def download_extension_count_data(n_clicks):

    ext_df = (
        end_df
        .groupby("project_no")
        .agg(
            total_end_dates=("end_date", "count"),
            latest_end_date=("end_date", "max")
        )
        .reset_index()
    )

    ext_df["extensions_count"] = ext_df["total_end_dates"] - 1

    # Only extended projects
    ext_df = ext_df[ext_df["extensions_count"] > 0]

    export_df = ext_df[[
        "project_no",
        "extensions_count",
        "latest_end_date"
    ]].sort_values("extensions_count", ascending=False)

    return dcc.send_data_frame(
        export_df.to_excel,
        filename="Project_Extensions_Count.xlsx",
        index=False
    )

#ends


# =========================
# GRAPH 8B CALLBACK
# =========================
@app.callback(
    Output("client-subtype-graph", "figure"),
    Input("client-type-radio-8b", "value"),
    Input("client-view-mode", "value")
)
def update_client_category_yearwise(client_type, view_mode):

    temp_df = df.copy()

    # Filter by client type + valid subtype
    temp_df = temp_df[
        (temp_df["client_type"] == client_type) &
        (temp_df["client_subtype"].notna()) &
        (temp_df["client_subtype"] != "")
    ]

    if temp_df.empty:
        return px.bar(title="No data available")

    # =================================================
    # OVERALL — PURE CATEGORY COUNTS (NO YEAR)
    # =================================================
    if view_mode == "OVERALL":

        summary = (
            temp_df
            .groupby("client_subtype")
            .size()
            .reset_index(name="Projects")
            .sort_values("Projects", ascending=False)
        )

        fig = px.bar(
            summary,
            x="client_subtype",
            y="Projects",
            title=f"{client_type} Projects by Category (Overall)",
            labels={
                "Type": "Client Category",
                "Projects": "Number of Projects"
            }
        )

    # =================================================
    # CALENDAR YEAR — STACKED
    # =================================================
    elif view_mode == "CY":

        temp_df = temp_df.dropna(subset=["start_date"])
        temp_df["year"] = temp_df["start_date"].dt.year.astype(str)

        summary = (
            temp_df
            .groupby(["year", "client_subtype"])
            .size()
            .reset_index(name="Projects")
        )

        fig = px.bar(
            summary,
            x="year",
            y="Projects",
            color="client_subtype",
            barmode="stack",
            title=f"{client_type} Projects by Category (Calendar Year)",
            labels={"year": "Year"}
        )

    # =================================================
    # FINANCIAL YEAR — STACKED
    # =================================================
    else:  # FY

        temp_df = temp_df.dropna(subset=["start_date"])
        temp_df["year"] = temp_df["start_date"].apply(get_financial_year)

        summary = (
            temp_df
            .groupby(["year", "client_subtype"])
            .size()
            .reset_index(name="Projects")
        )

        fig = px.bar(
            summary,
            x="year",
            y="Projects",
            color="client_subtype",
            barmode="stack",
            title=f"{client_type} Projects by Category (Financial Year)",
            labels={"year": "Financial Year"}
        )

    
    fig.update_layout(
    template="plotly_white",
    xaxis_title=None,
    yaxis_title="Number of Projects",
    legend_title="Client Category",
    yaxis=dict(
        tickmode="linear",
        tick0=0,
        dtick=1
        )
    )

    


    return fig


#end
#callback for 9th one
@app.callback(
    Output("closure-delay-graph", "figure"),
    Input("closure-delay-graph", "id")   # run once on load
)
def update_closure_delay_graph(_):

    # -----------------------------
    # Latest end date per project
    # -----------------------------
    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    # -----------------------------
    # Base dataframe
    # -----------------------------
    base_df = df[["project_no", "closure_date"]].drop_duplicates().copy()

    base_df["closure_date"] = pd.to_datetime(
        base_df["closure_date"],
        errors="coerce",
        dayfirst=True
    )

    base_df = base_df.merge(
        latest_end,
        on="project_no",
        how="left"
    )

    # -----------------------------
    # Keep only CLOSED projects
    # -----------------------------
    closed_df = base_df[
        base_df["closure_date"].notna() &
        base_df["latest_end_date"].notna()
    ].copy()

    if closed_df.empty:
        return px.bar(title="No Closed Projects with End Dates")

    # -----------------------------
    # Compute difference (days)
    # -----------------------------
    closed_df["delay_days"] = (
        closed_df["closure_date"] - closed_df["latest_end_date"]
    ).dt.days

    # Sort for clean visualization
    closed_df = closed_df.sort_values("delay_days")

    # -----------------------------
    # Plot
    # -----------------------------
    fig = px.bar(
        closed_df,
        x="delay_days",
        y="project_no",
        orientation="h",
        title="Difference Between Latest End Date and Closure Date (Days)",
        labels={
            "delay_days": "Days ",
            "project_no": "Project Number"
        }
    )

    fig.update_layout(
    template="plotly_white",

    xaxis_title="Days",
    yaxis_title="Project Number",

    # 🔑 THIS is the key part
    bargap=0.8,              # slims bar height (0.6–0.85 works best)

    height=400,              # prevents tall stretching

    yaxis=dict(
        automargin=True,
        tickmode="array"     # prevents auto spreading
    ),

    margin=dict(
        l=80,
        r=40,
        t=60,
        b=50
    )
)


    fig.update_traces(
        hovertemplate=(
            "Project: %{y}<br>"
            "Difference: %{x} days<extra></extra>"
        )
    )

    return fig
#end
#callback
#g10
@app.callback(
    Output("pending-amount-graph", "figure"),
    Input("pending-amount-graph", "id")  # run once on load
)
def update_pending_amount_graph(_):

    # -----------------------------------
    # 1. Load total project cost history
    # -----------------------------------
    cost_hist = pd.read_csv(
        OUTPUT_DIR / "total_project_cost_history.csv"
    )

    cost_hist["revision_date"] = pd.to_datetime(
        cost_hist["revision_date"], errors="coerce"
    )

    # -----------------------------------
    # 2. 🔑 LATEST COST PER PROJECT (THIS IS THE KEY FIX)
    # -----------------------------------
    latest_cost = (
        cost_hist
        .sort_values(["project_no", "revision_date"])   # ensure correct order
        .groupby("project_no", as_index=False)
        .tail(1)                                        # take ONLY latest row
        [["project_no", "total_cost"]]                  # keep only what we need
    )

    # -----------------------------------
    # 3. Total amount received per project
    # -----------------------------------
    received_df = (
        amt_df
        .groupby("project_no", as_index=False)["amount_received"]
        .sum()
        .rename(columns={"amount_received": "total_received"})
    )

    # -----------------------------------
    # 4. Merge cost vs received
    # -----------------------------------
    merged = latest_cost.merge(
        received_df,
        on="project_no",
        how="left"
    )

    merged["total_received"] = merged["total_received"].fillna(0)

    # -----------------------------------
    # 5. Pending calculation
    # -----------------------------------
    merged["pending_amount"] = (
        merged["total_cost"] - merged["total_received"]
    )

    pending_df = merged[merged["pending_amount"] > 0].copy()

    if pending_df.empty:
        return px.bar(title="No Pending Amounts")

    pending_df["pending_lakhs"] = pending_df["pending_amount"] / 1_00_000
    pending_df = pending_df.sort_values("pending_lakhs")

    # -----------------------------------
    # 6. Plot
    # -----------------------------------
    fig = px.bar(
        pending_df,
        x="pending_lakhs",
        y="project_no",
        orientation="h",
        title="Pending Amount per Project (₹ Lakhs)",
        labels={
            "pending_lakhs": "Pending Amount (₹ Lakhs)",
            "project_no": "Project Number"
        }
    )

    fig.update_layout(
        template="plotly_white",
        yaxis=dict(autorange="reversed"),
        margin=dict(l=80, r=40, t=60, b=50)
    )

    fig.update_traces(
        hovertemplate=(
            "Project: %{y}<br>"
            "Pending: ₹ %{x:.2f} Lakhs<extra></extra>"
        )
    )

    return fig


@app.callback(
    Output("download-pending-amount-data", "data"),
    Input("download-pending-amount-btn", "n_clicks"),
    prevent_initial_call=True
)
def download_pending_amount_data(n_clicks):

    # Total received per project
    received_df = (
        amt_df
        .groupby("project_no", as_index=False)["amount_received"]
        .sum()
        .rename(columns={"amount_received": "total_received"})
    )

    cost_df = (
        df[["project_no", "total_project_cost"]]
        .drop_duplicates()
        .copy()
    )

    cost_df["total_project_cost"] = pd.to_numeric(
        cost_df["total_project_cost"], errors="coerce"
    )

    merged = cost_df.merge(
        received_df,
        on="project_no",
        how="left"
    )

    merged["total_received"] = merged["total_received"].fillna(0)

    merged["pending_amount"] = (
        merged["total_project_cost"] - merged["total_received"]
    )

    export_df = merged[
        merged["pending_amount"] > 0
    ][[
        "project_no",
        "total_project_cost",
        "total_received",
        "pending_amount"
    ]].sort_values(
        "pending_amount", ascending=False
    )

    return dcc.send_data_frame(
        export_df.to_excel,
        filename="Pending_Amount_per_Project.xlsx",
        index=False
    )

#end

#callback alert g10

@app.callback(
    Output("upcoming-deadlines-graph", "figure"),
    Input("upcoming-deadlines-graph", "id")  # run once
)
def update_upcoming_deadlines_graph(_):

    today = pd.Timestamp.today().normalize()
    three_months_ahead = today + pd.DateOffset(months=3)

    # Latest end date per project
    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    # Filter: deadlines approaching
    alert_df = latest_end[
        (latest_end["latest_end_date"] > today) &
        (latest_end["latest_end_date"] <= three_months_ahead)
    ].copy()

    if alert_df.empty:
        return px.bar(title="No Projects Approaching Deadline in Next 3 Months")

    alert_df["days_remaining"] = (
        alert_df["latest_end_date"] - today
    ).dt.days

    alert_df = alert_df.sort_values("days_remaining")

    fig = px.bar(
        alert_df,
        x="days_remaining",
        y="project_no",
        orientation="h",
        title="Days Remaining Until Project End Date",
        labels={
            "days_remaining": "Days Remaining",
            "project_no": "Project Number"
        }
    )

    fig.update_layout(
        template="plotly_white",
        yaxis=dict(autorange="reversed")
    )

    fig.update_traces(
        hovertemplate=(
            "Project: %{y}<br>"
            "Days Remaining: %{x}<br>"
            "End Date: %{customdata[0]}<extra></extra>"
        ),
        customdata=alert_df[["latest_end_date"]].values
    )
    fig.update_layout(
    template="plotly_white",

    height=380,          # 🔑 prevents vertical stretching
    bargap=0.8,          # 🔑 slims bar thickness

    yaxis=dict(
        automargin=True,
        tickmode="array"  # 🔑 stops full-height expansion
    ),

    margin=dict(
        l=80,
        r=40,
        t=60,
        b=50
    )
)


    return fig
@app.callback(
    Output("download-upcoming-deadlines-data", "data"),
    Input("download-upcoming-deadlines-btn", "n_clicks"),
    prevent_initial_call=True
)
def download_upcoming_deadlines_data(n_clicks):

    today = pd.Timestamp.today().normalize()
    three_months_ahead = today + pd.DateOffset(months=3)

    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )

    alert_df = latest_end[
        (latest_end["latest_end_date"] > today) &
        (latest_end["latest_end_date"] <= three_months_ahead)
    ].copy()

    alert_df["days_remaining"] = (
        alert_df["latest_end_date"] - today
    ).dt.days

    export_df = alert_df[[
        "project_no",
        "latest_end_date",
        "days_remaining"
    ]].sort_values("days_remaining")

    return dcc.send_data_frame(
        export_df.to_excel,
        filename="Upcoming_Project_Deadlines_Next_3_Months.xlsx",
        index=False
    )

#end

#extention clalback total cost
# =========================
@app.callback(
    Output("project-cost-timeline-graph", "figure"),
    Input("project-cost-timeline-graph", "id")
)
def update_project_cost_timeline(_):

    # -----------------------------
    # Load cost history
    # -----------------------------
    cost_df = pd.read_csv(OUTPUT_DIR / "total_project_cost_history.csv")

    if cost_df.empty:
        return px.bar(title="No Project Cost Revisions Found")

    cost_df["revision_date"] = pd.to_datetime(
        cost_df["revision_date"], errors="coerce"
    )

    # -----------------------------
    # Keep ONLY projects with revisions
    # -----------------------------
    revision_counts = cost_df.groupby("project_no").size()
    revised_projects = revision_counts[revision_counts > 1].index
    cost_df = cost_df[cost_df["project_no"].isin(revised_projects)]

    if cost_df.empty:
        return px.bar(title="No Projects with Cost Revisions")

    # -----------------------------
    # Merge START DATE from df
    # -----------------------------
    project_start_df = (
        df[["project_no", "start_date"]]
        .drop_duplicates("project_no")
    )

    project_start_df["start_date"] = pd.to_datetime(
        project_start_df["start_date"], errors="coerce"
    )

    cost_df = cost_df.merge(
        project_start_df,
        on="project_no",
        how="left"
    )

    # -----------------------------
    # Merge LATEST END DATE (🔥 FIX)
    # -----------------------------
    cost_df = cost_df.merge(
        latest_end_date_df,
        on="project_no",
        how="left"
    )

    # -----------------------------
    # Build figure
    # -----------------------------
    fig = px.line(
        title="Project Cost Revision Timeline",
        labels={
            "revision_date": "Revision Date",
            "cost_lakhs": "Total Project Cost (₹ Lakhs)"
        }
    )

    # -----------------------------
    # ONE TRACE PER PROJECT
    # -----------------------------
    for project, g in cost_df.groupby("project_no"):

        g = g.sort_values("revision_date").reset_index(drop=True)

        init = g.iloc[0]
        updates = g.iloc[1:]

        start_str = (
            init.start_date.strftime("%d-%m-%Y")
            if pd.notna(init.start_date)
            else "—"
        )

        end_str = (
            init.end_date.strftime("%d-%m-%Y")
            if pd.notna(init.end_date)
            else "—"
        )

        hover_text = (
            f"<b>Project:</b> {project}<br>"
            f"<b>Start Date:</b> {start_str}<br>"
            f"<b>End Date:</b> {end_str}<br><br>"
            f"<b>Initial Project Cost:</b><br>"
            f"₹ {init.cost_lakhs:.2f} Lakhs — {init.revision_date:%d-%m-%Y}<br><br>"
            f"<b>Updated Project Costs:</b><br>"
        )

        for _, r in updates.iterrows():
            hover_text += (
                f"₹ {r.cost_lakhs:.2f} Lakhs — "
                f"{r.revision_date:%d-%m-%Y}<br>"
            )

        fig.add_scatter(
            x=g["revision_date"],
            y=g["cost_lakhs"],
            mode="lines+markers",
            name=project,
            hovertemplate=hover_text + "<extra></extra>"
        )

    fig.update_layout(
        template="plotly_white",
        hovermode="closest",
        legend_title="Project Number"
    )

    return fig

#callback amount recieved
@app.callback(
    Output("new-project-amount-graph", "figure"),
    Input("new-project-amount-year-type", "value")
)
def update_new_project_amount_graph(year_type):

    # -----------------------------
    # Project start data
    # -----------------------------
    proj_df = df[["project_no", "start_date"]].dropna().copy()
    proj_df["start_date"] = pd.to_datetime(proj_df["start_date"])

    # -----------------------------
    # Amount received data
    # -----------------------------
    pay_df = amt_df.copy()
    pay_df["date"] = pd.to_datetime(pay_df["date"])

    # -----------------------------
    # Assign year buckets
    # -----------------------------
    if year_type == "CY":
        proj_df["year_bucket"] = proj_df["start_date"].dt.year.astype(str)
        pay_df["year_bucket"] = pay_df["date"].dt.year.astype(str)
        title = "Amount Received from Newly Started Projects (Calendar Year)"
        x_label = "Calendar Year"

    else:  # FY
        proj_df["year_bucket"] = proj_df["start_date"].apply(get_financial_year)
        pay_df["year_bucket"] = pay_df["date"].apply(get_financial_year)
        title = "Amount Received from Newly Started Projects (Financial Year)"
        x_label = "Financial Year"

    # -----------------------------
    # Merge projects with payments
    # -----------------------------
    merged = proj_df.merge(
        pay_df,
        on="project_no",
        how="inner"
    )

    # 🔑 KEEP ONLY SAME-YEAR PAYMENTS
    merged = merged[
        merged["year_bucket_x"] == merged["year_bucket_y"]
    ]

    if merged.empty:
        return px.bar(title="No Data Available")

    # -----------------------------
    # Aggregate
    # -----------------------------
    summary = (
        merged
        .groupby("year_bucket_x")["amount_received"]
        .sum()
        .reset_index()
        .rename(columns={"year_bucket_x": "year"})
    )

    summary["amount_lakhs"] = summary["amount_received"] / 1_00_000

    # -----------------------------
    # Plot
    # -----------------------------
    fig = px.bar(
        summary,
        x="year",
        y="amount_lakhs",
        title=title,
        labels={
            "year": x_label,
            "amount_lakhs": "Amount Received (₹ Lakhs)"
        }
    )
    fig.update_layout(
        template="plotly_white",
        yaxis=dict(
            tickmode="linear",
            tick0=0,
            dtick=10   # ✅ 0, 10, 20, 30 ...
        )
    )


    fig.update_layout(
        template="plotly_white",
        yaxis=dict(dtick=10)
    )

    # ✅ NO f-string here
    fig.update_traces(
        hovertemplate=
            "Year: %{x}<br>"
            "Amount: ₹ %{y:.2f} Lakhs"
            "<extra></extra>"
    )

    return fig


#callback total project cost for newly started project
@app.callback(
    Output("new-project-cost-graph", "figure"),
    Input("new-project-cost-year-type", "value")
)
def update_new_project_cost_graph(year_type):

    # -----------------------------
    # Base project data
    # -----------------------------
    base_df = df[[
        "project_no",
        "start_date",
        "total_project_cost"
    ]].dropna(subset=["start_date", "total_project_cost"]).copy()

    base_df["start_date"] = pd.to_datetime(
        base_df["start_date"],
        errors="coerce",
        dayfirst=True
    )

    base_df = base_df.dropna(subset=["start_date"])

    # -----------------------------
    # Parse INITIAL project cost
    # -----------------------------
    def get_initial_cost(cell):
        parsed = parse_amount_date(cell)
        if not parsed:
            return None
        # earliest entry = initial sanctioned cost
        return parsed[0][1]

    base_df["initial_cost"] = base_df["total_project_cost"].apply(get_initial_cost)
    base_df = base_df.dropna(subset=["initial_cost"])

    # -----------------------------
    # Assign year bucket
    # -----------------------------
    if year_type == "CY":
        base_df["year"] = base_df["start_date"].dt.year.astype(str)
        title = "Total Project Cost of Newly Started Projects (Calendar Year)"
        x_label = "Calendar Year"
    else:
        base_df["year"] = base_df["start_date"].apply(get_financial_year)
        title = "Total Project Cost of Newly Started Projects (Financial Year)"
        x_label = "Financial Year"

    # -----------------------------
    # Aggregate
    # -----------------------------
    summary = (
        base_df
        .groupby("year")["initial_cost"]
        .sum()
        .reset_index()
        .sort_values("year")
    )

    if summary.empty:
        return px.bar(title="No Valid Data Available")

    summary["cost_lakhs"] = summary["initial_cost"] / 1_00_000

    # -----------------------------
    # Plot
    # -----------------------------
    fig = px.bar(
        summary,
        x="year",
        y="cost_lakhs",
        title=title,
        labels={
            "year": x_label,
            "cost_lakhs": "Total Project Cost (₹ Lakhs)"
        }
    )
    fig.update_layout(
        template="plotly_white",
        yaxis=dict(
            tickmode="linear",
            tick0=0,
            dtick=10   # ✅ 0, 10, 20, 30 ...
        )
    )


    fig.update_layout(
        template="plotly_white",
        yaxis=dict(title="₹ Lakhs")
    )

    fig.update_traces(
        hovertemplate=
            "Year: %{x}<br>"
            "Total Cost: ₹ %{y:.2f} Lakhs"
            "<extra></extra>"
    )

    return fig

@app.callback(
    Output("cost-vs-duration-graph", "figure"),
    Input("cost-vs-duration-graph", "id")  # run once
)
def update_cost_vs_duration_scatter(_):

    df_raw = pd.read_csv(
        OUTPUT_DIR / "cost_vs_duration_increase.csv"
    )

    # -----------------------------
    # GROUP BY CLUSTER
    # -----------------------------
    grouped = (
        df_raw
        .groupby(
            ["cost_increase_count", "duration_increase_count"]
        )["project_no"]
        .apply(list)
        .reset_index()
    )

    # cluster size (number of projects)
    grouped["cluster_size"] = grouped["project_no"].apply(len)

    # hover text with all project numbers
    grouped["hover_text"] = grouped["project_no"].apply(
        lambda lst: "<br>".join(lst)
    )

    # -----------------------------
    # SCATTER PLOT
    # -----------------------------
    fig = px.scatter(
        grouped,
        x="cost_increase_count",
        y="duration_increase_count",
        size="cluster_size",          # ✅ FIXED
        size_max=35,
        title="Cost Increase vs Duration Increase (Project-wise)",
        labels={
            "cost_increase_count": "Number of Cost Increases",
            "duration_increase_count": "Number of Duration Increases"
        }
    )

    fig.update_traces(
        hovertemplate=
        "Cost Increases: %{x}<br>"
        "Duration Increases: %{y}<br>"
        "Projects in this cluster: %{marker.size}<br><br>"
        "<b>Project Numbers:</b><br>%{customdata}<extra></extra>",
        customdata=grouped["hover_text"]
    )

    fig.update_layout(
        template="plotly_white",
        xaxis=dict(dtick=1),
        yaxis=dict(dtick=1)
    )

    return fig



#ends





# -------------------------------
# Auto-open browser
# -------------------------------
def open_browser():
    webbrowser.open_new("http://127.0.0.1:8050")

if __name__ == "__main__":
    Timer(1, open_browser).start()
    app.run(debug=False)
