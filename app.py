import pandas as pd
import re
from pathlib import Path
import numpy as np
import smtplib
import ssl
import os
from email.message import EmailMessage
import json
import socket

INPUT_FILE = "data.xlsx"
OUTPUT_DIR = Path("backend_output")
OUTPUT_DIR.mkdir(exist_ok=True)

def get_sheet_name(file_path):
    """Extract the first sheet name from Excel file"""
    xls = pd.ExcelFile(file_path)
    return xls.sheet_names[0] if xls.sheet_names else "TSP"

SHEET_NAME = get_sheet_name(INPUT_FILE)

def split_items(cell):
    if pd.isna(cell):
        return []
    return [x.strip() for x in re.split(r"[;\n]", str(cell)) if x.strip()]

def parse_amount_date(cell):
    records = []
    for item in split_items(cell):
        match = re.search(r"([\d,]+)\s*\(([^)]+)\)", item)
        if match:
            amount = float(match.group(1).replace(",", ""))
            date = pd.to_datetime(match.group(2), errors="coerce", dayfirst=True)
            if not pd.isna(date):
                records.append((date.date(), amount))
    return sorted(records, key=lambda x: x[0])

def load_all_data():
    """Master data loading function - called on startup and refresh"""
    global df, amt_df, end_df, project_master_df, latest_end_date_df

    df = pd.read_excel(INPUT_FILE)

    df.columns = (
        df.columns.astype(str)
        .str.strip()
        .str.lower()
        .str.replace("\n", " ", regex=False)
        .str.replace(r"[^\w\s]", "", regex=True)
        .str.replace(" ", "_", regex=False)
    )

    df["start_date"] = pd.to_datetime(df["start_date"], errors="coerce", dayfirst=True)
    df["closure_date"] = pd.to_datetime(df["closure_date"], errors="coerce", dayfirst=True)

    def collapse_project_rows(group):
        result = {}
        for col in group.columns:
            if col == "project_no":
                result[col] = group[col].iloc[0]
            else:
                non_null = group[col].dropna()
                result[col] = non_null.iloc[-1] if not non_null.empty else None
        return pd.Series(result)

    project_master_df = (
        df.groupby("project_no", as_index=False)
          .apply(collapse_project_rows)
    )

    def split_items(cell):
        if pd.isna(cell):
            return []
        return [x.strip() for x in re.split(r"[;\n]", str(cell)) if x.strip()]

    def parse_dates(cell):
        if pd.isna(cell):
            return []
        text = str(cell).replace('"', '').replace("'", "")
        parts = re.split(r"[;\n]", text)
        dates = []
        for p in parts:
            p = p.strip().replace("\r", "").replace("\t", "").strip(";")
            if not p:
                continue
            d = pd.to_datetime(p, errors="coerce", dayfirst=True)
            if not pd.isna(d):
                dates.append(d.date())
        return sorted(set(dates))

    # def parse_amount_date(cell):
    #     records = []
    #     for item in split_items(cell):
    #         match = re.search(r"([\d,]+)\s*\(([^)]+)\)", item)
    #         if match:
    #             amount = float(match.group(1).replace(",", ""))
    #             date = pd.to_datetime(match.group(2), errors="coerce", dayfirst=True)
    #             if not pd.isna(date):
    #                 records.append((date.date(), amount))
    #     return sorted(records, key=lambda x: x[0])

    end_rows = []
    for _, row in df.iterrows():
        project_no = row.get("project_no")
        dates = parse_dates(row.get("end_date"))
        for d in dates:
            end_rows.append({
                "project_no": project_no,
                "end_date": d
            })

    end_df_raw = pd.DataFrame(end_rows)
    end_df_clean = (
        end_df_raw
        .drop_duplicates(subset=["project_no", "end_date"])
        .sort_values(["project_no", "end_date"])
    )
    end_df_clean["revision_index"] = (
        end_df_clean
        .groupby("project_no")
        .cumcount()
    )
    end_df_clean.to_csv(OUTPUT_DIR / "end_date_history.csv", index=False)
    end_df = end_df_clean.copy()
    end_df["end_date"] = pd.to_datetime(end_df["end_date"])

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
    amt_df_clean = (
        amt_df_raw
        .drop_duplicates(subset=["project_no", "date", "amount_received"])
        .sort_values(["project_no", "date"])
    )
    amt_df_clean.to_csv(OUTPUT_DIR / "amount_received_history.csv", index=False)
    amt_df = amt_df_clean.copy()
    amt_df["date"] = pd.to_datetime(amt_df["date"])

    latest_end_date_df = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
    )

    cost_rows = []
    for _, row in project_master_df.iterrows():
        parsed = parse_amount_date(row.get("total_project_cost"))
        if len(parsed) <= 1:
            continue
        parsed = sorted(parsed, key=lambda x: x[0])
        init_date, init_amt = parsed[0]
        cost_rows.append({
            "project_no": row["project_no"],
            "stage": "Initial Amount",
            "revision_order": 0,
            "revision_date": init_date,
            "total_cost": init_amt
        })
        for idx, (d, amt) in enumerate(parsed[1:], start=1):
            cost_rows.append({
                "project_no": row["project_no"],
                "stage": f"Updated Amount {idx}",
                "revision_order": idx,
                "revision_date": d,
                "total_cost": amt
            })

    cost_timeline_df = pd.DataFrame(cost_rows)
    cost_timeline_df["revision_date"] = pd.to_datetime(cost_timeline_df["revision_date"], errors="coerce")
    cost_timeline_df["cost_lakhs"] = cost_timeline_df["total_cost"] / 1_00_000
    cost_timeline_df.to_csv(OUTPUT_DIR / "total_project_cost_history.csv", index=False)

load_all_data()
def clean_amount_series(series):
    return pd.to_numeric(
        series.astype(str)
              .str.replace(",", "")
              .str.replace("₹", "", regex=False)
              .str.strip(),
        errors="coerce"
    )

# -----------------------------------
# Laboratory Share History
# -----------------------------------
lab_rows = []
for _, row in project_master_df.iterrows():
    for d, amt in parse_amount_date(row.get("laboratory_share_generated")):
        lab_rows.append({
            "project_no": row["project_no"],
            "date": d,
            "lab_share": amt
        })

lab_share_df = pd.DataFrame(lab_rows)
lab_share_df["date"] = pd.to_datetime(lab_share_df["date"], errors="coerce")
lab_share_df.to_csv(OUTPUT_DIR / "lab_share_history.csv", index=False)

# -----------------------------------
# Project Fee History
# -----------------------------------
fee_rows = []
for _, row in project_master_df.iterrows():
    for d, amt in parse_amount_date(row.get("project_fee_generated")):
        fee_rows.append({
            "project_no": row["project_no"],
            "date": d,
            "project_fee": amt
        })

project_fee_df = pd.DataFrame(fee_rows)
project_fee_df["date"] = pd.to_datetime(project_fee_df["date"], errors="coerce")
project_fee_df.to_csv(OUTPUT_DIR / "project_fee_history.csv", index=False)

def get_financial_year(date):
    year = date.year
    if date.month >= 4:
        return f"{year}-{year+1}"
    else:
        return f"{year-1}-{year}"

def get_calendar_year(date):
    return str(date.year)

def graph_style(height=450):
    return {
        "height": f"{height}px",
        "width": "100%"
    }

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
    base_df["closure_date"] = pd.to_datetime(base_df["closure_date"], errors="coerce", dayfirst=True)
    base_df = base_df.merge(latest_end, on="project_no", how="left")
    pending_df = base_df[
        base_df["closure_date"].isna() &
        base_df["latest_end_date"].notna() &
        (base_df["latest_end_date"] < today)
    ].copy()
    if pending_df.empty:
        return pending_df
    pending_df["delay_days"] = (today - pending_df["latest_end_date"]).dt.days
    return pending_df.sort_values("delay_days", ascending=False)

def get_year_end(year, mode="FY"):
    if mode == "FY":
        return pd.Timestamp(year + 1, 3, 31)
    else:
        return pd.Timestamp(year, 12, 31)

def build_cumulative_status_df(project_df, end_df, mode="FY"):
    min_year = project_df["start_date"].dt.year.min()
    max_year = pd.Timestamp.today().year
    latest_end = (
        end_df.sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )
    base_df = project_df.merge(latest_end, on="project_no", how="left")
    base_df["closure_date"] = pd.to_datetime(base_df["closure_date"], errors="coerce", dayfirst=True)
    rows = []
    for year in range(min_year, max_year + 1):
        year_end = get_year_end(year, mode)
        eligible = base_df[base_df["start_date"] <= year_end]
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

from dash import Dash, dcc, html, Input, Output, ctx, State
import pandas as pd
import plotly.express as px
import webbrowser
from threading import Timer

app = Dash(__name__, suppress_callback_exceptions=True)

def card_style():
    return {
        "backgroundColor": "white",
        "borderRadius": "16px",
        "padding": "20px",
        "boxShadow": "0 6px 16px rgba(0,0,0,0.08)",
        "height": "auto",
        "overflow": "hidden"
    }

def page_grid(cols="1fr 1fr"):
    return {
        "display": "grid",
        "gridTemplateColumns": cols,
        "gap": "40px",
        "marginTop": "50px"
    }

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
            html.Div(
                className="home-title-wrapper",
                children=[
                    html.H1(f"{SHEET_NAME} Project Analytics Dashboard", className="home-title", id="dashboard-title")
                ]
            ),
            html.Div(
                className="card-grid",
                children=[
                    html.Button(
                        className="home-card purple",
                        id="btn-overview",
                        children=[
                            html.Div("📊", className="card-icon"),
                            html.H3("Project Overview"),
                            html.P("Shows project start trends, overall progress, and completion status."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),
                    html.Button(
                        className="home-card red",
                        id="btn-financial",
                        children=[
                            html.Div("💰", className="card-icon"),
                            html.H3("Financial Summary"),
                            html.P("Displays funds received and average project costs over the years."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),
                    html.Button(
                        className="home-card green",
                        id="btn-closure",
                        children=[
                            html.Div("⏱", className="card-icon"),
                            html.H3("Closure & Deadlines"),
                            html.P("Shows projects pending closure and upcoming deadlines."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),
                    html.Button(
                        className="home-card yellow",
                        id="btn-revisions",
                        children=[
                            html.Div("🔁", className="card-icon"),
                            html.H3("Project Revisions"),
                            html.P("Highlights time extensions, cost changes, and duration updates."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),
                    html.Button(
                        className="home-card blue",
                        id="btn-client",
                        children=[
                            html.Div("🏢", className="card-icon"),
                            html.H3("Client Overview"),
                            html.P("Shows different client categories and sector participation."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),
                    html.Button(
                        className="home-card orange",
                        id="btn-map",
                        children=[
                            html.Div("🗺️", className="card-icon"),
                            html.H3("Map Visualization"),
                            html.P("State-wise project distribution across India."),
                            html.Div("View →", className="card-cta")
                        ]
                    ),
                ]
            )
        ]
    )

def overview_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[
        html.Button("🔄 Refresh Data", id="refresh-btn-overview", style={"marginRight": "10px"}),
        html.Button("⬅ Back", id="back-home-1"),
        html.Div(id="refresh-status-overview", style={"color": "green", "marginTop": "10px"}),
        section_header(
             "Project Overview",
             "Provides a comprehensive view of project initiation patterns, yearly trends, and overall progress."
            ),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Projects Started per Year"),
                html.P("Number of new projects started in each financial year."),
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
                html.P("Current status of all projects."),
                dcc.Graph(id="project-status-graph", style=graph_style())
            ])
        ]),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Cumulative Project Status"),
                html.P("Total number of closed, ongoing, and pending projects over the years."),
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

def financial_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[
        html.Button("🔄 Refresh Data", id="refresh-btn-financial", style={"marginRight": "10px"}),
        html.Button("⬅ Back", id="back-home-2"),
        html.Div(id="refresh-status-financial", style={"color": "green", "marginTop": "10px"}),
        section_header(
          "Financial Summary",
           "Detailed analysis of funds received, average project costs, and yearly financial trends."
        ),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Total Amount Received per Year"),
                html.P("Year-wise total funding received."),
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
                html.P("Average funding received per project each year."),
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
            ]),
            

            html.Div(style=card_style(), children=[
                html.H4("Laboratory Share Generated"),
                html.P("Year-wise laboratory share generated from projects."),
                dcc.RadioItems(
                    id="lab-share-year-type",
                    options=[
                        {"label": "FY", "value": "FY"},
                        {"label": "CY", "value": "CY"}
                    ],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="lab-share-graph", style=graph_style())
            ]),

            html.Div(style=card_style(), children=[
                html.H4("Project Fee Generated"),
                html.P("Year-wise project fee generated."),
                dcc.RadioItems(
                    id="project-fee-year-type",
                    options=[
                        {"label": "FY", "value": "FY"},
                        {"label": "CY", "value": "CY"}
                    ],
                    value="FY",
                    inline=True
                ),
                dcc.Graph(id="project-fee-graph", style=graph_style())
            ])

            

        ])
    ])

        


def closure_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[
        html.Button("🔄 Refresh Data", id="refresh-btn-closure", style={"marginRight": "10px"}),
        html.Button("⬅ Back", id="back-home-3"),
        html.Div(id="refresh-status-closure", style={"color": "green", "marginTop": "10px"}),
        section_header(
            "Closure & Deadlines",
            "Highlights projects pending closure and upcoming deadlines."
        ),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Closure Delay"),
                html.P("Days projects pending for closure are overdue."),
                dcc.Graph(id="delay-days-graph", style=graph_style())
            ]),
            html.Div(style=card_style(), children=[
                html.H4("Upcoming Deadlines (Next 3 Months)"),
                html.P("Remaining days until project end dates."),
                dcc.Graph(id="upcoming-deadlines-graph", style=graph_style())
            ])
        ])
    ])

def revisions_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[
        html.Button("🔄 Refresh Data", id="refresh-btn-revisions", style={"marginRight": "10px"}),
        html.Button("⬅ Back", id="back-home-4"),
        html.Div(id="refresh-status-revisions", style={"color": "green", "marginTop": "10px"}),
        section_header(
            "Project Revisions",
            "Analyzes project revisions including time extensions and cost escalations."
        ),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Project-wise Extension Count"),
                html.P("Number of time extensions per project."),
                dcc.Graph(id="extension-count-graph", style=graph_style())
            ]),
            html.Div(style=card_style(), children=[
                html.H4("Project Cost Revision Timeline"),
                html.P("Changes in project cost over time."),
                dcc.Graph(id="project-cost-timeline-graph", style=graph_style())
            ])
        ]),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Cost Increase vs Duration Increase"),
                html.P("Comparison of cost increases with duration extensions."),
                dcc.Graph(id="cost-vs-duration-graph", style=graph_style())
            ])
        ])
    ])

def client_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[
        html.Button("🔄 Refresh Data", id="refresh-btn-client", style={"marginRight": "10px"}),
        html.Button("⬅ Back", id="back-home-5"),
        html.Div(id="refresh-status-client", style={"color": "green", "marginTop": "10px"}),
        section_header(
            "Client Overview",
            "Insights into client categories and sector-wise participation."
        ),
        html.Div(style=page_grid(), children=[
            html.Div(style=card_style(), children=[
                html.H4("Client Category Breakdown"),
                html.P("Distribution of projects across client categories."),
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

def map_layout():
    return html.Div(style={"width": "95%", "margin": "auto"}, children=[
        html.Button("🔄 Refresh Data", id="refresh-btn-map", style={"marginRight": "10px"}),
        html.Button("⬅ Back", id="back-home-map"),
        html.Div(id="refresh-status-map", style={"color": "green", "marginTop": "10px"}),
        section_header(
            "Project Distribution Across Indian States",
            "Interactive map showing state-wise distribution of projects. Hover over states to see project details."
        ),
        html.Div(style=card_style(), children=[
            dcc.Graph(id="india-map-graph", style={"height": "600px"})
        ])
    ])

app.layout = html.Div(
    style={
        "minHeight": "100vh",
        "backgroundImage": "url('/assets/texture.png')",
        "backgroundRepeat": "repeat",
        "padding": "30px"
    },
    children=[
        dcc.Store(id="current-view", data="HOME"),
        dcc.Store(id="refresh-trigger", data=0),
        html.Div(id="section-home", children=home_layout()),
        html.Div(id="section-overview", style={"display": "none"}, children=overview_layout()),
        html.Div(id="section-financial", style={"display": "none"}, children=financial_layout()),
        html.Div(id="section-closure", style={"display": "none"}, children=closure_layout()),
        html.Div(id="section-revisions", style={"display": "none"}, children=revisions_layout()),
        html.Div(id="section-client", style={"display": "none"}, children=client_layout()),
        html.Div(id="section-map", style={"display": "none"}, children=map_layout()),
    ]
)

@app.callback(
    Output("refresh-trigger", "data"),
    Output("refresh-status-overview", "children"),
    Output("refresh-status-financial", "children"),
    Output("refresh-status-closure", "children"),
    Output("refresh-status-revisions", "children"),
    Output("refresh-status-client", "children"),
    Output("refresh-status-map", "children"),
    Input("refresh-btn-overview", "n_clicks"),
    Input("refresh-btn-financial", "n_clicks"),
    Input("refresh-btn-closure", "n_clicks"),
    Input("refresh-btn-revisions", "n_clicks"),
    Input("refresh-btn-client", "n_clicks"),
    Input("refresh-btn-map", "n_clicks"),
    State("refresh-trigger", "data"),
    prevent_initial_call=True
)
def refresh_data(*args):
    load_all_data()
    new_trigger = args[-1] + 1
    msg = "✓ Data refreshed successfully!"
    return new_trigger, msg, msg, msg, msg, msg, msg

@app.callback(
    Output("section-home", "style"),
    Output("section-overview", "style"),
    Output("section-financial", "style"),
    Output("section-closure", "style"),
    Output("section-revisions", "style"),
    Output("section-client", "style"),
    Output("section-map", "style"),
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
        visible if view == "MAP" else hidden,
    )

@app.callback(
    Output("current-view", "data"),
    Input("btn-overview", "n_clicks"),
    Input("btn-financial", "n_clicks"),
    Input("btn-closure", "n_clicks"),
    Input("btn-revisions", "n_clicks"),
    Input("btn-client", "n_clicks"),
    Input("btn-map", "n_clicks"),
    Input("back-home-1", "n_clicks"),
    Input("back-home-2", "n_clicks"),
    Input("back-home-3", "n_clicks"),
    Input("back-home-4", "n_clicks"),
    Input("back-home-5", "n_clicks"),
    Input("back-home-map", "n_clicks"),
    prevent_initial_call=True
)
def switch_view(*_):
    trigger = ctx.triggered_id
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
    if trigger == "btn-map":
        return "MAP"
    return "HOME"

@app.callback(
    Output("projects-year-graph", "figure"),
    Input("year-type-toggle", "value"),
    Input("refresh-trigger", "data")
)
def update_projects_year_graph(year_type, _):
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

@app.callback(
    Output("amount-year-graph", "figure"),
    Input("amount-year-radio", "value"),
    Input("refresh-trigger", "data")
)
def update_amount_year_graph(year_type, _):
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

@app.callback(
    Output("amount-project-ratio-graph", "figure"),
    Input("ratio-year-radio", "value"),
    Input("refresh-trigger", "data")
)
def update_amount_project_ratio(year_type, _):
    temp_amt = amt_df.copy()
    if year_type == "CY":
        temp_amt["year_group"] = temp_amt["date"].dt.year.astype(str)
        title = "Average Amount per Project (Calendar Year, ₹ Lakhs)"
    else:
        temp_amt["year_group"] = temp_amt["date"].apply(get_financial_year)
        title = "Average Amount per Project (Financial Year, ₹ Lakhs)"
    amt_summary = temp_amt.groupby("year_group")["amount_received"].sum()
    temp_proj = df.copy()
    if year_type == "CY":
        temp_proj["year_group"] = temp_proj["start_date"].dt.year.astype(str)
    else:
        temp_proj["year_group"] = temp_proj["start_date"].apply(get_financial_year)
    proj_count = temp_proj.groupby("year_group")["project_no"].nunique()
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

@app.callback(
    Output("project-status-graph", "figure"),
    Input("project-status-graph", "figure"),
    Input("refresh-trigger", "data")
)
def update_project_status(*_):
    base_df = df[["project_no", "closure_date"]].drop_duplicates().copy()
    base_df["closure_date"] = pd.to_datetime(base_df["closure_date"], errors="coerce", dayfirst=True)
    latest_end = (
        end_df
        .sort_values("revision_index")
        .groupby("project_no", as_index=False)
        .last()[["project_no", "end_date"]]
        .rename(columns={"end_date": "latest_end_date"})
    )
    base_df = base_df.merge(latest_end, on="project_no", how="left")
    today = pd.Timestamp.today().normalize()
    def derive_status(row):
        if pd.notna(row["closure_date"]):
            return "Closed"
        if pd.isna(row["latest_end_date"]):
            return "Ongoing"
        if row["latest_end_date"] >= today:
            return "Ongoing"
        return "Pending for Closure"
    base_df["derived_status"] = base_df.apply(derive_status, axis=1)
    status_count = (
        base_df["derived_status"]
        .value_counts()
        .rename_axis("status")
        .reset_index(name="count")
    )
    if status_count.empty:
        return px.bar(title="No Project Status Data Available")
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

@app.callback(
    Output("cumulative-status-graph", "figure"),
    Input("status-year-radio", "value"),
    Input("refresh-trigger", "data")
)
def update_cumulative_status_graph(year_mode, _):
    status_df = build_cumulative_status_df(
        project_df=df,
        end_df=end_df,
        mode=year_mode
    ).copy()
    status_df = status_df.rename(columns={"Completed": "Closed"})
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

@app.callback(
    Output("delay-days-graph", "figure"),
    Input("delay-days-graph", "id"),
    Input("refresh-trigger", "data")
)
def update_delay_days_graph(*_):
    pending_df = get_pending_projects_with_delay(df, end_df)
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
    Output("extension-count-graph", "figure"),
    Input("extension-count-graph", "id"),
    Input("refresh-trigger", "data")
)
def update_extension_count_graph(*_):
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
    ext_df = ext_df[ext_df["extensions_count"] > 0]
    if ext_df.empty:
        return px.bar(title="No Projects with Extensions")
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

@app.callback(
    Output("client-subtype-graph", "figure"),
    Input("client-type-radio-8b", "value"),
    Input("client-view-mode", "value"),
    Input("refresh-trigger", "data")
)
def update_client_category_yearwise(client_type, view_mode, _):
    temp_df = df.copy()
    temp_df = temp_df[
        (temp_df["client_type"] == client_type) &
        (temp_df["client_subtype"].notna()) &
        (temp_df["client_subtype"] != "")
    ]
    if temp_df.empty:
        return px.bar(title="No data available")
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
    else:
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

@app.callback(
    Output("upcoming-deadlines-graph", "figure"),
    Input("upcoming-deadlines-graph", "id"),
    Input("refresh-trigger", "data")
)
def update_upcoming_deadlines_graph(*_):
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
    if alert_df.empty:
        return px.bar(title="No Projects Approaching Deadline in Next 3 Months")
    alert_df["days_remaining"] = (alert_df["latest_end_date"] - today).dt.days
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
        yaxis=dict(autorange="reversed"),
        height=380,
        bargap=0.8,
        margin=dict(l=80, r=40, t=60, b=50)
    )
    fig.update_traces(
        hovertemplate=(
            "Project: %{y}<br>"
            "Days Remaining: %{x}<br>"
            "End Date: %{customdata[0]}<extra></extra>"
        ),
        customdata=alert_df[["latest_end_date"]].values
    )
    return fig

@app.callback(
    Output("project-cost-timeline-graph", "figure"),
    Input("project-cost-timeline-graph", "id"),
    Input("refresh-trigger", "data")
)
def update_project_cost_timeline(*_):
    cost_df = pd.read_csv(OUTPUT_DIR / "total_project_cost_history.csv")
    if cost_df.empty:
        return px.bar(title="No Project Cost Revisions Found")
    cost_df["revision_date"] = pd.to_datetime(cost_df["revision_date"], errors="coerce")
    revision_counts = cost_df.groupby("project_no").size()
    revised_projects = revision_counts[revision_counts > 1].index
    cost_df = cost_df[cost_df["project_no"].isin(revised_projects)]
    if cost_df.empty:
        return px.bar(title="No Projects with Cost Revisions")
    project_start_df = (
        df[["project_no", "start_date"]]
        .drop_duplicates("project_no")
    )
    project_start_df["start_date"] = pd.to_datetime(project_start_df["start_date"], errors="coerce")
    cost_df = cost_df.merge(project_start_df, on="project_no", how="left")
    cost_df = cost_df.merge(latest_end_date_df, on="project_no", how="left")
    fig = px.line(
        title="Project Cost Revision Timeline",
        labels={
            "revision_date": "Revision Date",
            "cost_lakhs": "Total Project Cost (₹ Lakhs)"
        }
    )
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

@app.callback(
    Output("cost-vs-duration-graph", "figure"),
    Input("cost-vs-duration-graph", "id"),
    Input("refresh-trigger", "data")
)
def update_cost_vs_duration_scatter(*_):
    df_raw = pd.read_csv(OUTPUT_DIR / "cost_vs_duration_increase.csv")
    grouped = (
        df_raw
        .groupby(["cost_increase_count", "duration_increase_count"])["project_no"]
        .apply(list)
        .reset_index()
    )
    grouped["cluster_size"] = grouped["project_no"].apply(len)
    grouped["hover_text"] = grouped["project_no"].apply(lambda lst: "<br>".join(lst))
    fig = px.scatter(
        grouped,
        x="cost_increase_count",
        y="duration_increase_count",
        size="cluster_size",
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

#lab share callback

@app.callback(
    Output("lab-share-graph", "figure"),
    Input("lab-share-year-type", "value"),
    Input("refresh-trigger", "data")
)
def update_lab_share_graph(year_type, _):

    path = OUTPUT_DIR / "lab_share_history.csv"
    if not path.exists():
        return px.bar(title="Laboratory Share Data Not Available")

    temp_df = pd.read_csv(path)
    temp_df["date"] = pd.to_datetime(temp_df["date"], errors="coerce")
    temp_df = temp_df.dropna(subset=["date", "lab_share"])

    if year_type == "CY":
        temp_df["year"] = temp_df["date"].dt.year.astype(str)
        title = "Laboratory Share Generated (Calendar Year)"
        x_label = "Calendar Year"
    else:
        temp_df["year"] = temp_df["date"].apply(get_financial_year)
        title = "Laboratory Share Generated (Financial Year)"
        x_label = "Financial Year"

    summary = (
        temp_df
        .groupby("year")["lab_share"]
        .sum()
        .reset_index()
        .sort_values("year")
    )

    summary["amount_lakhs"] = summary["lab_share"] / 1_00_000

    fig = px.bar(
        summary,
        x="year",
        y="amount_lakhs",
        title=title,
        labels={
            "year": x_label,
            "amount_lakhs": "Amount (₹ Lakhs)"
        }
    )

    fig.update_layout(template="plotly_white", yaxis=dict(dtick=5))
    return fig


#project share callback
@app.callback(
    Output("project-fee-graph", "figure"),
    Input("project-fee-year-type", "value"),
    Input("refresh-trigger", "data")
)
def update_project_fee_graph(year_type, _):

    path = OUTPUT_DIR / "project_fee_history.csv"
    if not path.exists():
        return px.bar(title="Project Fee Data Not Available")

    temp_df = pd.read_csv(path)
    temp_df["date"] = pd.to_datetime(temp_df["date"], errors="coerce")
    temp_df = temp_df.dropna(subset=["date", "project_fee"])

    if year_type == "CY":
        temp_df["year"] = temp_df["date"].dt.year.astype(str)
        title = "Project Fee Generated (Calendar Year)"
        x_label = "Calendar Year"
    else:
        temp_df["year"] = temp_df["date"].apply(get_financial_year)
        title = "Project Fee Generated (Financial Year)"
        x_label = "Financial Year"

    summary = (
        temp_df
        .groupby("year")["project_fee"]
        .sum()
        .reset_index()
        .sort_values("year")
    )

    summary["amount_lakhs"] = summary["project_fee"] / 1_00_000

    fig = px.bar(
        summary,
        x="year",
        y="amount_lakhs",
        title=title,
        labels={
            "year": x_label,
            "amount_lakhs": "Amount (₹ Lakhs)"
        }
    )

    fig.update_layout(template="plotly_white", yaxis=dict(dtick=5))
    return fig



# @app.callback
#     Output("india-map-graph", "figure"),
#     Input("india-map-graph", "id"),
#     Input("refresh-trigger", "data")
# )
# def update_india_map(*_):
#     try:
#         with open("india_states.geojson", "r", encoding="utf-8") as f:
#             india_geojson = json.load(f)
        
#         all_states = pd.DataFrame({
#             "State": [f["properties"]["NAME_1"] for f in india_geojson["features"]]
#         })

#         clean_df = df[["project_no", "state", "client_type"]].copy()
#         clean_df["state"] = clean_df["state"].astype(str).str.strip()
#         clean_df["client_type"] = clean_df["client_type"].astype(str).str.strip()
#         clean_df = clean_df[
#             (clean_df["state"].notna()) &
#             (clean_df["state"].str.lower() != "nan") &
#             (clean_df["state"] != "")
#         ]

#         counts = (
#             clean_df.groupby("state")
#             .size()
#             .reset_index(name="total_projects")
#         )
#         counts.columns = ["State", "total_projects"]

#         map_df = all_states.merge(counts, on="State", how="left")
#         map_df["total_projects"] = map_df["total_projects"].fillna(0)

#         project_list = (
#             clean_df.groupby("state")
#             .apply(
#                 lambda x: "Projects:<br>" + "<br>".join(
#                     f"{row.project_no} ({row.client_type})"
#                     for _, row in x.iterrows()
#                 )
#             )
#             .reset_index(name="project_details")
#         )
#         project_list.columns = ["State", "project_details"]
#         map_df = map_df.merge(project_list, on="State", how="left")
#         map_df["project_details"] = map_df["project_details"].fillna("Projects: None")

#         fig = px.choropleth(
#             map_df,
#             geojson=india_geojson,
#             featureidkey="properties.NAME_1",
#             locations="State",
#             color="total_projects",
#             color_continuous_scale="Blues",
#             title="Projects – State-wise Distribution",
#             hover_data={
#                 "State": True,
#                 "total_projects": True,
#                 "project_details": True
#             }
#         )

#         fig.update_geos(scope="asia", visible=False)
#         fig.update_layout(margin=dict(l=0, r=0, t=50, b=0))

#         return fig

#     except FileNotFoundError:
#         fig = px.scatter(title="Map Data Not Available")
#         fig.update_layout(
#             annotations=[
#                 dict(
#                     text="Please ensure 'india_states.geojson' file is present in the project directory",
#                     xref="paper",
#                     yref="paper",
#                     x=0.5,
#                     y=0.5,
#                     showarrow=False,
#                     font=dict(size=14)
#                 )
#             ]
#         )
#         return fig

@app.callback(
    Output("india-map-graph", "figure"),
    Input("india-map-graph", "id"),
    Input("refresh-trigger", "data")
)
def update_india_map(*_):

    with open("india_states.geojson", "r", encoding="utf-8") as f:
        india_geojson = json.load(f)

    # All states from GeoJSON
    all_states = pd.DataFrame({
        "State": [f["properties"]["st_nm"] for f in india_geojson["features"]]
    })

    # Clean project data
    clean_df = df[["project_no", "state", "client_type"]].copy()
    clean_df["state"] = clean_df["state"].astype(str).str.strip()
    clean_df["client_type"] = clean_df["client_type"].astype(str).str.strip()

    clean_df = clean_df[
        clean_df["state"].notna() &
        (clean_df["state"].str.lower() != "nan") &
        (clean_df["state"] != "")
    ]

    # Count projects
    counts = (
        clean_df.groupby("state")
        .size()
        .reset_index(name="total_projects")
        .rename(columns={"state": "State"})
    )

    map_df = all_states.merge(counts, on="State", how="left")
    map_df["total_projects"] = map_df["total_projects"].fillna(0)

    # 🔥 Project-wise hover details
    project_details = (
        clean_df
        .groupby("state")
        .apply(
            lambda x: "<br>".join(
                f"• {row.project_no} ({row.client_type})"
                for _, row in x.iterrows()
            )
        )
        .reset_index(name="project_details")
    )
    project_details.columns = ["State", "project_details"]

    map_df = map_df.merge(project_details, on="State", how="left")
    map_df["project_details"] = map_df["project_details"].fillna("No projects")

    # Map
    fig = px.choropleth(
        map_df,
        geojson=india_geojson,
        locations="State",
        featureidkey="properties.st_nm",
        color="total_projects",
        color_continuous_scale="Blues",
        title="Projects – State-wise Distribution"
    )

    fig.update_traces(
        hovertemplate=
            "<b>State:</b> %{location}<br>"
            "<b>Total Projects:</b> %{z}<br><br>"
            "<b>Projects:</b><br>%{customdata[0]}"
            "<extra></extra>",
        customdata=map_df[["project_details"]].values
    )

    fig.update_geos(scope="asia", visible=False)
    fig.update_layout(margin=dict(l=0, r=0, t=50, b=0))

    return fig


def open_browser():
    webbrowser.open_new("http://127.0.0.1:8050")

if __name__ == "__main__":
    Timer(1, open_browser).start()
    app.run(debug=False)
