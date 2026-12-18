"""
generate_synthetic_data.py
==========================
Generates realistic synthetic telephony platform contact center export files that exactly
mirror the real export structure used by the contact center analytics pipeline.

Output files (placed in input/):
  - login.xlsx
  - statusCode.xlsx
  - interactions.xlsx        (wrap codes)
  - timeStatus.xlsx

All files include the 6-row platform metadata header before the real data,
matching skiprows=6 in the notebook exactly.

Usage:
    python generate_synthetic_data.py
    python generate_synthetic_data.py --days 5 --date 2026-03-17
"""

import argparse
import os
import random
from datetime import datetime, timedelta, date
from pathlib import Path

import pandas as pd
import numpy as np

# ── Seed for reproducibility ─────────────────────────────────────────────────
random.seed(42)
np.random.seed(42)

# ── Synthetic agents by team ─────────────────────────────────────────────────
TEAMS = {
    "Team_Alpha":       ["Agent_A01", "Agent_A02", "Agent_A03", "Agent_A04", "Agent_A05"],
    "Team_Bravo":       ["Agent_B01", "Agent_B02", "Agent_B03", "Agent_B04"],
    "Team_Charlie":     ["Agent_C01", "Agent_C02", "Agent_C03", "Agent_C04", "Agent_C05"],
    "Team_Delta":       ["Agent_D01", "Agent_D02", "Agent_D03"],
    "Team_Echo":        ["Agent_E01", "Agent_E02", "Agent_E03", "Agent_E04"],
    "Team_Foxtrot":     ["Agent_F01", "Agent_F02", "Agent_F03"],
    "Team_Vendor": ["Agent_T01", "Agent_T02", "Agent_T03", "Agent_T04", "Agent_T05", "Agent_T06"],
}

# Flatten agent list with team lookup
AGENT_TEAM = {}
for team, agents in TEAMS.items():
    for agent in agents:
        AGENT_TEAM[agent] = team

ALL_AGENTS = list(AGENT_TEAM.keys())

# Synthetic agent IDs
AGENT_IDS = {agent: f"ag{abs(hash(agent)) % 10**18:018d}" for agent in ALL_AGENTS}

# ── Wrap code sets (mirrors Cell 3 classification logic) ─────────────────────
LIVE_CONTACT_CODES = [
    "Appt Booked - Urgent", "Appt Booked - Routine", "Appt Booked - Multiple",
    "Appt Booked - Same Day", "Appt Not Scheduled - Information Only",
    "Appt Not Scheduled - Will Call Back",
    "Appt Not Scheduled - Callback Requested",
    "Appt Not Scheduled - Chose Another Provider", "Appt Not Scheduled - Cost Concern",
    "Appt Not Scheduled - No Availability", "Appt Not Scheduled - No Longer Needed",
    "Appt Not Scheduled - Location Not Convenient",
    "Outreach - No Client on Call", "Transferred to Location",
    "Transferred to Membership Team", "Records Request",
    "Appt Rescheduled", "Appt Cancelled", "Do Not Call",
    "Appt Not Scheduled - Referred to Urgent Care",
]
VOICEMAIL_CODES = [
    "Voicemail - First Attempt", "Voicemail - Second Attempt", "Voicemail - Final Attempt",
    "No Voicemail Left", "No Voicemail Left - Text Sent", "Voicemail - Existing Client",
]
DEAD_AIR_CODES = [
    "No Response or Disconnected",
    "Wrong Number",
]
EXCLUDED_CODES = [
    "Test Call",
    "Booked Online",
]

INBOUND_QUEUES = [
    "Inbound Main",
    "East Region Callback",
    "West Region Callback",
    "Central Region Callback",
]
OUTBOUND_QUEUES = [
    "Outbound Overflow",
    "Outbound Callback",
    "Outbound Priority",
]

STATUS_CODES = ["Available", "Break", "Lunch", "Meeting", "Training", "Offline", "Wrap", "Away"]
STATUS_CODE_LISTS = ["Available", "On Break", "Lunch Break", "Team Meeting", "Training Session", "Working Offline", "Post-Call Wrap", "Away"]

# ── Helper: platform metadata header (6 rows) ───────────────────────────────────
def make_platform_header(report_name: str, start_date: str, end_date: str) -> list:
    """Returns 6 rows of platform-style metadata prepended before the real data."""
    return [
        [f"Report: {report_name}", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        [f"Period: {start_date} - {end_date}", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["Granularity: 15 Minutes", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        [f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["Timezone: America/Los_Angeles", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ]

def write_with_header(df: pd.DataFrame, path: Path, report_name: str, start_date: str, end_date: str):
    """Write DataFrame to Excel with 6-row platform metadata header."""
    header_rows = make_platform_header(report_name, start_date, end_date)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        # Write header rows manually
        header_df = pd.DataFrame(header_rows)
        header_df.to_excel(writer, index=False, header=False, startrow=0)
        # Write real data starting at row 7 (0-indexed row 6)
        df.to_excel(writer, index=False, header=True, startrow=6)
    print(f"  ✅ Written: {path.name}  ({len(df):,} rows)")

# ── LOGIN file ────────────────────────────────────────────────────────────────
def generate_login(report_date: date, absent_agents: set) -> pd.DataFrame:
    rows = []
    for agent in ALL_AGENTS:
        # ~90% of agents work any given day
        if agent in absent_agents:
            continue
        login_hour = random.randint(7, 9)
        login_minute = random.randint(0, 59)
        login_time = datetime(report_date.year, report_date.month, report_date.day,
                              login_hour, login_minute)
        logged_in_hours = round(random.uniform(6.5, 9.5), 2)
        logout_time = login_time + timedelta(hours=logged_in_hours)
        rows.append({
            "Date": report_date.strftime("%Y-%m-%d"),
            "Agent": agent,
            "Agent ID": AGENT_IDS[agent],
            "Login Time": login_time.strftime("%H:%M:%S"),
            "Logout Time": logout_time.strftime("%H:%M:%S"),
            "Logged In Time": str(timedelta(hours=logged_in_hours)).split(".")[0],
        })
    return pd.DataFrame(rows)

# ── STATUS CODE file ──────────────────────────────────────────────────────────
def generate_status_codes(report_date: date, absent_agents: set) -> pd.DataFrame:
    rows = []
    for agent in ALL_AGENTS:
        if agent in absent_agents:
            continue
        team = AGENT_TEAM[agent]
        for i, (code, code_list) in enumerate(zip(STATUS_CODES, STATUS_CODE_LISTS)):
            count = random.randint(1, 8)
            duration_minutes = random.uniform(5, 45)
            start_dt = datetime(report_date.year, report_date.month, report_date.day,
                                   random.randint(7, 16), random.randint(0, 59))
            end_dt   = start_dt + timedelta(minutes=duration_minutes)
            rows.append({
                "Group": team,
                "Agent": agent,
                "Agent ID": AGENT_IDS[agent],
                "Status": "Active",
                "Status Code Item": code,
                "Status Code List": code_list,
                "Initiated By": random.choice(["Agent", "System"]),
                "Count": count,
                "Time": str(timedelta(minutes=duration_minutes)).split(".")[0],
                "Time_": round(duration_minutes * 60),
                "Logged In Time": str(timedelta(hours=random.uniform(6.5, 9.5))).split(".")[0],
                "Start Time": start_dt.strftime("%Y-%m-%d %H:%M:%S"),
                "End Time": end_dt.strftime("%Y-%m-%d %H:%M:%S"),
            })
    return pd.DataFrame(rows)

# ── WRAP CODES / INTERACTIONS file ────────────────────────────────────────────
def generate_interactions(report_date: date, absent_agents: set) -> pd.DataFrame:
    rows = []
    for agent in ALL_AGENTS:
        if agent in absent_agents:
            continue
        team = AGENT_TEAM[agent]

        # Generate IB calls
        ib_count = random.randint(15, 45)
        for _ in range(ib_count):
            wrap_code = random.choices(
                LIVE_CONTACT_CODES + VOICEMAIL_CODES + DEAD_AIR_CODES,
                weights=[0.55] * len(LIVE_CONTACT_CODES) +
                         [0.25] * len(VOICEMAIL_CODES) +
                         [0.20] * len(DEAD_AIR_CODES),
                k=1
            )[0]
            if wrap_code in LIVE_CONTACT_CODES:
                call_type = "made_contact"
            elif wrap_code in VOICEMAIL_CODES:
                call_type = "left_voicemail"
            else:
                call_type = "dead_air"
            # Right-skewed duration: most calls short, few long (realistic)
            duration = timedelta(seconds=min(7200, max(30,
                int(np.random.lognormal(mean=5.5, sigma=0.8)))))
            call_start = datetime(report_date.year, report_date.month, report_date.day,
                                    random.randint(7, 17), random.randint(0, 59))
            rows.append({
                "Agent": agent,
                "Agent ID": AGENT_IDS[agent],
                "Media": "Phone",
                "Channel": str(random.randint(10000000000, 19999999999)),
                "Queue": random.choice(INBOUND_QUEUES),
                "Queue ID": str(random.randint(100, 299)),
                "Wrap Up Code Item": wrap_code,
                "Wrap Up Code List": "Inbound Main",
                "Group": team,
                "Count": 1,
                "Time": str(duration).split(".")[0],
                "Call Type": call_type,
                "Direction": "inbound",
                "Exclude From Metrics": False,
                "Start Time": call_start.strftime("%Y-%m-%d %H:%M:%S"),
                "End Time": (call_start + duration).strftime("%Y-%m-%d %H:%M:%S"),
            })

        # Generate OB calls
        ob_count = random.randint(20, 60)
        for _ in range(ob_count):
            wrap_code = random.choices(
                LIVE_CONTACT_CODES + VOICEMAIL_CODES + DEAD_AIR_CODES,
                weights=[0.30] * len(LIVE_CONTACT_CODES) +
                         [0.38] * len(VOICEMAIL_CODES) +
                         [0.32] * len(DEAD_AIR_CODES),
                k=1
            )[0]
            excluded = False
            if wrap_code in LIVE_CONTACT_CODES:
                call_type = "made_contact"
            elif wrap_code in VOICEMAIL_CODES:
                call_type = "left_voicemail"
            else:
                call_type = "dead_air"
            # Right-skewed duration: most calls short, few long (realistic)
            duration = timedelta(seconds=min(7200, max(20,
                int(np.random.lognormal(mean=5.0, sigma=0.9)))))
            ob_start = datetime(report_date.year, report_date.month, report_date.day,
                                   random.randint(7, 17), random.randint(0, 59))
            rows.append({
                "Agent": agent,
                "Agent ID": AGENT_IDS[agent],
                "Media": "Phone",
                "Channel": float("nan"),
                "Queue": random.choice(OUTBOUND_QUEUES),
                "Queue ID": str(random.randint(100, 299)),
                "Wrap Up Code Item": wrap_code,
                "Wrap Up Code List": "Outbound Calls",
                "Group": team,
                "Count": 1,
                "Time": str(duration).split(".")[0],
                "Call Type": call_type,
                "Direction": "outbound",
                "Exclude From Metrics": excluded,
                "Start Time": ob_start.strftime("%Y-%m-%d %H:%M:%S"),
                "End Time": (ob_start + duration).strftime("%Y-%m-%d %H:%M:%S"),
            })

    return pd.DataFrame(rows)

# ── TIME ON STATUS file ───────────────────────────────────────────────────────
def generate_time_on_status(report_date: date, absent_agents: set) -> pd.DataFrame:
    rows = []
    for agent in ALL_AGENTS:
        if agent in absent_agents:
            continue
        team = AGENT_TEAM[agent]
        logged_in = random.uniform(6.5, 9.5)
        handling = random.uniform(3.0, 5.5)
        wrap_up = random.uniform(0.5, 1.5)
        on_break = random.uniform(0.5, 1.0)
        offline = random.uniform(0.2, 0.8)
        busy = random.uniform(0.1, 0.5)
        available = logged_in - handling - wrap_up - on_break - offline - busy
        offering = random.uniform(0.1, 0.4)

        def td(hours):
            return str(timedelta(hours=max(hours, 0))).split(".")[0]
        def secs(hours):
            return int(max(hours, 0) * 3600)

        tos_start = datetime(report_date.year, report_date.month, report_date.day,
                              random.randint(7, 9), random.randint(0, 59))
        rows.append({
            "Group": team,
            "Agent": agent,
            "Agent ID": AGENT_IDS[agent],
            "Date": report_date.strftime("%Y-%m-%d"),
            "Start Time": tos_start.strftime("%Y-%m-%d %H:%M:%S"),
            "Available Time": td(available),
            "Available Time_": secs(available),
            "Handling Time": td(handling),
            "Handling Time_": secs(handling),
            "Wrap Up Time": td(wrap_up),
            "Wrap Up Time_": secs(wrap_up),
            "Working Offline Time": td(offline),
            "Working Offline Time_": secs(offline),
            "On Break Time": td(on_break),
            "On Break Time_": secs(on_break),
            "Busy Time": td(busy),
            "Busy Time_": secs(busy),
            "Logged In Time": td(logged_in),
            "Offering Time": td(offering),
            "Offering Time_": secs(offering),
        })
    return pd.DataFrame(rows)


# ── LEADS DAILY file ──────────────────────────────────────────────────────────
def generate_leads_daily(report_date: date, df_interactions: pd.DataFrame, absent_agents: set) -> pd.DataFrame:
    """
    Generates a leads daily report mirroring the Agent Interactions - Leads Daily format.
    Pre-aggregated 15-min buckets with Presented/Accepted/Rejected/Abandoned per agent.
    Vendor team agents (Team_Vendor) are included so the notebook can filter them.
    """
    rows = []
    for agent in ALL_AGENTS:
        if agent in absent_agents:
            continue
        team = AGENT_TEAM[agent]
        # Count OB calls for this agent from interactions
        agent_ob = df_interactions[
            (df_interactions['Agent'] == agent) &
            (df_interactions['Direction'] == 'outbound')
        ]
        if len(agent_ob) == 0:
            continue
        accepted  = len(agent_ob[agent_ob['Exclude From Metrics'] == False])
        rejected  = random.randint(0, max(1, int(accepted * 0.05)))
        abandoned = random.randint(0, max(1, int(accepted * 0.03)))
        presented = accepted + rejected + abandoned

        # Write as 15-min bucket rows (simplify to one row per agent per day)
        start_dt = datetime(report_date.year, report_date.month, report_date.day, 7, 0)
        end_dt   = datetime(report_date.year, report_date.month, report_date.day, 17, 0)
        rows.append({
            "Agent": agent,
            "Agent ID": AGENT_IDS[agent],
            "Group": team,
            "Start Time": start_dt.strftime("%Y-%m-%d %H:%M:%S"),
            "End Time":   end_dt.strftime("%Y-%m-%d %H:%M:%S"),
            "Presented":  presented,
            "Accepted":   accepted,
            "Rejected":   rejected,
            "Abandoned":  abandoned,
        })

    # Add a grand total row (agent_id = NaN) as the notebook expects
    rows.append({
        "Agent": "Grand Total",
        "Agent ID": float("nan"),
        "Group": "",
        "Start Time": datetime(report_date.year, report_date.month, report_date.day, 7, 0).strftime("%Y-%m-%d %H:%M:%S"),
        "End Time":   datetime(report_date.year, report_date.month, report_date.day, 17, 0).strftime("%Y-%m-%d %H:%M:%S"),
        "Presented":  sum(r["Presented"] for r in rows),
        "Accepted":   sum(r["Accepted"]  for r in rows),
        "Rejected":   sum(r["Rejected"]  for r in rows),
        "Abandoned":  sum(r["Abandoned"] for r in rows),
    })
    return pd.DataFrame(rows)


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="Generate synthetic telephony platform contact center data")
    parser.add_argument("--days", type=int, default=1, help="Number of days to generate (default: 1)")
    parser.add_argument("--date", type=str, default=None, help="Start date YYYY-MM-DD (default: today)")
    args = parser.parse_args()

    start_date = date.fromisoformat(args.date) if args.date else date.today()

    # Build folder structure mirroring production
    base = Path("input")
    base.mkdir(parents=True, exist_ok=True)
    Path("staging/archive").mkdir(parents=True, exist_ok=True)
    Path("output").mkdir(parents=True, exist_ok=True)
    Path("staging").mkdir(parents=True, exist_ok=True)

    # If single day, write standard filenames the notebook expects
    # If multiple days, write dated copies into archive + one current set
    for day_offset in range(args.days):
        report_date = start_date + timedelta(days=day_offset)
        date_str = report_date.strftime("%Y-%m-%d")
        is_latest = (day_offset == args.days - 1)

        print(f"\n📅 Generating data for {date_str}...")

        # ── Generate shared absence set — same agents absent across all files
        absent_agents = {a for a in ALL_AGENTS if random.random() < 0.10}
        print(f'  Absent agents ({len(absent_agents)}): {sorted(absent_agents)}')

        df_login   = generate_login(report_date, absent_agents)
        df_status  = generate_status_codes(report_date, absent_agents)
        df_wrap    = generate_interactions(report_date, absent_agents)
        df_tos     = generate_time_on_status(report_date, absent_agents)
        df_leads   = generate_leads_daily(report_date, df_wrap, absent_agents)

        if args.days > 1 and not is_latest:
            # Write dated archive copies
            out_dir = base / "archive"
            suffix = f"_{date_str}"
        else:
            # Write standard names the notebook reads
            out_dir = base
            suffix = ""

        write_with_header(df_login,  out_dir / f"login{suffix}.xlsx",        "Login Times",        date_str, date_str)
        write_with_header(df_status, out_dir / f"statusCode{suffix}.xlsx",   "Status by Code",     date_str, date_str)
        write_with_header(df_wrap,   out_dir / f"interactions{suffix}.xlsx", "Wrap Code Summary",  date_str, date_str)
        write_with_header(df_tos,    out_dir / f"timeStatus{suffix}.xlsx",   "Time on Status",     date_str, date_str)
        write_with_header(df_leads,  out_dir / f"leads_daily{suffix}.xlsx",  "Leads Daily",        date_str, date_str)

    print(f"\n✅ Done. Folder structure:")
    for p in sorted(Path(".").glob("input/*")):
        indent = "  " * (len(p.parts) - 1)
        print(f"{indent}{'📁' if p.is_dir() else '📄'} {p.name}")

if __name__ == "__main__":
    main()
