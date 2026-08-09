
from __future__ import annotations

import io
import tempfile
import sqlite3
import json
import requests
import msal
from datetime import datetime, date
from pathlib import Path

import pandas as pd
import streamlit as st

import amazon_engine
import flipkart_engine

st.set_page_config(
    page_title="Amazon & Flipkart Reconciliation",
    page_icon="📊",
    layout="wide",
)

AMAZON_REQUIRED_SHEETS = {
    "Orders", "Reverse", "Payments", "Sales", "Replacement_Map", "Reimbursement"
}
FLIPKART_LOGICAL = {
    "ERP Sales Register": ("ERP Sales Register", "ERP"),
    "Flipkart Payments": ("Flipkart Payments", "Payments"),
    "Flipkart Returns": ("Flipkart Returns", "Returns"),
    "Flipkart All Orders": ("Flipkart All Orders", "All Orders"),
    "Flipkart Sales Report": ("Flipkart Sales Report", "Sales Report"),
}

def normalize_text(value: object) -> str:
    return flipkart_engine.normalize_text(value)

def detect_marketplace(file_path: Path) -> tuple[str | None, str]:
    with pd.ExcelFile(file_path) as xl:
        sheets = xl.sheet_names
    sheet_set = set(sheets)

    if AMAZON_REQUIRED_SHEETS.issubset(sheet_set):
        return "Amazon", "Detected from Amazon workbook sheet structure."

    resolved = []
    for logical, aliases in FLIPKART_LOGICAL.items():
        found = flipkart_engine.find_sheet_name(sheets, aliases)
        resolved.append(bool(found))
    if all(resolved):
        return "Flipkart", "Detected from Flipkart workbook sheet structure."

    return None, f"Could not auto-detect. Available sheets: {', '.join(sheets)}"

def load_result(output_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    reco = pd.read_excel(output_path, sheet_name="Reconciliation")
    try:
        summary = pd.read_excel(output_path, sheet_name="Summary")
    except Exception:
        summary = pd.DataFrame()
    return reco, summary

def to_download_bytes(path: Path) -> bytes:
    return path.read_bytes()

def universal_metrics(df: pd.DataFrame, marketplace: str):
    remarks_col = "Remarks" if "Remarks" in df.columns else None
    total = len(df)
    reconciled = 0
    pending = 0
    if remarks_col:
        s = df[remarks_col].fillna("").astype(str)
        reconciled = s.str.startswith("Reconciled", na=False).sum()
        pending = total - reconciled

    if marketplace == "Amazon":
        amount_col = "Net Sale Item Price"
        received_col = "Rece Amount"
        refund_col = None
    else:
        amount_col = "Net ERP Billing"
        received_col = "Received Amount"
        refund_col = "Refund"

    order_value = pd.to_numeric(df.get(amount_col, 0), errors="coerce").fillna(0).sum() if amount_col in df.columns else 0
    received = pd.to_numeric(df.get(received_col, 0), errors="coerce").fillna(0).sum() if received_col in df.columns else 0
    refunds = pd.to_numeric(df.get(refund_col, 0), errors="coerce").fillna(0).sum() if refund_col and refund_col in df.columns else 0

    c1,c2,c3,c4,c5 = st.columns(5)
    c1.metric("Total Orders / POs", f"{total:,}")
    c2.metric("Reconciled", f"{reconciled:,}")
    c3.metric("Pending / Review", f"{pending:,}")
    c4.metric("Net Billing", f"₹{order_value:,.0f}")
    c5.metric("Received", f"₹{received:,.0f}")
    if refund_col:
        st.caption(f"Refund total in current result: ₹{refunds:,.0f}")

def render_filters(df: pd.DataFrame, marketplace: str) -> pd.DataFrame:
    st.subheader("Reconciliation Dashboard")
    view = df.copy()

    c1,c2,c3,c4 = st.columns(4)

    remarks = sorted(view["Remarks"].dropna().astype(str).unique()) if "Remarks" in view.columns else []
    selected_remarks = c1.multiselect("Remarks / Status", remarks)

    if marketplace == "Amazon":
        id_col = "Amazon Order Id"
        branch_col = "Order Branch Code"
        extra_col = "Return Type"
    else:
        id_col = "PO Number"
        branch_col = "Branch Code"
        extra_col = "Considered Order Status" if "Considered Order Status" in view.columns else "Order Status"

    branches = sorted(view[branch_col].dropna().astype(str).unique()) if branch_col in view.columns else []
    selected_branches = c2.multiselect("Branch", branches)

    extras = sorted(view[extra_col].dropna().astype(str).unique()) if extra_col in view.columns else []
    selected_extra = c3.multiselect(extra_col, extras)

    q = c4.text_input(f"Search {id_col}")

    if selected_remarks and "Remarks" in view.columns:
        view = view[view["Remarks"].astype(str).isin(selected_remarks)]
    if selected_branches and branch_col in view.columns:
        view = view[view[branch_col].astype(str).isin(selected_branches)]
    if selected_extra and extra_col in view.columns:
        view = view[view[extra_col].astype(str).isin(selected_extra)]
    if q and id_col in view.columns:
        view = view[view[id_col].astype(str).str.contains(q, case=False, na=False)]

    return view

def render_order_detail(view: pd.DataFrame, marketplace: str):
    if view.empty:
        return
    id_col = "Amazon Order Id" if marketplace == "Amazon" else "PO Number"
    if id_col not in view.columns:
        return

    st.subheader("Clickable Order Detail")
    selected = st.selectbox(
        f"Select {id_col}",
        [""] + view[id_col].dropna().astype(str).tolist()
    )
    if not selected:
        return

    row = view[view[id_col].astype(str) == selected].iloc[0]
    st.markdown(f"### {marketplace} — {selected}")

    priority = []
    if marketplace == "Amazon":
        priority = [
            "Replacement Order Id","Shipment Date","Shipped Quantity","Repl Quantity",
            "Courier & Customer Return Qty","Return Type","Return Created Date",
            "Sale Qty","Return Qty","Net Billed Qty","Net Sale Item Price",
            "Rece Amount","Reimbursement Amount","Reason","Qty Diff","Item Price Diff","Remarks"
        ]
    else:
        priority = [
            "Order Date or Sales Report Order Date","Order Status","Considered Order Status",
            "Order Qty or Sales","Flipkart Return Qty","Net Order Qty","ERP Billed Qty","ERP CN Qty",
            "Net ERP Qty","Net ERP Billing","Received Amount","Refund","Settlement Difference",
            "Invoice No","Branch Code","Return Type","Return Status","Remarks"
        ]

    detail = pd.DataFrame(
        [{"Field": col, "Value": row[col]} for col in priority if col in row.index]
    )
    st.dataframe(detail, use_container_width=True, hide_index=True)

    if "Remarks" in row.index:
        remark = str(row["Remarks"])
        if remark.startswith("Reconciled"):
            st.success(remark)
        else:
            st.warning(remark)


TASK_DB = Path(__file__).with_name("task_workflow.db")
M365_CONFIG_PATH = Path(__file__).with_name("m365_config.json")
M365_TOKEN_CACHE_PATH = Path(__file__).with_name("m365_token_cache.json")

def task_conn():
    return sqlite3.connect(TASK_DB, check_same_thread=False)

def init_task_db():
    with task_conn() as c:
        c.execute("""
        CREATE TABLE IF NOT EXISTS task_owners(
            marketplace TEXT,
            task_type TEXT,
            owner_name TEXT,
            owner_email TEXT,
            PRIMARY KEY(marketplace, task_type)
        )""")
        c.execute("""
        CREATE TABLE IF NOT EXISTS branch_owner_rules(
            marketplace TEXT,
            branch TEXT,
            task_type TEXT,
            owner_name TEXT,
            owner_email TEXT,
            PRIMARY KEY(marketplace, branch, task_type, owner_email)
        )""")
        c.execute("""
        CREATE TABLE IF NOT EXISTS global_branch_owner_rules(
            branch TEXT,
            task_type TEXT,
            owner_name TEXT,
            owner_email TEXT,
            PRIMARY KEY(branch, task_type, owner_email)
        )""")

        # Migrate old saved mappings once; Marketplace is intentionally discarded.
        try:
            c.execute("""
                INSERT OR IGNORE INTO global_branch_owner_rules(
                    branch, task_type, owner_name, owner_email
                )
                SELECT DISTINCT branch, task_type, owner_name, owner_email
                FROM branch_owner_rules
                WHERE COALESCE(branch,'') <> ''
                  AND COALESCE(task_type,'') <> ''
                  AND COALESCE(owner_email,'') <> ''
            """)
        except Exception:
            pass

        c.execute("""
        CREATE TABLE IF NOT EXISTS mir_branch_details(
            branch TEXT,
            order_no TEXT,
            invoice_no TEXT,
            inv_date TEXT,
            inv_qty REAL,
            price REAL,
            product_code TEXT,
            mir_no TEXT,
            mir_date TEXT,
            tei_no TEXT,
            tei_date TEXT,
            sr_no TEXT,
            sr_date TEXT,
            remarks TEXT,
            responsible_persons TEXT,
            last_update TEXT,
            PRIMARY KEY(branch, order_no, invoice_no)
        )""")
        c.execute("""
        CREATE TABLE IF NOT EXISTS pending_tasks(
            task_key TEXT PRIMARY KEY,
            marketplace TEXT,
            order_id TEXT,
            task_type TEXT,
            source_remark TEXT,
            owner_name TEXT,
            owner_email TEXT,
            status TEXT,
            created_date TEXT,
            working_date TEXT,
            completion_date TEXT,
            last_update TEXT,
            remarks TEXT,
            last_email_date TEXT,
            email_status TEXT,
            email_error TEXT
        )""")
        existing_cols = {row[1] for row in c.execute("PRAGMA table_info(pending_tasks)").fetchall()}
        if "email_status" not in existing_cols:
            c.execute("ALTER TABLE pending_tasks ADD COLUMN email_status TEXT")
        if "email_error" not in existing_cols:
            c.execute("ALTER TABLE pending_tasks ADD COLUMN email_error TEXT")
        if "branch" not in existing_cols:
            c.execute("ALTER TABLE pending_tasks ADD COLUMN branch TEXT")
        c.commit()

def normalize_task_type(remark):
    r = str(remark or "").strip()
    if not r or r.lower().startswith("reconciled"):
        return ""
    rules = [
        ("CN & Payment Pending","CN & Payment Pending"),
        ("Billing & Payment Pending","Billing & Payment Pending"),
        ("Short Payment Received","Short Payment Received"),
        ("Billing Pending","Billing Pending"),
        ("Payment Pending","Payment Pending"),
        ("CN Pending","CN Pending"),
        ("Extra Billing","Extra Billing"),
        ("Order Details Review","Order Details Review"),
        ("Billing Entry Review","Billing Entry Review"),
    ]
    for needle, label in rules:
        if needle.lower() in r.lower():
            return label
    return "Review Required"

def load_owner_master():
    with task_conn() as c:
        return pd.read_sql_query("SELECT * FROM task_owners ORDER BY marketplace, task_type", c)

def save_owner_master(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    required = {"Marketplace","Task Type","Owner Email"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError("Owner Master missing: " + ", ".join(sorted(missing)))
    count = 0
    with task_conn() as c:
        for _, r in df.iterrows():
            mp = str(r.get("Marketplace","")).strip()
            tt = str(r.get("Task Type","")).strip()
            name = str(r.get("Owner Name","") or "").strip()
            email = str(r.get("Owner Email","")).strip()
            if not mp or not tt or not email:
                continue
            c.execute("""
            INSERT INTO task_owners VALUES(?,?,?,?)
            ON CONFLICT(marketplace,task_type) DO UPDATE SET
              owner_name=excluded.owner_name, owner_email=excluded.owner_email
            """,(mp,tt,name,email))
            count += 1
        c.commit()
    return count


def load_branch_owner_rules():
    """Global Branch + Task Type mapping shared by Amazon and Flipkart."""
    with task_conn() as c:
        return pd.read_sql_query(
            """SELECT branch, task_type, owner_name, owner_email
               FROM global_branch_owner_rules
               ORDER BY branch, task_type, owner_name, owner_email""",
            c
        )

def save_branch_owner_rules(df):
    """
    Save Branch + Task Type owner mapping.
    Marketplace is intentionally not required.
    Multiple people can be assigned to the same Branch + Task Type.
    """
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    required = {"Branch","Task Type","Owner Email"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError("Branch Owner Master missing: " + ", ".join(sorted(missing)))

    count = 0
    with task_conn() as c:
        for _, r in df.iterrows():
            branch = str(r.get("Branch","") or "").strip()
            task_type = str(r.get("Task Type","") or "").strip()
            owner_name = str(r.get("Owner Name","") or "").strip()
            owner_email = str(r.get("Owner Email","") or "").strip()

            if not branch or not task_type or not owner_email:
                continue

            c.execute("""
                INSERT INTO global_branch_owner_rules(
                    branch, task_type, owner_name, owner_email
                ) VALUES(?,?,?,?)
                ON CONFLICT(branch,task_type,owner_email)
                DO UPDATE SET owner_name=excluded.owner_name
            """, (branch, task_type, owner_name, owner_email))
            count += 1

        c.commit()
    return count

def get_branch_assignees(marketplace, branch, task_type):
    """
    Marketplace argument is kept only so existing callers do not break.
    Assignment itself is Branch + Task Type only.
    """
    rules = load_branch_owner_rules()
    if rules.empty:
        return "", ""

    branch = str(branch or "").strip()
    task_type = str(task_type or "").strip()

    x = rules[
        (rules["branch"].astype(str) == branch) &
        (rules["task_type"].astype(str) == task_type)
    ]

    # All Branch is a fallback for cross-branch tasks such as Payment Pending.
    if x.empty:
        x = rules[
            (rules["branch"].astype(str).str.lower() == "all branch") &
            (rules["task_type"].astype(str) == task_type)
        ]

    if x.empty:
        return "", ""

    names = "; ".join(dict.fromkeys([
        str(v).strip() for v in x["owner_name"].tolist() if str(v).strip()
    ]))
    emails = "; ".join(dict.fromkeys([
        str(v).strip() for v in x["owner_email"].tolist() if str(v).strip()
    ]))
    return names, emails


def update_individual_task(task_key, status, owner_name, owner_email, remarks, working_date, completion_date):
    today = date.today().isoformat()
    wd = pd.to_datetime(working_date, errors="coerce")
    cd = pd.to_datetime(completion_date, errors="coerce")
    wd = None if pd.isna(wd) else wd.date().isoformat()
    cd = None if pd.isna(cd) else cd.date().isoformat()
    if status == "Working" and not wd:
        wd = today
    if status == "Completed" and not cd:
        cd = today
    with task_conn() as c:
        c.execute("""
            UPDATE pending_tasks
            SET status=?, owner_name=?, owner_email=?, remarks=?,
                working_date=COALESCE(?,working_date),
                completion_date=COALESCE(?,completion_date),
                last_update=?
            WHERE task_key=?
        """,(status,owner_name,owner_email,remarks,wd,cd,today,task_key))
        c.commit()



def ensure_mir_schema():
    with task_conn() as c:
        tables = {r[0] for r in c.execute(
            "SELECT name FROM sqlite_master WHERE type='table'"
        ).fetchall()}
        if "mir_branch_details" not in tables:
            return
        cols = {r[1] for r in c.execute("PRAGMA table_info(mir_branch_details)").fetchall()}
        if "price" not in cols:
            c.execute("ALTER TABLE mir_branch_details ADD COLUMN price REAL DEFAULT 0")
        if "product_code" not in cols:
            c.execute("ALTER TABLE mir_branch_details ADD COLUMN product_code TEXT")
        c.commit()

MIR_BRANCH_PEOPLE = {
    "1600": "Rajan & Sashikant",
    "5400": "Karthik & Sonia",
    "5600": "Jitendra & Sonia",
    "7800": "Sachin & Sonia",
}

MIR_UPLOAD_COLUMNS = [
    "Order No","Invoice No","Inv Date","Inv Qty","Price","Product Code",
    "MIR No","MIR Date","TEI No","TEI Date","SR No","SR Date","Remarks"
]

def read_mir_branch(branch):
    with task_conn() as c:
        df = pd.read_sql_query(
            "SELECT * FROM mir_branch_details WHERE branch=? ORDER BY last_update DESC, order_no",
            c, params=(str(branch),)
        )
    if df.empty:
        return df
    for col in ["inv_date","mir_date","tei_date","sr_date","last_update"]:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    return df

def apply_mir_branch_upload(branch, df):
    ensure_mir_schema()
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    missing = set(MIR_UPLOAD_COLUMNS) - set(df.columns)
    if missing:
        raise ValueError("MIR upload is missing: " + ", ".join(sorted(missing)))

    def ds(v):
        x = pd.to_datetime(v, errors="coerce")
        return None if pd.isna(x) else x.date().isoformat()

    def num(v):
        x = pd.to_numeric(v, errors="coerce")
        return 0.0 if pd.isna(x) else float(x)

    updated = 0
    with task_conn() as c:
        for _, r in df.iterrows():
            order_no = str(r.get("Order No","")).strip()
            invoice_no = str(r.get("Invoice No","")).strip()
            if not order_no:
                continue

            c.execute("""
                INSERT INTO mir_branch_details(
                    branch,order_no,invoice_no,inv_date,inv_qty,price,product_code,
                    mir_no,mir_date,tei_no,tei_date,sr_no,sr_date,remarks,
                    responsible_persons,last_update
                ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(branch,order_no,invoice_no) DO UPDATE SET
                    inv_date=excluded.inv_date,
                    inv_qty=excluded.inv_qty,
                    price=excluded.price,
                    product_code=excluded.product_code,
                    mir_no=excluded.mir_no,
                    mir_date=excluded.mir_date,
                    tei_no=excluded.tei_no,
                    tei_date=excluded.tei_date,
                    sr_no=excluded.sr_no,
                    sr_date=excluded.sr_date,
                    remarks=excluded.remarks,
                    responsible_persons=excluded.responsible_persons,
                    last_update=excluded.last_update
            """,(
                str(branch),
                order_no,
                invoice_no,
                ds(r.get("Inv Date")),
                num(r.get("Inv Qty")),
                num(r.get("Price")),
                str(r.get("Product Code","") or "").strip(),
                str(r.get("MIR No","") or "").strip(),
                ds(r.get("MIR Date")),
                str(r.get("TEI No","") or "").strip(),
                ds(r.get("TEI Date")),
                str(r.get("SR No","") or "").strip(),
                ds(r.get("SR Date")),
                str(r.get("Remarks","") or "").strip(),
                MIR_BRANCH_PEOPLE.get(str(branch),""),
                date.today().isoformat()
            ))
            updated += 1
        c.commit()
    return updated

def save_mir_individual(branch, old_order, old_invoice, values):
    df = pd.DataFrame([values], columns=MIR_UPLOAD_COLUMNS)
    return apply_mir_branch_upload(branch, df)


def sync_tasks(df, marketplace):
    if df.empty or "Remarks" not in df.columns:
        return 0

    id_col = "Amazon Order Id" if marketplace == "Amazon" else "PO Number"
    branch_col = (
        "Order Branch Code"
        if marketplace == "Amazon"
        else ("Branch Code" if "Branch Code" in df.columns else None)
    )

    if id_col not in df.columns:
        return 0

    today = date.today().isoformat()
    n = 0

    with task_conn() as c:
        for _, r in df.iterrows():
            oid = str(r.get(id_col, "")).strip()
            branch = str(r.get(branch_col, "") or "").strip() if branch_col else ""
            remark = str(r.get("Remarks", "") or "").strip()
            task_type = normalize_task_type(remark)

            if not oid or not task_type:
                continue

            key = f"{marketplace}|{oid}|{task_type}"

            # Same branch owner mapping is used for Amazon and Flipkart.
            owner_name, owner_email = get_branch_assignees(
                marketplace, branch, task_type
            )

            old = c.execute(
                """SELECT status,owner_name,owner_email
                   FROM pending_tasks WHERE task_key=?""",
                (key,)
            ).fetchone()

            if old and old[0] == "Completed":
                continue

            if old:
                # Re-apply global mapping when one exists; otherwise keep manual assignment.
                final_name = owner_name if owner_email else (old[1] or "")
                final_email = owner_email if owner_email else (old[2] or "")

                c.execute("""
                    UPDATE pending_tasks
                    SET source_remark=?,
                        branch=?,
                        owner_name=?,
                        owner_email=?,
                        last_update=?
                    WHERE task_key=?
                """, (
                    remark, branch, final_name, final_email, today, key
                ))
            else:
                c.execute("""
                    INSERT INTO pending_tasks(
                        task_key,marketplace,order_id,branch,task_type,
                        source_remark,owner_name,owner_email,status,
                        created_date,last_update,remarks
                    ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)
                """, (
                    key, marketplace, oid, branch, task_type,
                    remark, owner_name, owner_email,
                    "Pending", today, today, ""
                ))

            n += 1

        c.commit()

    return n

def read_tasks():
    with task_conn() as c:
        df = pd.read_sql_query("SELECT * FROM pending_tasks ORDER BY created_date, marketplace, order_id", c)
    if df.empty:
        return df
    for col in ["created_date","working_date","completion_date","last_update","last_email_date"]:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    today = pd.Timestamp(date.today())
    def aging(r):
        start = r["working_date"] if pd.notna(r["working_date"]) else r["created_date"]
        end = r["completion_date"] if r["status"]=="Completed" and pd.notna(r["completion_date"]) else today
        return max((end.normalize()-start.normalize()).days,0) if pd.notna(start) else 0
    df["aging_days"] = df.apply(aging,axis=1)
    return df


def apply_team_updates(df):
    """
    Update individual pending tasks using the attached team-update format.
    Matching key: Branch + Order ID + Task Type.
    Owner mapping is managed separately in Branch Owner & Email Setup.
    """
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    required = {"Branch","Order ID","Task Type","Status"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError("Update sheet missing: " + ", ".join(sorted(missing)))

    valid_status = {"Pending","Working","Completed"}
    today = date.today().isoformat()
    updated_tasks = 0
    unmatched_rows = []

    def clean_date(v):
        x = pd.to_datetime(v, errors="coerce")
        return None if pd.isna(x) else x.date().isoformat()

    with task_conn() as c:
        for _, r in df.iterrows():
            branch = str(r.get("Branch","")).strip()
            order_id = str(r.get("Order ID","")).strip()
            task_type = str(r.get("Task Type","")).strip()
            status_raw = str(r.get("Status","") or "").strip()

            # Blank rows / blank status are ignored.
            if not branch and not order_id and not task_type and not status_raw:
                continue
            if not status_raw:
                continue

            status = status_raw.title()
            if status not in valid_status:
                raise ValueError(
                    f"Invalid Status '{status_raw}' for Branch {branch}, Order {order_id}, Task {task_type}. "
                    "Use Pending, Working or Completed."
                )

            if not branch or not order_id or not task_type:
                unmatched_rows.append(f"{branch or '-'} | {order_id or '-'} | {task_type or '-'}")
                continue

            matches = c.execute(
                """SELECT task_key FROM pending_tasks
                   WHERE CAST(branch AS TEXT)=?
                     AND CAST(order_id AS TEXT)=?
                     AND task_type=?""",
                (branch, order_id, task_type)
            ).fetchall()

            if not matches:
                unmatched_rows.append(f"{branch} | {order_id} | {task_type}")
                continue

            wd = clean_date(r.get("Working Date"))
            cd = clean_date(r.get("Completion Date"))
            if status == "Working" and not wd:
                wd = today
            if status == "Completed" and not cd:
                cd = today

            remarks = str(r.get("Remarks","") or "").strip()

            for (task_key,) in matches:
                c.execute("""
                    UPDATE pending_tasks
                    SET status=?,
                        working_date=COALESCE(?,working_date),
                        completion_date=COALESCE(?,completion_date),
                        remarks=CASE WHEN ?<>'' THEN ? ELSE remarks END,
                        last_update=?
                    WHERE task_key=?
                """, (
                    status, wd, cd,
                    remarks, remarks,
                    today, task_key
                ))
                updated_tasks += 1

        c.commit()

    return updated_tasks, unmatched_rows

def build_team_update_template():
    """Return the exact attached Team Update template structure."""
    columns = [
        "Branch","Order ID","Task Type","Status","Working Date",
        "Completion Date","Remarks","Ageing Days of Pendency",
        "Ageing Days for Completed"
    ]
    return pd.DataFrame(columns=columns)


def send_pending_emails_m365():
    config = load_m365_config()
    sender_email = config.get("sender_email","").strip()
    token, token_error = acquire_graph_token_silent()
    if not token:
        return 0, [token_error or "Microsoft 365 sign-in required."]

    tasks = read_tasks()
    if tasks.empty:
        return 0, []
    tasks = tasks[
        (tasks["status"].isin(["Pending","Working"])) &
        (tasks["owner_email"].fillna("").astype(str).str.strip()!="")
    ].copy()
    if tasks.empty:
        return 0, []

    expanded = []
    for _, row in tasks.iterrows():
        emails = [x.strip() for x in re.split(r"[;,]", str(row["owner_email"])) if x.strip()]
        names = [x.strip() for x in re.split(r"[;,]", str(row.get("owner_name",""))) if x.strip()]
        for i, email in enumerate(emails):
            item = row.to_dict()
            item["recipient_email"] = email
            item["recipient_name"] = names[i] if i < len(names) else ""
            expanded.append(item)
    tasks = pd.DataFrame(expanded)
    if tasks.empty:
        return 0, []

    sent, errors = 0, []
    for email, grp in tasks.groupby("recipient_email"):
        name = str(grp["recipient_name"].iloc[0] or "")
        subject = f"E-Commerce Pending Tasks - {len(grp)} item(s)"
        lines = [
            f"Dear {name or 'Team'},",
            "",
            "The following Amazon / Flipkart reconciliation tasks require action:",
            "",
        ]
        for _, r in grp.iterrows():
            lines.append(
                f"- {r['marketplace']} | Order {r['order_id']} | "
                f"{r['task_type']} | Status: {r['status']} | "
                f"Ageing: {int(r['aging_days'])} day(s)"
            )
        lines += [
            "",
            "Please update the task status in the reconciliation website.",
            "",
            f"Sent from: {sender_email}" if sender_email else "",
        ]
        try:
            graph_send_mail(token, sender_email, email, subject, "\n".join(lines))
            sent += 1
            with task_conn() as c:
                c.executemany(
                    """UPDATE pending_tasks
                       SET last_email_date=?, email_status='Sent', email_error=''
                       WHERE task_key=?""",
                    [(date.today().isoformat(), k) for k in grp["task_key"].tolist()]
                )
                c.commit()
        except Exception as exc:
            errors.append(f"{email}: {type(exc).__name__}: {exc}")
            with task_conn() as c:
                c.executemany(
                    """UPDATE pending_tasks
                       SET email_status='Failed', email_error=?
                       WHERE task_key=?""",
                    [(str(exc)[:500], k) for k in grp["task_key"].tolist()]
                )
                c.commit()
    return sent, errors

def send_test_email_m365(recipient):
    token, token_error = acquire_graph_token_silent()
    if not token:
        raise RuntimeError(token_error or "Microsoft 365 sign-in required.")
    cfg = load_m365_config()
    graph_send_mail(
        token,
        cfg.get("sender_email",""),
        recipient,
        "Reconciliation Website - Microsoft 365 Test Email",
        "Microsoft 365 email integration is working successfully."
    )
    return True

init_task_db()

st.title("Amazon & Flipkart Reconciliation Control Tower")
st.caption(
    "Upload the marketplace workbook. The system auto-detects Amazon or Flipkart, "
    "runs that marketplace's existing reconciliation logic, and provides a dashboard plus downloadable Excel."
)

workspace = st.radio(
    "Workspace",
    [
        "Reconciliation",
        "Pending Task Dashboard",
        "MIR 1600",
        "MIR 5400",
        "MIR 5600",
        "MIR 7800",
        "Team Update Upload",
        "Branch Owner & Email Setup"
    ],
    horizontal=True
)

if workspace == "Pending Task Dashboard":
    tasks = read_tasks()
    st.subheader("Pending / Working Ageing Dashboard")
    if tasks.empty:
        st.info("No tasks yet. Run reconciliation first.")
        st.stop()
    a,b,c,d,e = st.columns(5)
    mp = a.multiselect("Marketplace",sorted(tasks["marketplace"].dropna().astype(str).unique()))
    branch = b.multiselect("Branch",sorted([x for x in tasks["branch"].fillna("").astype(str).unique() if x]))
    status = c.multiselect("Status",["Pending","Working","Completed"],default=["Pending","Working"])
    owner = d.text_input("Filter Assignee")
    q = e.text_input("Search Order ID")
    view=tasks.copy()
    if mp: view=view[view["marketplace"].isin(mp)]
    if branch: view=view[view["branch"].isin(branch)]
    if status: view=view[view["status"].isin(status)]
    if owner: view=view[view["owner_name"].fillna("").astype(str).str.contains(owner,case=False,na=False)]
    if q: view=view[view["order_id"].astype(str).str.contains(q,case=False,na=False)]
    c1,c2,c3,c4,c5 = st.columns(5)
    c1.metric("Pending",int((view["status"]=="Pending").sum()))
    c2.metric("Working",int((view["status"]=="Working").sum()))
    c3.metric("Completed",int((view["status"]=="Completed").sum()))
    c4.metric("0-3 Days",int((view["aging_days"]<=3).sum()))
    c5.metric(">7 Days",int((view["aging_days"]>7).sum()))
    st.markdown("#### Ageing")
    buckets=pd.cut(view["aging_days"],[-1,3,7,15,30,10**9],labels=["0-3","4-7","8-15","16-30","30+"])
    st.bar_chart(buckets.value_counts().reindex(["0-3","4-7","8-15","16-30","30+"],fill_value=0))
    st.dataframe(view,use_container_width=True,hide_index=True)

    st.markdown("### Update Individual Pending Task")
    if not view.empty:
        labels = {
            f"{r['marketplace']} | {r.get('branch','') or '-'} | {r['order_id']} | {r['task_type']} | {r['status']}": r["task_key"]
            for _, r in view.iterrows()
        }
        selected = st.selectbox("Select one pending task", [""] + list(labels.keys()))
        if selected:
            key = labels[selected]
            tr = tasks[tasks["task_key"]==key].iloc[0]
            c1,c2 = st.columns(2)
            new_status = c1.selectbox(
                "Task Status", ["Pending","Working","Completed"],
                index=["Pending","Working","Completed"].index(tr["status"]) if tr["status"] in ["Pending","Working","Completed"] else 0
            )
            c2.text_input("Branch", value=str(tr.get("branch","") or ""), disabled=True)
            owner_name = st.text_input(
                "Assigned Person(s) — separate multiple names with ;",
                value=str(tr.get("owner_name","") or "")
            )
            owner_email = st.text_input(
                "Assigned Email(s) — separate multiple emails with ;",
                value=str(tr.get("owner_email","") or "")
            )
            c1,c2 = st.columns(2)
            wd = c1.date_input("Working Date", value=tr["working_date"].date() if pd.notna(tr["working_date"]) else None)
            cd = c2.date_input("Completion Date", value=tr["completion_date"].date() if pd.notna(tr["completion_date"]) else None)
            task_rem = st.text_area("Task Remarks", value=str(tr.get("remarks","") or ""))
            if st.button("Update This Task", type="primary", use_container_width=True):
                update_individual_task(key,new_status,owner_name,owner_email,task_rem,wd,cd)
                st.success("Individual task updated.")
                st.rerun()

    x=io.BytesIO()
    with pd.ExcelWriter(x,engine="openpyxl") as w:
        view.to_excel(w,index=False,sheet_name="Task Aging")
    st.download_button("Download Ageing Report",x.getvalue(),"pending_working_aging.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True)
    st.stop()


if workspace in ["MIR 1600","MIR 5400","MIR 5600","MIR 7800"]:
    branch = workspace.replace("MIR ","")
    people = MIR_BRANCH_PEOPLE[branch]
    st.subheader(f"MIR Details — Branch {branch}")
    st.info(f"Responsible: {people}")

    st.markdown("### Upload MIR Excel")
    st.caption(
        "Required columns: Order No | Invoice No | Inv Date | Inv Qty | Price | Product Code | "
        "MIR No | MIR Date | TEI No | TEI Date | SR No | SR Date | Remarks"
    )
    uploaded_mir = st.file_uploader(
        f"Upload Branch {branch} MIR Sheet",
        type=["xlsx","csv"],
        key=f"mir_upload_{branch}"
    )
    if uploaded_mir and st.button(
        f"Update Branch {branch} MIR Details",
        type="primary",
        use_container_width=True,
        key=f"mir_btn_{branch}"
    ):
        udf = pd.read_csv(uploaded_mir) if uploaded_mir.name.lower().endswith(".csv") else pd.read_excel(uploaded_mir)
        try:
            n = apply_mir_branch_upload(branch, udf)
            st.success(f"{n} row(s) updated for Branch {branch}.")
            st.rerun()
        except Exception as exc:
            st.error(str(exc))

    data = read_mir_branch(branch)
    if data.empty:
        st.warning("No MIR data uploaded for this branch yet.")
        st.stop()

    st.markdown("### Branch MIR Register")
    q = st.text_input("Search Order / Invoice / MIR / TEI / SR", key=f"mir_search_{branch}")
    view = data.copy()
    if q:
        mask = False
        for c in ["order_no","invoice_no","mir_no","tei_no","sr_no","remarks"]:
            mask = mask | view[c].fillna("").astype(str).str.contains(q,case=False,na=False)
        view = view[mask]

    show_cols = [
        "order_no","invoice_no","inv_date","inv_qty","price","product_code","mir_no","mir_date",
        "tei_no","tei_date","sr_no","sr_date","remarks","responsible_persons","last_update"
    ]
    st.dataframe(view[show_cols], use_container_width=True, hide_index=True)

    st.markdown("### Update Individual MIR Row")
    labels = {
        f"{r['order_no']} | {r['invoice_no'] or '-'} | MIR {r['mir_no'] or '-'}": i
        for i,r in view.iterrows()
    }
    selected = st.selectbox("Select row", [""] + list(labels.keys()), key=f"mir_sel_{branch}")
    if selected:
        r = view.loc[labels[selected]]
        c1,c2,c3,c4 = st.columns(4)
        order_no = c1.text_input("Order No", str(r["order_no"] or ""), key=f"ord_{branch}")
        invoice_no = c2.text_input("Invoice No", str(r["invoice_no"] or ""), key=f"inv_{branch}")
        inv_date = c3.date_input("Inv Date", r["inv_date"].date() if pd.notna(r["inv_date"]) else None, key=f"idate_{branch}")
        inv_qty = c4.number_input("Inv Qty", min_value=0.0, value=float(r["inv_qty"] or 0), key=f"iqty_{branch}")

        c1,c2 = st.columns(2)
        price = c1.number_input("Price", min_value=0.0, value=float(r.get("price",0) or 0), key=f"price_{branch}")
        product_code = c2.text_input("Product Code", str(r.get("product_code","") or ""), key=f"pcode_{branch}")

        c1,c2 = st.columns(2)
        mir_no = c1.text_input("MIR No", str(r["mir_no"] or ""), key=f"mno_{branch}")
        mir_date = c2.date_input("MIR Date", r["mir_date"].date() if pd.notna(r["mir_date"]) else None, key=f"mdate_{branch}")

        c1,c2 = st.columns(2)
        tei_no = c1.text_input("TEI No", str(r["tei_no"] or ""), key=f"tno_{branch}")
        tei_date = c2.date_input("TEI Date", r["tei_date"].date() if pd.notna(r["tei_date"]) else None, key=f"tdate_{branch}")

        c1,c2 = st.columns(2)
        sr_no = c1.text_input("SR No", str(r["sr_no"] or ""), key=f"sno_{branch}")
        sr_date = c2.date_input("SR Date", r["sr_date"].date() if pd.notna(r["sr_date"]) else None, key=f"sdate_{branch}")

        remarks = st.text_area("Remarks", str(r["remarks"] or ""), key=f"rmark_{branch}")

        if st.button("Save Individual MIR Row", type="primary", use_container_width=True, key=f"save_mir_{branch}"):
            vals = [
                order_no,invoice_no,inv_date,inv_qty,price,product_code,mir_no,mir_date,
                tei_no,tei_date,sr_no,sr_date,remarks
            ]
            apply_mir_branch_upload(branch, pd.DataFrame([vals], columns=MIR_UPLOAD_COLUMNS))
            st.success("MIR row updated.")
            st.rerun()

    # Branch-specific download
    out = view[[
        "order_no","invoice_no","inv_date","inv_qty","price","product_code",
        "mir_no","mir_date","tei_no","tei_date","sr_no","sr_date","remarks"
    ]].copy()
    out.columns = MIR_UPLOAD_COLUMNS
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        out.to_excel(writer, index=False, sheet_name=f"MIR {branch}")
    st.download_button(
        f"Download Branch {branch} MIR Data",
        bio.getvalue(),
        file_name=f"MIR_{branch}_Data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    st.stop()

if workspace == "Team Update Upload":
    st.subheader("Team Update Upload")
    st.write(
        "Update individual tasks using Branch + Order ID + Task Type. "
        "Use Status as Pending, Working or Completed. Owner mapping is maintained separately."
    )

    template = build_team_update_template()
    x = io.BytesIO()
    with pd.ExcelWriter(x, engine="openpyxl") as w:
        template.to_excel(w, index=False, sheet_name="Task Updates")

    st.download_button(
        "Download Team Update Template",
        x.getvalue(),
        "team_task_update_template.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

    st.caption(
        "Columns: Branch | Order ID | Task Type | Status | Working Date | Completion Date | "
        "Remarks | Ageing Days of Pendency | Ageing Days for Completed"
    )

    uf = st.file_uploader(
        "Upload Team Update Sheet",
        type=["xlsx","csv"],
        key="team_update"
    )

    if uf and st.button("Apply Team Updates", type="primary", use_container_width=True):
        udf = pd.read_csv(uf) if uf.name.lower().endswith(".csv") else pd.read_excel(uf)
        try:
            n, miss = apply_team_updates(udf)
            st.success(f"{n} task record(s) updated.")
            if miss:
                st.warning("No task matched: " + "; ".join(miss))
        except Exception as e:
            st.error(str(e))
    st.stop()


if workspace == "Branch Owner & Email Setup":
    st.subheader("Branch Owner & Email Setup")
    st.write("Upload or revise Branch + Task Type owners. The same owner mapping applies to both Amazon and Flipkart.")

    owner_template = pd.DataFrame([
        ["1600","CN Pending","Rajan","ss6@glenindia.com"],
        ["1600","CN Pending","Shashikant","ss3@glenindia.com"],
        ["1600","Billing Pending","Mukesh","onlinebill2@glenindia.com"],
        ["1600","Billing Pending","Sumit","mor@glenindia.com"],
        ["5400","CN Pending","Sonia","reachus@glenindia.com"],
        ["5400","CN Pending","Karthik","bdc1@glenindia.com"],
        ["5600","CN Pending","Sonia","reachus@glenindia.com"],
        ["5600","CN Pending","Jitendra","kolkata_ops@transagile.in"],
        ["7800","CN Pending","Sonia","reachus@glenindia.com"],
        ["7800","CN Pending","Sachin","mdc@glenindia.com"],
        ["All Branch","Payment Pending","Rahul","online5@glenindia.com"],
        ["All Branch","Short Payment Recevied","Rahul","online5@glenindia.com"],
    ], columns=["Branch","Task Type","Owner Name","Owner Email"])

    ob = io.BytesIO()
    with pd.ExcelWriter(ob, engine="openpyxl") as writer:
        owner_template.to_excel(writer, index=False, sheet_name="Branch Owner Master")

    st.download_button(
        "Download Branch Owner Template",
        ob.getvalue(),
        file_name="branch_owner_master.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

    owner_file = st.file_uploader(
        "Upload Branch Owner Master",
        type=["xlsx","csv"],
        key="branch_owner_upload"
    )

    if owner_file and st.button("Save Branch Owner Master", type="primary", use_container_width=True):
        try:
            odf = pd.read_csv(owner_file) if owner_file.name.lower().endswith(".csv") else pd.read_excel(owner_file)
            odf.columns = [str(c).strip() for c in odf.columns]
            required = {"Branch","Task Type","Owner Name","Owner Email"}
            missing = required - set(odf.columns)
            if missing:
                st.error("Owner Master missing: " + ", ".join(sorted(missing)))
            else:
                n = save_branch_owner_rules(
                    odf[["Branch","Task Type","Owner Name","Owner Email"]]
                )
                st.success(f"{n} branch-owner mapping(s) saved for both Amazon and Flipkart.")
        except Exception as exc:
            st.error(str(exc))

    rules = load_branch_owner_rules()
    if not rules.empty:
        st.markdown("### Saved Branch Owner Mappings")
        if st.button(
            "Apply Saved Owners to Existing Open Tasks",
            use_container_width=True
        ):
            try:
                current = read_tasks()
                changed = 0
                if not current.empty:
                    with task_conn() as c:
                        for _, tr in current[
                            current["status"].isin(["Pending","Working"])
                        ].iterrows():
                            names, emails = get_branch_assignees(
                                tr.get("marketplace",""),
                                tr.get("branch",""),
                                tr.get("task_type","")
                            )
                            if emails:
                                c.execute("""
                                    UPDATE pending_tasks
                                    SET owner_name=?, owner_email=?, last_update=?
                                    WHERE task_key=?
                                """, (
                                    names, emails,
                                    date.today().isoformat(),
                                    tr["task_key"]
                                ))
                                changed += 1
                        c.commit()
                st.success(f"Owner mapping applied to {changed} open task(s).")
            except Exception as exc:
                st.error(str(exc))

        st.dataframe(
            rules[["branch","task_type","owner_name","owner_email"]],
            use_container_width=True,
            hide_index=True
        )

    st.markdown("### Microsoft 365 Email Setup")
    cfg = load_m365_config()
    c1,c2 = st.columns(2)
    tenant_id = c1.text_input("Microsoft 365 Tenant ID", value=cfg.get("tenant_id",""))
    client_id = c2.text_input("App Client ID", value=cfg.get("client_id",""))
    sender_email = st.text_input("Company Sender Email", value=cfg.get("sender_email",""))

    if st.button("Save Microsoft 365 Configuration", use_container_width=True):
        try:
            save_m365_config(tenant_id, client_id, sender_email)
            st.success("Microsoft 365 configuration saved.")
        except Exception as exc:
            st.error(str(exc))

    st.stop()

with st.expander("Accepted workbook formats", expanded=False):
    st.markdown("""
**Amazon workbook — 6 sheets**
- Orders
- Reverse
- Payments
- Sales
- Replacement_Map
- Reimbursement

**Flipkart workbook — 5 sheets**
- ERP Sales Register
- Flipkart Payments
- Flipkart Returns
- Flipkart All Orders
- Flipkart Sales Report
""")

uploaded = st.file_uploader(
    "Upload Amazon or Flipkart reconciliation workbook",
    type=["xlsx", "xlsm"],
    accept_multiple_files=False,
)

if uploaded:
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        input_path = tmp / uploaded.name
        input_path.write_bytes(uploaded.getbuffer())

        detected, detection_message = detect_marketplace(input_path)

        c1,c2 = st.columns([1,2])
        choice = c1.selectbox(
            "Marketplace",
            ["Auto Detect", "Amazon", "Flipkart"],
            index=0,
        )
        c2.info(detection_message)

        marketplace = detected if choice == "Auto Detect" else choice

        if not marketplace:
            st.error(
                "Marketplace could not be detected from the workbook structure. "
                "Choose Amazon or Flipkart manually, then process the file."
            )
        else:
            st.success(f"Selected reconciliation engine: **{marketplace}**")

            if st.button("Run Reconciliation", type="primary", use_container_width=True):
                try:
                    if marketplace == "Amazon":
                        output_path = tmp / "Amazon_Reconciliation.xlsx"
                        amazon_engine.process_reconciliation(input_path, output_path)
                    else:
                        output_path = tmp / "Flipkart_Reconciliation_With_Remarks.xlsx"
                        flipkart_engine.generate_reconciliation(input_path, output_path)

                    reco, summary = load_result(output_path)

                    st.session_state["marketplace"] = marketplace
                    st.session_state["reco"] = reco
                    st.session_state["summary"] = summary
                    st.session_state["output_bytes"] = to_download_bytes(output_path)
                    st.session_state["output_name"] = output_path.name
                    st.session_state["processed_source"] = uploaded.name
                    st.session_state["created_tasks"] = sync_tasks(reco, marketplace)

                except Exception as exc:
                    st.exception(exc)

if "reco" in st.session_state:
    marketplace = st.session_state["marketplace"]
    reco = st.session_state["reco"]

    st.divider()
    st.caption(
        f"Processed: {st.session_state.get('processed_source','')} | "
        f"Marketplace: {marketplace}"
    )
    if st.session_state.get("created_tasks",0):
        st.info(f"{st.session_state['created_tasks']} pending/review task(s) synchronized to the Pending Task Dashboard.")
    universal_metrics(reco, marketplace)

    filtered = render_filters(reco, marketplace)

    left, right = st.columns([2,1])
    with left:
        st.subheader("Order-wise Reconciliation")
        st.dataframe(filtered, use_container_width=True, hide_index=True)
    with right:
        st.subheader("Status Summary")
        if "Remarks" in filtered.columns:
            counts = (
                filtered["Remarks"].fillna("Blank")
                .astype(str)
                .value_counts()
            )
            st.bar_chart(counts)
        else:
            st.info("Remarks column not available.")

    render_order_detail(filtered, marketplace)

    st.download_button(
        f"Download {marketplace} Reconciliation Excel",
        data=st.session_state["output_bytes"],
        file_name=st.session_state["output_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    if not st.session_state.get("summary", pd.DataFrame()).empty:
        with st.expander("Original Summary Sheet"):
            st.dataframe(
                st.session_state["summary"],
                use_container_width=True,
                hide_index=True,
            )

st.divider()
st.caption(
    "The web application uses the supplied Amazon and Flipkart reconciliation engines. "
    "It does not combine marketplace rules; it routes each workbook to the correct engine."
)
