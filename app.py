import io
import re
from datetime import date
import pandas as pd
import streamlit as st
from PIL import Image, ImageOps
import pytesseract

st.set_page_config(page_title="Accounting Statement Generator", layout="wide")

DEBIT_NORMAL = {"Asset", "Expense"}
VALID_TYPES = ["Asset", "Liability", "Equity", "Revenue", "Expense"]

# --- SESSION STATE INITIALIZATION ---
if "accounts" not in st.session_state:
    st.session_state.accounts = []
if "transactions" not in st.session_state:
    st.session_state.transactions = []
if "ocr_accounts_draft" not in st.session_state:
    st.session_state.ocr_accounts_draft = pd.DataFrame(columns=["Account", "Type", "Start Balance"])
if "ocr_tx_draft" not in st.session_state:
    st.session_state.ocr_tx_draft = pd.DataFrame(columns=["Date", "Description", "Amount", "Debit", "Credit"])


# --- OCR & PARSING HELPERS ---
def extract_text_from_image(uploaded_file) -> str:
    img = Image.open(uploaded_file)
    img = ImageOps.exif_transpose(img).convert("L")
    return pytesseract.image_to_string(img)


def guess_account_type(name: str) -> str:
    low = name.lower()
    if any(k in low for k in ["payable", "loan", "note", "unearned", "mortgage", "debt", "credit card"]):
        return "Liability"
    if any(k in low for k in ["capital", "equity", "retained", "drawing", "owner", "stock"]):
        return "Equity"
    if any(k in low for k in ["revenue", "sales", "income", "fees earned", "service"]):
        return "Revenue"
    if any(k in low for k in ["expense", "rent", "utilities", "wage", "salary", "insurance", "depreciation", "advertising"]):
        return "Expense"
    return "Asset"


def parse_starting_balances_text(raw_text: str) -> pd.DataFrame:
    rows = []
    # Split on newlines or commas followed by another account pattern
    chunks = re.split(r"[\n;]+|,(?=\s*[A-Za-z][^,:$0-9]*[:\-|\s]+\$?\d)", raw_text)
    for line in chunks:
        line = line.strip()
        if not line:
            continue

        # Match optional explicit type: "Cash: Asset: 10000" or "Cash - 10000" or "Cash $10,000.00"
        explicit_type = None
        for t in VALID_TYPES:
            if re.search(rf"\b{t}\b", line, re.IGNORECASE):
                explicit_type = t
                break

        amt_matches = re.findall(r"-?\$?\s*\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|-?\$?\s*\d+(?:\.\d{1,2})?", line)
        if not amt_matches:
            continue

        raw_amt = amt_matches[-1].replace("$", "").replace(",", "").strip()
        try:
            balance = float(raw_amt)
        except ValueError:
            continue

        # Clean account name by removing the dollar amount and any explicit type tag
        name_part = line[: line.rfind(amt_matches[-1])].strip(" :|-,\t")
        if explicit_type:
            name_part = re.sub(rf"[:|\-,\s]*\b{explicit_type}\b[:|\-,\s]*", " ", name_part, flags=re.IGNORECASE).strip()

        if not name_part:
            continue

        acc_type = explicit_type if explicit_type else guess_account_type(name_part)
        rows.append({"Account": name_part, "Type": acc_type, "Start Balance": balance})

    return pd.DataFrame(rows, columns=["Account", "Type", "Start Balance"])


def infer_debit_credit(line: str, accounts: list[dict]) -> tuple[str, str]:
    low = line.lower()
    names = [a["Account"] for a in accounts]
    if not names:
        return "", ""

    def find_by_kw(keywords):
        for kw in keywords:
            for a in accounts:
                if kw in a["Account"].lower():
                    return a["Account"]
        return None

    mentioned = [a for a in accounts if a["Account"].lower() in low]
    cash_acc = find_by_kw(["cash", "bank", "checking"]) or names[0]
    ap_acc = find_by_kw(["payable"]) or names[-1]
    ar_acc = find_by_kw(["receivable"]) or cash_acc
    rev_acc = find_by_kw(["revenue", "sales", "service", "income"]) or names[-1]
    exp_acc = find_by_kw(["expense", "rent", "supplies", "utilities", "wage", "salary"]) or names[-1]
    eq_acc = find_by_kw(["capital", "equity", "owner"]) or names[-1]

    debit = mentioned[0]["Account"] if len(mentioned) >= 1 else names[0]
    credit = mentioned[1]["Account"] if len(mentioned) >= 2 else (names[1] if len(names) > 1 else names[0])

    if re.search(r"\b(received|sold|revenue|earned|collected|client|billed)\b", low):
        on_account = bool(re.search(r"\b(on account|receivable|billed|invoice)\b", low))
        debit = (
            next((a["Account"] for a in mentioned if a["Type"] == "Asset"), None)
            or (ar_acc if on_account else cash_acc)
        )
        credit = next((a["Account"] for a in mentioned if a["Type"] == "Revenue"), None) or rev_acc

    elif re.search(r"\b(paid|bought|purchased|rent|supplies|expense|utilities|wage|salary)\b", low):
        on_credit = bool(re.search(r"\b(on account|credit|payable|later)\b", low))
        debit = (
            next((a["Account"] for a in mentioned if a["Type"] in {"Expense", "Asset"} and "cash" not in a["Account"].lower()), None)
            or exp_acc
        )
        credit = (
            (next((a["Account"] for a in mentioned if a["Type"] == "Liability"), None) or ap_acc)
            if on_credit
            else (next((a["Account"] for a in mentioned if "cash" in a["Account"].lower()), None) or cash_acc)
        )

    elif re.search(r"\b(invested|capital|owner)\b", low):
        debit = next((a["Account"] for a in mentioned if a["Type"] == "Asset"), None) or cash_acc
        credit = next((a["Account"] for a in mentioned if a["Type"] == "Equity"), None) or eq_acc

    return debit, credit


def parse_transactions_text(raw_text: str, accounts: list[dict]) -> pd.DataFrame:
    rows = []
    default_date = str(date.today())
    for line in raw_text.splitlines():
        line = line.strip()
        if not line:
            continue

        amt_matches = re.findall(r"\$?\s*\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|\$?\s*\d+(?:\.\d{1,2})?", line)
        if not amt_matches:
            continue

        nums = []
        for m in amt_matches:
            try:
                val = float(m.replace("$", "").replace(",", "").strip())
                if val > 0:
                    nums.append(val)
            except ValueError:
                pass
        if not nums:
            continue

        amount = nums[-1]
        debit, credit = infer_debit_credit(line, accounts)
        rows.append({
            "Date": default_date,
            "Description": line[:90],
            "Amount": amount,
            "Debit": debit,
            "Credit": credit,
        })

    return pd.DataFrame(rows, columns=["Date", "Description", "Amount", "Debit", "Credit"])


# --- ACCOUNTING STATEMENT ENGINE ---
def compute_statements(accounts: list[dict], transactions: list[dict]):
    ledger = {}
    for acc in accounts:
        name = acc["Account"]
        acc_type = acc["Type"]
        start = float(acc["Start Balance"])
        is_dr = acc_type in DEBIT_NORMAL
        debits = [{"Ref": "Beg.", "Amount": start}] if (start > 0 and is_dr) else ([{"Ref": "Beg.", "Amount": abs(start)}] if (start < 0 and not is_dr) else [])
        credits = [{"Ref": "Beg.", "Amount": start}] if (start > 0 and not is_dr) else ([{"Ref": "Beg.", "Amount": abs(start)}] if (start < 0 and is_dr) else [])
        ledger[name] = {
            "Account": name,
            "Type": acc_type,
            "is_dr": is_dr,
            "debits": debits,
            "credits": credits,
            "ending": start,
        }

    # Equation Analysis rows
    running = {a["Account"]: float(a["Start Balance"]) for a in accounts}
    eq_rows = []

    def eq_check(bal_map):
        assets = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Asset")
        liab = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Liability")
        eq = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Equity")
        rev = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Revenue")
        exp = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Expense")
        right = liab + eq + rev - exp
        return f"Balanced (${assets:,.2f} = ${right:,.2f})" if abs(assets - right) < 0.01 else f"Off by ${abs(assets - right):,.2f}"

    start_row = {"Transaction": "Starting Balances", **running, "Equation Check": eq_check(running)}
    eq_rows.append(start_row)

    for idx, tx in enumerate(transactions, start=1):
        amt = float(tx["Amount"])
        dr = tx["Debit"]
        cr = tx["Credit"]
        ref = f"#{idx}"
        deltas = {a["Account"]: 0.0 for a in accounts}

        if dr in ledger:
            ledger[dr]["debits"].append({"Ref": ref, "Amount": amt})
            delta = amt if ledger[dr]["is_dr"] else -amt
            ledger[dr]["ending"] += delta
            running[dr] += delta
            deltas[dr] += delta

        if cr in ledger:
            ledger[cr]["credits"].append({"Ref": ref, "Amount": amt})
            delta = -amt if ledger[cr]["is_dr"] else amt
            ledger[cr]["ending"] += delta
            running[cr] += delta
            deltas[cr] += delta

        eq_rows.append({
            "Transaction": f"{ref}: {tx['Description']}",
            **deltas,
            "Equation Check": eq_check(running),
        })

    end_row = {"Transaction": "Ending Balances", **running, "Equation Check": eq_check(running)}
    eq_rows.append(end_row)
    eq_df = pd.DataFrame(eq_rows)

    # T-Account Ledger flat dataframe
    t_rows = []
    for name, data in ledger.items():
        for d in data["debits"]:
            t_rows.append({"Account": name, "Type": data["Type"], "Side": "Debit", "Ref": d["Ref"], "Amount": d["Amount"]})
        for c in data["credits"]:
            t_rows.append({"Account": name, "Type": data["Type"], "Side": "Credit", "Ref": c["Ref"], "Amount": c["Amount"]})
        t_rows.append({"Account": name, "Type": data["Type"], "Side": "ENDING BALANCE", "Ref": "Dr" if data["is_dr"] else "Cr", "Amount": data["ending"]})
    t_df = pd.DataFrame(t_rows)

    # Trial Balance
    tb_rows = []
    tot_dr, tot_cr = 0.0, 0.0
    for name, data in ledger.items():
        end_val = data["ending"]
        dr_val = end_val if (data["is_dr"] and end_val >= 0) else (abs(end_val) if (not data["is_dr"] and end_val < 0) else 0.0)
        cr_val = end_val if (not data["is_dr"] and end_val >= 0) else (abs(end_val) if (data["is_dr"] and end_val < 0) else 0.0)
        tot_dr += dr_val
        tot_cr += cr_val
        tb_rows.append({"Account": name, "Type": data["Type"], "Debit": dr_val, "Credit": cr_val})
    tb_rows.append({"Account": "TOTAL", "Type": "", "Debit": tot_dr, "Credit": tot_cr})
    tb_df = pd.DataFrame(tb_rows)

    # Balance Sheet
    assets = [d for d in ledger.values() if d["Type"] == "Asset"]
    liabs = [d for d in ledger.values() if d["Type"] == "Liability"]
    equities = [d for d in ledger.values() if d["Type"] == "Equity"]
    revs = [d for d in ledger.values() if d["Type"] == "Revenue"]
    exps = [d for d in ledger.values() if d["Type"] == "Expense"]

    tot_assets = sum(a["ending"] for a in assets)
    tot_liab = sum(l["ending"] for l in liabs)
    net_income = sum(r["ending"] for r in revs) - sum(e["ending"] for e in exps)
    tot_eq = sum(e["ending"] for e in equities) + net_income

    bs_rows = []
    for a in assets:
        bs_rows.append({"Section": "Assets", "Account": a["Account"], "Amount": a["ending"]})
    bs_rows.append({"Section": "Total Assets", "Account": "", "Amount": tot_assets})
    for l in liabs:
        bs_rows.append({"Section": "Liabilities", "Account": l["Account"], "Amount": l["ending"]})
    for e in equities:
        bs_rows.append({"Section": "Owner's Equity", "Account": e["Account"], "Amount": e["ending"]})
    bs_rows.append({"Section": "Owner's Equity", "Account": "Net Income (Revenue - Expenses)", "Amount": net_income})
    bs_rows.append({"Section": "Total Liabilities & Equity", "Account": "", "Amount": tot_liab + tot_eq})
    bs_df = pd.DataFrame(bs_rows)

    return ledger, eq_df, t_df, tb_df, bs_df


def build_excel_bytes(eq_df, t_df, tb_df, bs_df) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        eq_df.to_excel(writer, sheet_name="Equation Analysis", index=False)
        t_df.to_excel(writer, sheet_name="T-Account Ledger", index=False)
        tb_df.to_excel(writer, sheet_name="Trial Balance", index=False)
        bs_df.to_excel(writer, sheet_name="Balance Sheet", index=False)
    return output.getvalue()


# --- UI LAYOUT ---
st.title("Accounting Statement Generator & Photo Scanner")

top_c1, top_c2, top_c3 = st.columns([1, 1, 2])
if top_c1.button("Load Sample Data", use_container_width=True):
    st.session_state.accounts = [
        {"Account": "Cash", "Type": "Asset", "Start Balance": 10000.0},
        {"Account": "Equipment", "Type": "Asset", "Start Balance": 5000.0},
        {"Account": "Accounts Payable", "Type": "Liability", "Start Balance": 3000.0},
        {"Account": "Owner's Capital", "Type": "Equity", "Start Balance": 12000.0},
        {"Account": "Service Revenue", "Type": "Revenue", "Start Balance": 0.0},
        {"Account": "Rent Expense", "Type": "Expense", "Start Balance": 0.0},
    ]
    st.session_state.transactions = [
        {"Date": "2026-11-01", "Description": "Client consulting payment", "Amount": 2500.0, "Debit": "Cash", "Credit": "Service Revenue"},
        {"Date": "2026-11-05", "Description": "Paid office rent", "Amount": 1200.0, "Debit": "Rent Expense", "Credit": "Cash"},
        {"Date": "2026-11-10", "Description": "Paid supplier invoice", "Amount": 1000.0, "Debit": "Accounts Payable", "Credit": "Cash"},
    ]
    st.rerun()

if top_c2.button("Reset Everything", use_container_width=True):
    st.session_state.accounts = []
    st.session_state.transactions = []
    st.session_state.ocr_accounts_draft = pd.DataFrame(columns=["Account", "Type", "Start Balance"])
    st.session_state.ocr_tx_draft = pd.DataFrame(columns=["Date", "Description", "Amount", "Debit", "Credit"])
    st.rerun()

st.divider()

left_col, right_col = st.columns([1.05, 1.35], gap="large")

with left_col:
    st.subheader("1. Starting Balances")
    acc_mode = st.radio("Input method:", ["Manual Entry", "Take / Upload Photo"], horizontal=True, key="acc_mode")

    if acc_mode == "Manual Entry":
        with st.form("manual_acc_form", clear_on_submit=True):
            c1, c2, c3 = st.columns([1.4, 1, 1])
            acc_name = c1.text_input("Account Name", placeholder="e.g., Cash")
            acc_type = c2.selectbox("Type", VALID_TYPES)
            acc_bal = c3.number_input("Start Balance ($)", step=100.0, value=0.0)
            if st.form_submit_button("Add Account", use_container_width=True):
                if acc_name.strip():
                    st.session_state.accounts.append({
                        "Account": acc_name.strip(),
                        "Type": acc_type,
                        "Start Balance": float(acc_bal),
                    })
                    st.rerun()
    else:
        acc_img = st.file_uploader("Upload or take a photo of starting balances", type=["png", "jpg", "jpeg"], key="acc_img")
        if acc_img and st.button("Scan Starting Balances Photo", use_container_width=True):
            with st.spinner("Reading accounts from photo..."):
                text = extract_text_from_image(acc_img)
                st.session_state.ocr_accounts_draft = parse_starting_balances_text(text)

        if not st.session_state.ocr_accounts_draft.empty:
            st.caption("Review or edit scanned accounts before adding:")
            edited_acc_df = st.data_editor(
                st.session_state.ocr_accounts_draft,
                num_rows="dynamic",
                use_container_width=True,
                column_config={"Type": st.column_config.SelectboxColumn("Type", options=VALID_TYPES)},
                key="acc_editor",
            )
            if st.button("Confirm & Add All Scanned Accounts", type="primary", use_container_width=True):
                for _, r in edited_acc_df.iterrows():
                    if str(r["Account"]).strip():
                        st.session_state.accounts.append({
                            "Account": str(r["Account"]).strip(),
                            "Type": r["Type"] if r["Type"] in VALID_TYPES else "Asset",
                            "Start Balance": float(r["Start Balance"] or 0),
                        })
                st.session_state.ocr_accounts_draft = pd.DataFrame(columns=["Account", "Type", "Start Balance"])
                st.rerun()

    if st.session_state.accounts:
        st.markdown("**Active Accounts (editable):**")
        updated_accs = st.data_editor(
            pd.DataFrame(st.session_state.accounts),
            num_rows="dynamic",
            use_container_width=True,
            column_config={"Type": st.column_config.SelectboxColumn("Type", options=VALID_TYPES)},
            key="active_accs_editor",
        )
        if st.button("Save Account Edits", use_container_width=True):
            st.session_state.accounts = updated_accs.dropna(subset=["Account"]).to_dict("records")
            st.rerun()

    st.divider()
    st.subheader("2. Transactions")
    acc_names = [a["Account"] for a in st.session_state.accounts]

    if not acc_names:
        st.info("Add at least two accounts above before recording transactions.")
    else:
        tx_mode = st.radio("Transaction input method:", ["Manual Entry", "Take / Upload Photo"], horizontal=True, key="tx_mode")

        if tx_mode == "Manual Entry":
            with st.form("manual_tx_form", clear_on_submit=True):
                r1c1, r1c2, r1c3 = st.columns([1, 1.6, 1])
                tx_date = r1c1.date_input("Date", value=date.today())
                tx_desc = r1c2.text_input("Description", placeholder="e.g., Bought supplies")
                tx_amt = r1c3.number_input("Amount ($)", min_value=0.01, step=10.0, value=100.0)

                r2c1, r2c2 = st.columns(2)
                tx_dr = r2c1.selectbox("Debit Account (+Asset/Exp)", acc_names)
                tx_cr = r2c2.selectbox("Credit Account (-Asset/Exp, +Liab/Eq/Rev)", acc_names, index=min(1, len(acc_names) - 1))

                if st.form_submit_button("Post Transaction", use_container_width=True):
                    if tx_dr == tx_cr:
                        st.error("Debit and Credit accounts must be different.")
                    else:
                        st.session_state.transactions.append({
                            "Date": str(tx_date),
                            "Description": tx_desc.strip() or "Transaction",
                            "Amount": float(tx_amt),
                            "Debit": tx_dr,
                            "Credit": tx_cr,
                        })
                        st.rerun()
        else:
            tx_img = st.file_uploader("Upload or take a photo of transactions", type=["png", "jpg", "jpeg"], key="tx_img")
            if tx_img and st.button("Scan Transactions Photo", use_container_width=True):
                with st.spinner("Detecting amounts and affected accounts..."):
                    text = extract_text_from_image(tx_img)
                    st.session_state.ocr_tx_draft = parse_transactions_text(text, st.session_state.accounts)

            if not st.session_state.ocr_tx_draft.empty:
                st.caption("Review detected amounts and affected Debit/Credit accounts:")
                edited_tx_df = st.data_editor(
                    st.session_state.ocr_tx_draft,
                    num_rows="dynamic",
                    use_container_width=True,
                    column_config={
                        "Debit": st.column_config.SelectboxColumn("Debit", options=acc_names),
                        "Credit": st.column_config.SelectboxColumn("Credit", options=acc_names),
                    },
                    key="tx_editor",
                )
                if st.button("Confirm & Post All Scanned Transactions", type="primary", use_container_width=True):
                    for _, r in edited_tx_df.iterrows():
                        if float(r["Amount"] or 0) > 0 and r["Debit"] != r["Credit"]:
                            st.session_state.transactions.append({
                                "Date": str(r["Date"]),
                                "Description": str(r["Description"]).strip() or "Scanned Transaction",
                                "Amount": float(r["Amount"]),
                                "Debit": r["Debit"],
                                "Credit": r["Credit"],
                            })
                    st.session_state.ocr_tx_draft = pd.DataFrame(columns=["Date", "Description", "Amount", "Debit", "Credit"])
                    st.rerun()

        if st.session_state.transactions:
            st.markdown("**Posted Journal Entries:**")
            st.dataframe(pd.DataFrame(st.session_state.transactions), use_container_width=True, hide_index=True)

with right_col:
    st.subheader("3. Financial Statements & Export")
    if not st.session_state.accounts:
        st.info("Your Equation Analysis Sheet, T-Account Ledgers, Trial Balance, and Balance Sheet will appear here once you add accounts.")
    else:
        ledger, eq_df, t_df, tb_df, bs_df = compute_statements(st.session_state.accounts, st.session_state.transactions)

        excel_bytes = build_excel_bytes(eq_df, t_df, tb_df, bs_df)
        st.download_button(
            label="Export All 4 Reports to Excel (.xlsx)",
            data=excel_bytes,
            file_name="Financial_Statements.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

        tab1, tab2, tab3, tab4 = st.tabs([
            "Equation Analysis",
            "T-Account Ledgers",
            "Trial Balance",
            "Balance Sheet",
        ])

        with tab1:
            st.markdown("#### Accounting Equation Analysis (`Assets = Liabilities + Equity + Rev - Exp`)")
            st.dataframe(eq_df, use_container_width=True, hide_index=True)

        with tab2:
            st.markdown("#### T-Account General Ledger")
            cols = st.columns(2)
            for idx, (name, data) in enumerate(ledger.items()):
                with cols[idx % 2]:
                    with st.container(border=True):
                        st.markdown(f"**{name}** ({data['Type']})")
                        dr_col, cr_col = st.columns(2)
                        dr_col.markdown("*Debit*")
                        for d in data["debits"]:
                            dr_col.write(f"{d['Ref']}: ${d['Amount']:,.2f}")
                        cr_col.markdown("*Credit*")
                        for c in data["credits"]:
                            cr_col.write(f"{c['Ref']}: ${c['Amount']:,.2f}")
                        side_tag = "Dr" if data["is_dr"] else "Cr"
                        st.caption(f"Ending Balance: **${data['ending']:,.2f} ({side_tag})**")

        with tab3:
            st.markdown("#### Trial Balance")
            st.dataframe(tb_df, use_container_width=True, hide_index=True)
            tot_dr = tb_df.iloc[-1]["Debit"]
            tot_cr = tb_df.iloc[-1]["Credit"]
            if abs(tot_dr - tot_cr) < 0.01:
                st.success(f"Trial Balance is in balance (${tot_dr:,.2f} = ${tot_cr:,.2f}).")
            else:
                st.error(f"Trial Balance is out of balance by ${abs(tot_dr - tot_cr):,.2f}.")

        with tab4:
            st.markdown("#### Balance Sheet")
            st.dataframe(bs_df, use_container_width=True, hide_index=True)
            tot_assets = bs_df.loc[bs_df["Section"] == "Total Assets", "Amount"].values[0]
            tot_le = bs_df.loc[bs_df["Section"] == "Total Liabilities & Equity", "Amount"].values[0]
            if abs(tot_assets - tot_le) < 0.01:
                st.success(f"Balance Sheet is balanced (${tot_assets:,.2f} = ${tot_le:,.2f}).")
            else:
                st.error(f"Balance Sheet is off by ${abs(tot_assets - tot_le):,.2f} (check starting balances).")
