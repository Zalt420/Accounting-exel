import io
import re
from datetime import date
import pandas as pd
import streamlit as st
from PIL import Image, ImageEnhance, ImageOps
import pytesseract
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Accounting Statement Generator", layout="wide")

DEBIT_NORMAL = {"Asset", "Expense"}
VALID_TYPES = ["Asset", "Liability", "Equity", "Revenue", "Expense"]

if "business_name" not in st.session_state:
    st.session_state.business_name = "Accounting Business"
if "statement_date" not in st.session_state:
    st.session_state.statement_date = str(date.today())
if "accounts" not in st.session_state:
    st.session_state.accounts = []
if "transactions" not in st.session_state:
    st.session_state.transactions = []
if "ocr_accounts_draft" not in st.session_state:
    st.session_state.ocr_accounts_draft = pd.DataFrame(columns=["Account", "Type", "Start Balance"])
if "ocr_tx_draft" not in st.session_state:
    st.session_state.ocr_tx_draft = pd.DataFrame(columns=["Date", "Description", "Amount", "Debit", "Credit"])
if "last_acc_ocr_raw" not in st.session_state:
    st.session_state.last_acc_ocr_raw = ""
if "last_tx_ocr_raw" not in st.session_state:
    st.session_state.last_tx_ocr_raw = ""


def preprocess_for_ocr(img: Image.Image) -> Image.Image:
    img = ImageOps.exif_transpose(img).convert("L")
    w, h = img.size
    if max(w, h) < 1800:
        scale = 1800 / max(w, h)
        img = img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)
    img = ImageEnhance.Contrast(img).enhance(1.8)
    img = ImageEnhance.Sharpness(img).enhance(1.5)
    img = img.point(lambda x: 255 if x > 155 else 0)
    return img


def extract_text_from_image(uploaded_file) -> str:
    raw_img = Image.open(uploaded_file)
    processed = preprocess_for_ocr(raw_img)
    txt = pytesseract.image_to_string(processed, config="--psm 6")
    if not txt.strip():
        txt = pytesseract.image_to_string(ImageOps.exif_transpose(raw_img), config="--psm 6")
    return txt


def clean_ocr_number(token: str) -> float | None:
    s = token.strip()
    s = re.sub(r"[OoQ]", "0", s)
    s = re.sub(r"[Il|]", "1", s)
    s = s.replace("$", "").replace(",", "").strip()
    s = re.sub(r"[^0-9.\-]", "", s)
    if not s or s in {"-", ".", "-."}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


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
    normalized = re.sub(r"(?im)^\s*(?:bullet|•|\*|-)\s+", "", raw_text)
    chunks = re.split(r"[\n;]+|,(?=\s*[A-Za-z][^,:\n]*\s*[:\-|])", normalized)
    type_pattern = r"(?:Asset|Liability|Equity|Revenue|Expense)"

    for chunk in chunks:
        line = chunk.strip(" \t\r\n,;")
        if not line:
            continue

        m_full = re.match(
            rf"^(?P<name>.+?)\s*[:|\-]\s*(?P<type>{type_pattern})\s*[:|\-]\s*(?P<amt>[\$OoQIl|0-9,.\s\-]+)$",
            line,
            re.IGNORECASE,
        )
        m_simple = re.match(
            r"^(?P<name>[A-Za-z][A-Za-z0-9 &/().'-]*?)\s*[:|\-]?\s*(?P<amt>\$[\sOoQIl|0-9,.]+|\d[\d,.\s]*)$",
            line,
        )

        name_part = ""
        explicit_type = None
        amt_token = ""

        if m_full:
            name_part = m_full.group("name").strip(" :|-,\t")
            raw_t = m_full.group("type").strip().lower()
            explicit_type = next((t for t in VALID_TYPES if t.lower() == raw_t), None)
            amt_token = m_full.group("amt").strip()
        elif m_simple:
            name_part = m_simple.group("name").strip(" :|-,\t")
            amt_token = m_simple.group("amt").strip()
            for t in VALID_TYPES:
                if re.search(rf"\b{t}\b", name_part, re.IGNORECASE):
                    explicit_type = t
                    name_part = re.sub(rf"\s*[:|\-]?\s*\b{t}\b\s*[:|\-]?\s*", " ", name_part, flags=re.IGNORECASE).strip(" :|-,\t")
                    break
        else:
            m_tail = re.search(r"([\$OoQIl|0-9][\$OoQIl|0-9,.]*)\s*$", line)
            if not m_tail:
                continue
            amt_token = m_tail.group(1)
            name_part = line[: m_tail.start()].strip(" :|-,\t")
            for t in VALID_TYPES:
                if re.search(rf"\b{t}\b", name_part, re.IGNORECASE):
                    explicit_type = t
                    name_part = re.sub(rf"\s*[:|\-]?\s*\b{t}\b\s*[:|\-]?\s*", " ", name_part, flags=re.IGNORECASE).strip(" :|-,\t")
                    break

        balance = clean_ocr_number(amt_token)
        if balance is None or not name_part:
            continue

        name_part = re.sub(r"^\s*(?:bullet|•|\*|-)\s*", "", name_part, flags=re.IGNORECASE).strip(" :|-,\t")
        if not name_part:
            continue

        acc_type = explicit_type if explicit_type else guess_account_type(name_part)
        rows.append({"Account": name_part, "Type": acc_type, "Start Balance": float(balance)})

    return pd.DataFrame(rows, columns=["Account", "Type", "Start Balance"])


def find_account(accounts: list[dict], keywords: list[str], allowed_types: set[str] | None = None, exclude_keywords: list[str] | None = None) -> str | None:
    for kw in keywords:
        for acc in accounts:
            if allowed_types and acc["Type"] not in allowed_types:
                continue
            name_low = acc["Account"].lower()
            if exclude_keywords and any(ex in name_low for ex in exclude_keywords):
                continue
            if kw in name_low:
                return acc["Account"]
    return None


def infer_debit_credit(line: str, accounts: list[dict]) -> tuple[str, str]:
    low = line.lower()
    names = [a["Account"] for a in accounts]
    if not names:
        return "", ""

    cash_acc = (
        find_account(accounts, ["cash", "bank", "checking"], {"Asset"})
        or find_account(accounts, [], {"Asset"}, exclude_keywords=["inventory", "receivable", "equipment", "case"])
        or names[0]
    )
    ap_acc = find_account(accounts, ["payable"], {"Liability"}) or find_account(accounts, [], {"Liability"}) or names[-1]
    ar_acc = find_account(accounts, ["receivable"], {"Asset"}) or cash_acc
    inv_acc = find_account(accounts, ["inventory", "merchandise", "stock", "cards"], {"Asset"}, exclude_keywords=["cash"])
    rev_acc = find_account(accounts, ["revenue", "sales", "service", "income"], {"Revenue"}) or find_account(accounts, [], {"Revenue"}) or names[-1]
    exp_acc = find_account(accounts, ["expense", "rent", "supplies", "utilities", "wage", "salary"], {"Expense"}) or find_account(accounts, [], {"Expense"}) or names[-1]
    eq_acc = find_account(accounts, ["capital", "equity", "owner"], {"Equity"}) or find_account(accounts, [], {"Equity"}) or names[-1]

    if re.search(r"\b(paid|pay)\b", low) and re.search(r"\b(supplier|payable|owed|balance|debt|loan|invoice)\b", low):
        return ap_acc, cash_acc

    if re.search(r"\b(sold|received|earned|collected|revenue|client|billed)\b", low):
        on_account = bool(re.search(r"\b(on account|receivable|billed|credit)\b", low))
        debit = ar_acc if on_account else cash_acc
        return debit, rev_acc

    if re.search(r"\b(bought|purchased|acquired)\b", low) and re.search(r"\b(inventory|booster|box|bundle|merchandise|stock)\b", low):
        on_credit = bool(re.search(r"\b(on account|credit|payable|later)\b", low))
        debit = inv_acc or exp_acc
        credit = ap_acc if on_credit else cash_acc
        return debit, credit

    if re.search(r"\b(paid|bought|purchased|rent|rental|table|shipping|mailers|sleeves|utilities|wage|salary|expense|fee)\b", low):
        on_credit = bool(re.search(r"\b(on account|credit|payable|later)\b", low))
        specific_exp = None
        if re.search(r"\b(table|booth|rent|rental)\b", low):
            specific_exp = find_account(accounts, ["table", "rent", "booth"], {"Expense"})
        elif re.search(r"\b(shipping|mailer|sleeve|supplies|postage)\b", low):
            specific_exp = find_account(accounts, ["shipping", "mailer", "sleeve", "supplies"], {"Expense"})
        debit = specific_exp or exp_acc
        credit = ap_acc if on_credit else cash_acc
        return debit, credit

    if re.search(r"\b(invested|capital|owner)\b", low):
        return cash_acc, eq_acc

    return cash_acc, rev_acc


def parse_transactions_text(raw_text: str, accounts: list[dict]) -> pd.DataFrame:
    rows = []
    seen_keys = set()
    default_date = str(date.today())

    filtered_lines = []
    skip_sub_bullet = False
    for raw_line in raw_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        if re.match(r"^\d+[.)]\s+", line):
            skip_sub_bullet = False
            line = re.split(r"(?:[©oO•*\-]\s*)?Expected\s+check\s*:", line, maxsplit=1, flags=re.IGNORECASE)[0].strip()
            filtered_lines.append(line)
            continue

        if re.match(r"^(?:[©oO•*\-]\s*)?(?:Expected\s+check|Debit\b|Credit\b|\(Debit)", line, re.IGNORECASE):
            skip_sub_bullet = True
            continue

        if skip_sub_bullet:
            continue

        line = re.split(r"(?:[©oO•*\-]\s*)?Expected\s+check\s*:", line, maxsplit=1, flags=re.IGNORECASE)[0].strip()
        if filtered_lines:
            filtered_lines[-1] = f"{filtered_lines[-1]} {line}"
        else:
            filtered_lines.append(line)

    for line in filtered_lines:
        cleaned = re.sub(r"^\d+[.)]\s+", "", line).strip()
        if not cleaned:
            continue

        dollar_matches = re.findall(r"\$\s*[\dOoQIl|,]+(?:\.\d{1,2})?", cleaned)
        matches = dollar_matches if dollar_matches else re.findall(r"\b[\dOoQIl|,]+(?:\.\d{1,2})?\b", cleaned)
        nums = [n for n in (clean_ocr_number(m) for m in matches) if n is not None and n > 0]
        if not nums:
            continue

        amount = float(nums[0])
        dedup_key = (re.sub(r"\W+", "", cleaned.lower())[:50], amount)
        if dedup_key in seen_keys:
            continue
        seen_keys.add(dedup_key)

        debit, credit = infer_debit_credit(cleaned, accounts)
        rows.append({
            "Date": default_date,
            "Description": cleaned[:90],
            "Amount": amount,
            "Debit": debit,
            "Credit": credit,
        })

    return pd.DataFrame(rows, columns=["Date", "Description", "Amount", "Debit", "Credit"])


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

    running = {a["Account"]: float(a["Start Balance"]) for a in accounts}
    eq_rows = []

    def totals_for(bal_map):
        assets = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Asset")
        liab = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Liability")
        eq = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Equity")
        rev = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Revenue")
        exp = sum(bal_map[a["Account"]] for a in accounts if a["Type"] == "Expense")
        net_eq = eq + rev - exp
        zero_proof = round(assets - (liab + net_eq), 2)
        return assets, liab, net_eq, zero_proof

    a0, l0, e0, zp0 = totals_for(running)
    eq_rows.append({"Row": "Beginning", **running, "Total Assets": a0, "Total Liabilities": l0, "Total Equity": e0, "Zero Proof": zp0})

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

        ai, li, ei, zpi = totals_for(running)
        eq_rows.append({"Row": f"Transaction {idx} ({tx['Description']})", **deltas, "Total Assets": ai, "Total Liabilities": li, "Total Equity": ei, "Zero Proof": zpi})

    af, lf, ef, zpf = totals_for(running)
    eq_rows.append({"Row": "Ending", **running, "Total Assets": af, "Total Liabilities": lf, "Total Equity": ef, "Zero Proof": zpf})
    eq_df = pd.DataFrame(eq_rows)

    tb_rows = []
    for name, data in ledger.items():
        end_val = data["ending"]
        dr_val = end_val if (data["is_dr"] and end_val >= 0) else (abs(end_val) if (not data["is_dr"] and end_val < 0) else 0.0)
        cr_val = end_val if (not data["is_dr"] and end_val >= 0) else (abs(end_val) if (data["is_dr"] and end_val < 0) else 0.0)
        tb_rows.append({"Account": name, "Type": data["Type"], "Debits": dr_val, "Credits": cr_val})
    tb_df = pd.DataFrame(tb_rows)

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
    bs_rows.append({"Section": "Total Liabilities", "Account": "", "Amount": tot_liab})
    for e in equities:
        bs_rows.append({"Section": "Owner's Equity", "Account": e["Account"], "Amount": e["ending"]})
    bs_rows.append({"Section": "Owner's Equity", "Account": "Net Income (Rev - Exp)", "Amount": net_income})
    bs_rows.append({"Section": "Total Liabilities & Equity", "Account": "", "Amount": tot_liab + tot_eq})
    bs_df = pd.DataFrame(bs_rows)

    return ledger, eq_df, tb_df, bs_df


def build_formatted_excel(biz_name: str, stmt_date: str, accounts: list[dict], ledger: dict, eq_df: pd.DataFrame, tb_df: pd.DataFrame, bs_df: pd.DataFrame) -> bytes:
    wb = Workbook()

    font_title = Font(name="Calibri", size=12, bold=True)
    font_sub = Font(name="Calibri", size=10, italic=True)
    font_bold = Font(name="Calibri", size=10, bold=True)
    font_reg = Font(name="Calibri", size=10)

    fill_asset = PatternFill("solid", fgColor="9BC2E6")
    fill_asset_light = PatternFill("solid", fgColor="D9E1F2")
    fill_liab = PatternFill("solid", fgColor="F4B084")
    fill_liab_light = PatternFill("solid", fgColor="FCE4D6")
    fill_eq = PatternFill("solid", fgColor="C6E0B4")
    fill_eq_light = PatternFill("solid", fgColor="E2EFDA")
    fill_total = PatternFill("solid", fgColor="EDEDED")

    thin_side = Side(style="thin", color="808080")
    med_top = Side(style="thin", color="000000")
    double_bot = Side(style="double", color="000000")
    single_bot = Side(style="thin", color="000000")

    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(top=med_top, bottom=double_bot, left=thin_side, right=thin_side)
    subtotal_border = Border(top=med_top, bottom=single_bot)
    double_under = Border(bottom=double_bot)

    num_fmt = "#,##0.00"
    curr_fmt = "$#,##0.00"

    ws_eq = wb.active
    ws_eq.title = "Equation Analysis Sheet"
    ws_eq["A1"] = biz_name
    ws_eq["A1"].font = font_title
    ws_eq["A2"] = "Accounting Equation Analysis"
    ws_eq["A2"].font = font_sub
    ws_eq["A3"] = stmt_date
    ws_eq["A3"].font = font_sub

    asset_accs = [a["Account"] for a in accounts if a["Type"] == "Asset"]
    liab_accs = [a["Account"] for a in accounts if a["Type"] == "Liability"]
    eq_accs = [a["Account"] for a in accounts if a["Type"] in {"Equity", "Revenue", "Expense"}]

    col_idx = 2
    if asset_accs:
        start_c = col_idx
        for name in asset_accs:
            c = ws_eq.cell(row=6, column=col_idx, value=name)
            c.font = font_bold
            c.fill = fill_asset_light
            c.alignment = Alignment(horizontal="center")
            c.border = grid_border
            col_idx += 1
        ws_eq.merge_cells(start_row=5, start_column=start_c, end_row=5, end_column=col_idx - 1)
        g = ws_eq.cell(row=5, column=start_c, value="ASSETS")
        g.font = font_bold
        g.fill = fill_asset
        g.alignment = Alignment(horizontal="center")

    tot_a_col = col_idx
    ws_eq.cell(row=6, column=tot_a_col, value="Total Assets").font = font_bold
    ws_eq.cell(row=6, column=tot_a_col).fill = fill_asset
    ws_eq.cell(row=6, column=tot_a_col).alignment = Alignment(horizontal="center")
    ws_eq.cell(row=6, column=tot_a_col).border = grid_border
    col_idx += 1

    if liab_accs:
        start_c = col_idx
        for name in liab_accs:
            c = ws_eq.cell(row=6, column=col_idx, value=name)
            c.font = font_bold
            c.fill = fill_liab_light
            c.alignment = Alignment(horizontal="center")
            c.border = grid_border
            col_idx += 1
        ws_eq.merge_cells(start_row=5, start_column=start_c, end_row=5, end_column=col_idx - 1)
        g = ws_eq.cell(row=5, column=start_c, value="LIABILITIES")
        g.font = font_bold
        g.fill = fill_liab
        g.alignment = Alignment(horizontal="center")

    tot_l_col = col_idx
    ws_eq.cell(row=6, column=tot_l_col, value="Total Liabilities").font = font_bold
    ws_eq.cell(row=6, column=tot_l_col).fill = fill_liab
    ws_eq.cell(row=6, column=tot_l_col).alignment = Alignment(horizontal="center")
    ws_eq.cell(row=6, column=tot_l_col).border = grid_border
    col_idx += 1

    if eq_accs:
        start_c = col_idx
        for name in eq_accs:
            c = ws_eq.cell(row=6, column=col_idx, value=name)
            c.font = font_bold
            c.fill = fill_eq_light
            c.alignment = Alignment(horizontal="center")
            c.border = grid_border
            col_idx += 1
        ws_eq.merge_cells(start_row=5, start_column=start_c, end_row=5, end_column=col_idx - 1)
        g = ws_eq.cell(row=5, column=start_c, value="OWNER'S EQUITY")
        g.font = font_bold
        g.fill = fill_eq
        g.alignment = Alignment(horizontal="center")

    tot_e_col = col_idx
    ws_eq.cell(row=6, column=tot_e_col, value="Total Equity").font = font_bold
    ws_eq.cell(row=6, column=tot_e_col).fill = fill_eq
    ws_eq.cell(row=6, column=tot_e_col).alignment = Alignment(horizontal="center")
    ws_eq.cell(row=6, column=tot_e_col).border = grid_border
    col_idx += 1

    zp_col = col_idx
    ws_eq.cell(row=6, column=zp_col, value="Zero Proof").font = font_bold
    ws_eq.cell(row=6, column=zp_col).alignment = Alignment(horizontal="center")
    ws_eq.cell(row=6, column=zp_col).border = grid_border

    tot_a_col_ltr = get_column_letter(tot_a_col)
    tot_l_col_ltr = get_column_letter(tot_l_col)
    tot_e_col_ltr = get_column_letter(tot_e_col)

    eq_row_nums = []
    for r_offset, (_, row_data) in enumerate(eq_df.iterrows()):
        r_num = 7 + r_offset
        eq_row_nums.append(r_num)
        is_beg = r_offset == 0
        is_end = r_offset == len(eq_df) - 1
        is_summary = is_beg or is_end

        lbl_cell = ws_eq.cell(row=r_num, column=1, value=row_data["Row"])
        lbl_cell.font = font_bold if is_summary else font_reg
        lbl_cell.border = total_border if is_end else grid_border
        if is_summary:
            lbl_cell.fill = fill_total

        for c_i in range(2, zp_col + 1):
            col_ltr = get_column_letter(c_i)
            cell = ws_eq.cell(row=r_num, column=c_i)
            cell.number_format = num_fmt
            cell.font = font_bold if is_summary else font_reg
            cell.border = total_border if is_end else grid_border
            if is_summary:
                cell.fill = fill_total

            if c_i == tot_a_col:
                if asset_accs:
                    a_start = get_column_letter(2)
                    a_end = get_column_letter(tot_a_col - 1)
                    cell.value = f"=SUM({a_start}{r_num}:{a_end}{r_num})" if is_beg else f"={tot_a_col_ltr}{r_num-1}+SUM({a_start}{r_num}:{a_end}{r_num})"
                else:
                    cell.value = 0
            elif c_i == tot_l_col:
                if liab_accs:
                    l_start = get_column_letter(tot_a_col + 1)
                    l_end = get_column_letter(tot_l_col - 1)
                    cell.value = f"=SUM({l_start}{r_num}:{l_end}{r_num})" if is_beg else f"={tot_l_col_ltr}{r_num-1}+SUM({l_start}{r_num}:{l_end}{r_num})"
                else:
                    cell.value = 0
            elif c_i == tot_e_col:
                if eq_accs:
                    e_start = get_column_letter(tot_l_col + 1)
                    e_end = get_column_letter(tot_e_col - 1)
                    cell.value = f"=SUM({e_start}{r_num}:{e_end}{r_num})" if is_beg else f"={tot_e_col_ltr}{r_num-1}+SUM({e_start}{r_num}:{e_end}{r_num})"
                else:
                    cell.value = 0
            elif c_i == zp_col:
                cell.value = f"={tot_a_col_ltr}{r_num}-({tot_l_col_ltr}{r_num}+{tot_e_col_ltr}{r_num})"
            else:
                acc_name = ws_eq.cell(row=6, column=c_i).value
                val = float(row_data.get(acc_name, 0.0) or 0.0)
                if is_beg:
                    cell.value = val
                else:
                    cell.value = f"={col_ltr}{r_num-1}+{val}" if val != 0 else f"={col_ltr}{r_num-1}"

    end_row_num = eq_row_nums[-1] if eq_row_nums else 7
    v_start = end_row_num + 2
    ws_eq.cell(row=v_start, column=2, value="Fundamental Accounting Equation Verification").font = font_bold
    ws_eq.cell(row=v_start + 1, column=2, value="Assets").font = font_bold
    ws_eq.cell(row=v_start + 1, column=3, value="+").font = font_bold
    ws_eq.cell(row=v_start + 1, column=4, value="Liabilities").font = font_bold
    ws_eq.cell(row=v_start + 1, column=5, value="+").font = font_bold
    ws_eq.cell(row=v_start + 1, column=6, value="Equity").font = font_bold

    for col_i, ref_ltr in [(2, tot_a_col_ltr), (4, tot_l_col_ltr), (6, tot_e_col_ltr)]:
        c1 = ws_eq.cell(row=v_start + 2, column=col_i, value=f"={ref_ltr}{end_row_num}")
        c1.number_format = curr_fmt
        c2 = ws_eq.cell(row=v_start + 3, column=col_i, value=f"={ref_ltr}{end_row_num}")
        c2.number_format = curr_fmt
        c2.border = double_under
    ws_eq.cell(row=v_start + 2, column=3, value="+")
    ws_eq.cell(row=v_start + 2, column=5, value="+")
    ws_eq.cell(row=v_start + 3, column=3, value="=")
    ws_eq.cell(row=v_start + 3, column=5, value="=")

    ws_t = wb.create_sheet("T-Account Ledger")
    ws_t["A1"] = biz_name
    ws_t["A1"].font = font_title
    ws_t["H1"] = stmt_date
    ws_t["H1"].font = font_bold

    def write_t_section(banner_text, banner_fill, items, start_row):
        if not items:
            return start_row
        ws_t.merge_cells(start_row=start_row, start_column=2, end_row=start_row, end_column=10)
        b_cell = ws_t.cell(row=start_row, column=2, value=banner_text)
        b_cell.font = font_bold
        b_cell.fill = banner_fill
        b_cell.alignment = Alignment(horizontal="center")

        cur_r = start_row + 2
        slots_per_row = 3
        for idx_i, acc_obj in enumerate(items):
            slot = idx_i % slots_per_row
            if slot == 0 and idx_i > 0:
                cur_r += 10
            base_c = 2 + slot * 3

            title_c = ws_t.cell(row=cur_r, column=base_c, value=acc_obj["Account"])
            ws_t.merge_cells(start_row=cur_r, start_column=base_c, end_row=cur_r, end_column=base_c + 1)
            title_c.font = font_bold
            title_c.alignment = Alignment(horizontal="center")

            dr_hdr = ws_t.cell(row=cur_r + 1, column=base_c, value="Dr")
            cr_hdr = ws_t.cell(row=cur_r + 1, column=base_c + 1, value="Cr")
            dr_hdr.font = font_bold
            cr_hdr.font = font_bold
            dr_hdr.alignment = Alignment(horizontal="center")
            cr_hdr.alignment = Alignment(horizontal="center")
            dr_hdr.border = Border(bottom=med_top, right=med_top)
            cr_hdr.border = Border(bottom=med_top, left=med_top)

            debits = acc_obj["debits"]
            credits = acc_obj["credits"]
            max_len = max(len(debits), len(credits), 1)

            for k in range(max_len):
                r_k = cur_r + 2 + k
                lc = ws_t.cell(row=r_k, column=base_c)
                rc = ws_t.cell(row=r_k, column=base_c + 1)
                lc.border = Border(right=med_top)
                rc.border = Border(left=med_top)
                if k < len(debits):
                    lc.value = debits[k]["Amount"]
                    lc.number_format = num_fmt
                if k < len(credits):
                    rc.value = credits[k]["Amount"]
                    rc.number_format = num_fmt

            tot_r = cur_r + 2 + max_len + 1
            dr_col_ltr = get_column_letter(base_c)
            cr_col_ltr = get_column_letter(base_c + 1)
            dr_sum_cell = ws_t.cell(row=tot_r, column=base_c, value=f"=SUM({dr_col_ltr}{cur_r+2}:{dr_col_ltr}{tot_r-1})")
            cr_sum_cell = ws_t.cell(row=tot_r, column=base_c + 1, value=f"=SUM({cr_col_ltr}{cur_r+2}:{cr_col_ltr}{tot_r-1})")
            dr_sum_cell.number_format = num_fmt
            cr_sum_cell.number_format = num_fmt
            dr_sum_cell.font = font_bold
            cr_sum_cell.font = font_bold
            dr_sum_cell.border = Border(top=med_top, bottom=double_bot)
            cr_sum_cell.border = Border(top=med_top, bottom=double_bot)

        return cur_r + 10

    asset_objs = [d for d in ledger.values() if d["Type"] == "Asset"]
    liab_eq_objs = [d for d in ledger.values() if d["Type"] in {"Liability", "Equity", "Revenue", "Expense"}]

    next_r = write_t_section("ASSETS", fill_asset, asset_objs, 3)
    write_t_section("LIABILITIES AND EQUITY", fill_liab, liab_eq_objs, next_r + 1)

    ws_tb = wb.create_sheet("Trial Balance")
    ws_tb["C2"] = biz_name
    ws_tb["C2"].font = font_title
    ws_tb["C2"].alignment = Alignment(horizontal="center")
    ws_tb["C3"] = "Trial Balance"
    ws_tb["C3"].font = font_bold
    ws_tb["C3"].alignment = Alignment(horizontal="center")
    ws_tb["C4"] = stmt_date
    ws_tb["C4"].font = font_reg
    ws_tb["C4"].alignment = Alignment(horizontal="center")

    ws_tb["D6"] = "Debits"
    ws_tb["E6"] = "Credits"
    ws_tb["D6"].font = font_bold
    ws_tb["E6"].font = font_bold
    ws_tb["D6"].alignment = Alignment(horizontal="right")
    ws_tb["E6"].alignment = Alignment(horizontal="right")
    ws_tb["D6"].border = Border(bottom=med_top)
    ws_tb["E6"].border = Border(bottom=med_top)

    tb_start = 7
    for idx_t, (_, r_t) in enumerate(tb_df.iterrows()):
        rn = tb_start + idx_t
        ws_tb.cell(row=rn, column=2, value=r_t["Account"]).font = font_reg
        dc = ws_tb.cell(row=rn, column=4, value=float(r_t["Debits"]) if float(r_t["Debits"]) > 0 else None)
        cc = ws_tb.cell(row=rn, column=5, value=float(r_t["Credits"]) if float(r_t["Credits"]) > 0 else None)
        dc.number_format = num_fmt
        cc.number_format = num_fmt

    tb_end = tb_start + len(tb_df) - 1
    tb_tot_row = tb_end + 1
    d_tot = ws_tb.cell(row=tb_tot_row, column=4, value=f"=SUM(D{tb_start}:D{tb_end})")
    c_tot = ws_tb.cell(row=tb_tot_row, column=5, value=f"=SUM(E{tb_start}:E{tb_end})")
    d_tot.number_format = num_fmt
    c_tot.number_format = num_fmt
    d_tot.font = font_bold
    c_tot.font = font_bold
    d_tot.border = Border(top=med_top, bottom=double_bot)
    c_tot.border = Border(top=med_top, bottom=double_bot)

    ws_bs = wb.create_sheet("Balance Sheet")
    ws_bs["C1"] = biz_name
    ws_bs["C1"].font = font_title
    ws_bs["C1"].alignment = Alignment(horizontal="center")
    ws_bs["C2"] = "Balance Sheet"
    ws_bs["C2"].font = font_bold
    ws_bs["C2"].alignment = Alignment(horizontal="center")
    ws_bs["C3"] = stmt_date
    ws_bs["C3"].font = font_reg
    ws_bs["C3"].alignment = Alignment(horizontal="center")

    ws_bs["B5"] = "Assets"
    ws_bs["B5"].font = font_bold
    r_a = 6
    asset_start_r = r_a
    for a_obj in asset_objs:
        ws_bs.cell(row=r_a, column=2, value=a_obj["Account"]).font = font_reg
        val_c = ws_bs.cell(row=r_a, column=5, value=float(a_obj["ending"]))
        val_c.number_format = curr_fmt if r_a == asset_start_r else num_fmt
        r_a += 1

    ws_bs["G5"] = "Liabilities"
    ws_bs["G5"].font = font_bold
    r_l = 6
    liab_objs = [d for d in ledger.values() if d["Type"] == "Liability"]
    liab_start_r = r_l
    for l_obj in liab_objs:
        ws_bs.cell(row=r_l, column=7, value=l_obj["Account"]).font = font_reg
        val_c = ws_bs.cell(row=r_l, column=9, value=float(l_obj["ending"]))
        val_c.number_format = curr_fmt if r_l == liab_start_r else num_fmt
        r_l += 1

    ws_bs.cell(row=r_l, column=7, value="Total Liabilities").font = font_bold
    tot_l_cell = ws_bs.cell(row=r_l, column=9, value=f"=SUM(I{liab_start_r}:I{r_l-1})" if liab_objs else 0)
    tot_l_cell.number_format = curr_fmt
    tot_l_cell.font = font_bold
    tot_l_cell.border = subtotal_border

    r_e = r_l + 2
    ws_bs.cell(row=r_e, column=7, value="Owner's Equity").font = font_bold
    r_e += 1
    eq_start_r = r_e
    eq_only_objs = [d for d in ledger.values() if d["Type"] == "Equity"]
    for e_obj in eq_only_objs:
        ws_bs.cell(row=r_e, column=7, value=e_obj["Account"]).font = font_reg
        val_c = ws_bs.cell(row=r_e, column=9, value=float(e_obj["ending"]))
        val_c.number_format = num_fmt
        r_e += 1

    net_inc_val = float(bs_df.loc[bs_df["Account"] == "Net Income (Rev - Exp)", "Amount"].values[0]) if not bs_df.empty else 0.0
    ws_bs.cell(row=r_e, column=7, value="Net Income (Rev - Exp)").font = font_reg
    ni_c = ws_bs.cell(row=r_e, column=9, value=net_inc_val)
    ni_c.number_format = num_fmt
    eq_end_r = r_e

    bottom_r = max(r_a + 1, eq_end_r + 1)
    ws_bs.cell(row=bottom_r, column=2, value="Total Assets").font = font_bold
    ta_cell = ws_bs.cell(row=bottom_r, column=5, value=f"=SUM(E{asset_start_r}:E{r_a-1})" if asset_objs else 0)
    ta_cell.number_format = curr_fmt
    ta_cell.font = font_bold
    ta_cell.border = total_border

    ws_bs.cell(row=bottom_r, column=7, value="Total Liabilities and Equity").font = font_bold
    tle_cell = ws_bs.cell(row=bottom_r, column=9, value=f"=I{r_l}+SUM(I{eq_start_r}:I{eq_end_r})")
    tle_cell.number_format = curr_fmt
    tle_cell.font = font_bold
    tle_cell.border = total_border

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or "")
                if not val_str.startswith("="):
                    max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


st.title("Accounting Statement Generator & Photo Scanner")

meta1, meta2, b1, b2 = st.columns([1.4, 1, 1, 1])
st.session_state.business_name = meta1.text_input("Business Name", value=st.session_state.business_name)
st.session_state.statement_date = meta2.text_input("Statement Date", value=st.session_state.statement_date)

if b1.button("Load Sample Data", use_container_width=True):
    st.session_state.business_name = "Trading Card & Collectibles Co."
    st.session_state.statement_date = "November 30, 2026"
    st.session_state.accounts = [
        {"Account": "Cash", "Type": "Asset", "Start Balance": 4500.0},
        {"Account": "Card Inventory", "Type": "Asset", "Start Balance": 8200.0},
        {"Account": "Display Cases", "Type": "Asset", "Start Balance": 1800.0},
        {"Account": "Accounts Payable", "Type": "Liability", "Start Balance": 2100.0},
        {"Account": "Owner's Capital", "Type": "Equity", "Start Balance": 12400.0},
        {"Account": "Card Sales Revenue", "Type": "Revenue", "Start Balance": 0.0},
        {"Account": "Shipping & Supplies Expense", "Type": "Expense", "Start Balance": 0.0},
        {"Account": "Table Rental Expense", "Type": "Expense", "Start Balance": 0.0},
    ]
    st.session_state.transactions = [
        {"Date": "2026-11-02", "Description": "Sold vintage cards for cash", "Amount": 650.0, "Debit": "Cash", "Credit": "Card Sales Revenue"},
        {"Date": "2026-11-06", "Description": "Paid for shipping supplies", "Amount": 220.0, "Debit": "Shipping & Supplies Expense", "Credit": "Cash"},
        {"Date": "2026-11-10", "Description": "Bought booster box bundle on account", "Amount": 480.0, "Debit": "Card Inventory", "Credit": "Accounts Payable"},
        {"Date": "2026-11-15", "Description": "Paid supplier balance", "Amount": 600.0, "Debit": "Accounts Payable", "Credit": "Cash"},
        {"Date": "2026-11-20", "Description": "Paid card show table fee", "Amount": 150.0, "Debit": "Table Rental Expense", "Credit": "Cash"},
        {"Date": "2026-11-25", "Description": "Sold graded cards for cash", "Amount": 900.0, "Debit": "Cash", "Credit": "Card Sales Revenue"},
    ]
    st.rerun()

if b2.button("Reset Everything", use_container_width=True):
    st.session_state.accounts = []
    st.session_state.transactions = []
    st.session_state.ocr_accounts_draft = pd.DataFrame(columns=["Account", "Type", "Start Balance"])
    st.session_state.ocr_tx_draft = pd.DataFrame(columns=["Date", "Description", "Amount", "Debit", "Credit"])
    st.session_state.last_acc_ocr_raw = ""
    st.session_state.last_tx_ocr_raw = ""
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
                    st.session_state.accounts.append({"Account": acc_name.strip(), "Type": acc_type, "Start Balance": float(acc_bal)})
                    st.rerun()
    else:
        acc_img = st.file_uploader("Upload or take a photo of starting balances", type=["png", "jpg", "jpeg"], key="acc_img")
        if acc_img and st.button("Scan Starting Balances Photo", use_container_width=True):
            with st.spinner("Reading accounts from photo..."):
                text = extract_text_from_image(acc_img)
                st.session_state.last_acc_ocr_raw = text
                st.session_state.ocr_accounts_draft = parse_starting_balances_text(text)

        if st.session_state.last_acc_ocr_raw:
            with st.expander("Raw OCR Text Read from Photo"):
                st.text(st.session_state.last_acc_ocr_raw)

        if not st.session_state.ocr_accounts_draft.empty:
            edited_acc_df = st.data_editor(
                st.session_state.ocr_accounts_draft,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Account": st.column_config.TextColumn("Account"),
                    "Type": st.column_config.SelectboxColumn("Type", options=VALID_TYPES),
                    "Start Balance": st.column_config.NumberColumn("Start Balance", format="$%.2f"),
                },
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
            column_config={
                "Account": st.column_config.TextColumn("Account"),
                "Type": st.column_config.SelectboxColumn("Type", options=VALID_TYPES),
                "Start Balance": st.column_config.NumberColumn("Start Balance", format="$%.2f"),
            },
            key="active_accs_editor",
        )
        if st.button("Save Account Edits", use_container_width=True):
            st.session_state.accounts = updated_accs.dropna(subset=["Account"]).to_dict("records")
            st.rerun()

    st.divider()
    st.subheader("2. Transactions")
    acc_names = [a["Account"] for a in st.session_state.accounts]

    if not acc_names:
        st.info("Add accounts above before recording transactions.")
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
            tx_imgs = st.file_uploader(
                "Upload or take one or more photos of transactions",
                type=["png", "jpg", "jpeg"],
                accept_multiple_files=True,
                key="tx_imgs",
            )
            if tx_imgs and st.button("Scan Transactions Photo(s)", use_container_width=True):
                with st.spinner("Detecting amounts and affected accounts..."):
                    combined_text = "\n".join(extract_text_from_image(f) for f in tx_imgs)
                    st.session_state.last_tx_ocr_raw = combined_text
                    st.session_state.ocr_tx_draft = parse_transactions_text(combined_text, st.session_state.accounts)

            if st.session_state.last_tx_ocr_raw:
                with st.expander("Raw OCR Text Read from Photo"):
                    st.text(st.session_state.last_tx_ocr_raw)

            if not st.session_state.ocr_tx_draft.empty:
                edited_tx_df = st.data_editor(
                    st.session_state.ocr_tx_draft,
                    num_rows="dynamic",
                    use_container_width=True,
                    column_config={
                        "Amount": st.column_config.NumberColumn("Amount", format="$%.2f"),
                        "Debit": st.column_config.SelectboxColumn("Debit", options=acc_names),
                        "Credit": st.column_config.SelectboxColumn("Credit", options=acc_names),
                    },
                    key="tx_editor",
                )
                if st.button("Confirm & Post All Scanned Transactions", type="primary", use_container_width=True):
                    st.session_state.transactions = []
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
    st.subheader("3. Statements & Formatted Excel Export")
    if not st.session_state.accounts:
        st.info("Add accounts to view your statements and export to Excel.")
    else:
        ledger, eq_df, tb_df, bs_df = compute_statements(st.session_state.accounts, st.session_state.transactions)

        excel_bytes = build_formatted_excel(
            st.session_state.business_name,
            st.session_state.statement_date,
            st.session_state.accounts,
            ledger,
            eq_df,
            tb_df,
            bs_df,
        )
        st.download_button(
            label="Export Formatted Workbook (.xlsx)",
            data=excel_bytes,
            file_name="accounting.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

        tab1, tab2, tab3, tab4 = st.tabs(["Equation Analysis Sheet", "T-Account Ledger", "Trial Balance", "Balance Sheet"])

        with tab1:
            st.markdown(f"**{st.session_state.business_name}** — *Equation Analysis Sheet* ({st.session_state.statement_date})")
            st.dataframe(eq_df, use_container_width=True, hide_index=True)

        with tab2:
            st.markdown(f"**{st.session_state.business_name}** — *T-Account Ledger* ({st.session_state.statement_date})")
            cols = st.columns(3)
            for idx, (name, data) in enumerate(ledger.items()):
                with cols[idx % 3]:
                    with st.container(border=True):
                        st.markdown(f"<div style='text-align:center'><b>{name}</b></div>", unsafe_allow_html=True)
                        c_dr, c_cr = st.columns(2)
                        c_dr.caption("Dr")
                        for d in data["debits"]:
                            c_dr.write(f"{d['Amount']:,.2f}")
                        c_cr.caption("Cr")
                        for c in data["credits"]:
                            c_cr.write(f"{c['Amount']:,.2f}")
                        dr_tot = sum(x["Amount"] for x in data["debits"])
                        cr_tot = sum(x["Amount"] for x in data["credits"])
                        st.markdown(f"**Dr:** ${dr_tot:,.2f} | **Cr:** ${cr_tot:,.2f}")

        with tab3:
            st.markdown(f"**{st.session_state.business_name}** — *Trial Balance* ({st.session_state.statement_date})")
            tot_row = pd.DataFrame([{"Account": "", "Type": "", "Debits": tb_df["Debits"].sum(), "Credits": tb_df["Credits"].sum()}])
            st.dataframe(pd.concat([tb_df, tot_row], ignore_index=True), use_container_width=True, hide_index=True)

        with tab4:
            st.markdown(f"**{st.session_state.business_name}** — *Balance Sheet* ({st.session_state.statement_date})")
            l_bs, r_bs = st.columns(2)
            with l_bs:
                st.markdown("**Assets**")
                for a_obj in [d for d in ledger.values() if d["Type"] == "Asset"]:
                    st.write(f"{a_obj['Account']}: **${a_obj['ending']:,.2f}**")
                tot_a = sum(d["ending"] for d in ledger.values() if d["Type"] == "Asset")
                st.markdown(f"**Total Assets: ${tot_a:,.2f}**")
            with r_bs:
                st.markdown("**Liabilities**")
                for l_obj in [d for d in ledger.values() if d["Type"] == "Liability"]:
                    st.write(f"{l_obj['Account']}: **${l_obj['ending']:,.2f}**")
                tot_l = sum(d["ending"] for d in ledger.values() if d["Type"] == "Liability")
                st.markdown(f"**Total Liabilities: ${tot_l:,.2f}**")
                st.markdown("**Owner's Equity**")
                for e_obj in [d for d in ledger.values() if d["Type"] == "Equity"]:
                    st.write(f"{e_obj['Account']}: **${e_obj['ending']:,.2f}**")
                net_inc = (
                    sum(d["ending"] for d in ledger.values() if d["Type"] == "Revenue")
                    - sum(d["ending"] for d in ledger.values() if d["Type"] == "Expense")
                )
                st.write(f"Net Income (Rev - Exp): **${net_inc:,.2f}**")
                tot_eq = sum(d["ending"] for d in ledger.values() if d["Type"] == "Equity") + net_inc
                st.markdown(f"**Total Liabilities and Equity: ${tot_l + tot_eq:,.2f}**")
