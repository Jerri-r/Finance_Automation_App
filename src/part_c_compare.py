import html
import json
import os
import smtplib
import time
import urllib.error
import urllib.request
from email.message import EmailMessage

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# =============================================================================================
# 1. SETTINGS
# =============================================================================================

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

AMOUNT_TOLERANCE = 1.00
DAYS_TOLERANCE = 3

COLS = ["account_code", "amount_original", "amount_usd", "currency", "department_code",
        "document_no", "due_date", "input_tax_usd", "invoice_no", "line_no",
        "outstanding_amount_usd", "posting_date", "supplier_id", "supplier_name"]
STATUS_COLS = ["amount_b_usd", "diff_usd", "match_status", "reconcile_note"]

AMOUNT_MISMATCH = "Amount Mismatch"
MISSING_IN_A = "Missing in System A"
MISSING_IN_B = "Missing in System B"
DATE_GAP = "No Invoice: Date Gap > 3 Days"
NOT_COMPLETED = "Reconciliation Not Completed"
ADVICE = {
    AMOUNT_MISMATCH: "Amounts differ by {diff:.2f} USD; please check the original invoice "
                     "and correct the wrong entry",
    MISSING_IN_A: "Branch system A has no such record; please check whether it was missed "
                  "and add it",
    MISSING_IN_B: "HQ system B has no such record; please check whether it was missed "
                  "and add it",
    DATE_GAP: "Same supplier and amount but posted {days} days apart; please confirm "
              "whether this is the same transaction",
}

DIFF_COLUMN_WIDTHS = {
    "Error Type": 26, "Invoice No.": 14, "Supplier": 24, "A Amount (USD)": 16,
    "B Amount (USD)": 16, "Difference (USD)": 16, "Suggested Action": 60,
    "Suggested By": 13, "Accountant Confirmation": 26,
}
DIFF_COLS = list(DIFF_COLUMN_WIDTHS)


# =============================================================================================
# 2. MAIN FUNCTION
# =============================================================================================

def compare_two_tables(std_a_path="temp/standardized_A.csv",
                       std_b_path="temp/standardized_B.csv",
                       master_csv_path="temp/reconciled_master.csv",
                       diff_excel_path="output/discrepancy_list.xlsx",
                       email_config_path="config/email_settings.json",
                       ai_config_path="config/ai_settings.json") -> dict:
    """Reconcile A against B, write the master file and discrepancy list, return the result."""
    std_a_path, std_b_path, master_csv_path, diff_excel_path, email_config_path, \
        ai_config_path = [os.path.join(ROOT, p) for p in (
            std_a_path, std_b_path, master_csv_path, diff_excel_path,
            email_config_path, ai_config_path)]

    # Step 1: read both tables
    try:
        table_a, table_b = _load_table(std_a_path), _load_table(std_b_path)
    except Exception as e:
        return _fail(f"Reconciliation failed: {e}", master_csv_path, diff_excel_path)

    # Step 2: match them
    ledger = Ledger()
    _match_with_invoice(table_a, table_b, ledger)
    _match_without_invoice(table_a, table_b, ledger)
    discrepancies = ledger.discrepancies
    error_count = len(discrepancies)

    # Step 3: AI advice, then write the files
    ai_used, ai_info = (ai_suggestions(discrepancies, ai_config_path)
                        if error_count else (False, ""))
    try:
        os.makedirs(os.path.dirname(master_csv_path) or ".", exist_ok=True)
        pd.DataFrame(ledger.master_rows)[COLS + STATUS_COLS].to_csv(
            master_csv_path, index=False, encoding="utf-8-sig", float_format="%.2f")
        if error_count:
            _save_excel(discrepancies, diff_excel_path)
        elif os.path.exists(diff_excel_path):
            os.remove(diff_excel_path)
    except OSError:
        return _fail("Reconciliation failed: output file is in use (open in Excel?). "
                     "Please close it and try again.", master_csv_path, diff_excel_path)

    # Step 4: email Accounting
    email_sent, email_info = (send_discrepancy_email(diff_excel_path, discrepancies,
                                                     email_config_path)
                              if error_count else (False, ""))

    if error_count:
        message = " ".join(filter(None, [
            f"Found {error_count} discrepancies! A discrepancy list has been generated "
            f"for Accounting to review.", ai_info, email_info]))
    else:
        message = f"All {ledger.transactions} transactions matched. Ready to generate the reports."
    return _result(error_count == 0, ledger.transactions, error_count, master_csv_path,
                   diff_excel_path if error_count else "", message,
                   email_sent=email_sent, ai_used=ai_used)


def _result(all_matched, total, errors, master_path, diff_path, message,
            error_message="", email_sent=False, ai_used=False):
    """Build the return value agreed in the team handbook."""
    return {"isAllMatched": all_matched, "totalCount": total, "errorCount": errors,
            "masterCsvPath": master_path, "diffExcelPath": diff_path, "message": message,
            "errorMessage": error_message, "emailSent": email_sent, "aiUsed": ai_used}


def _fail(message, master_path, diff_path):
    """Reconciliation could not be done: remove the old master file, explain why in the list."""
    try:
        if os.path.exists(master_path):
            os.remove(master_path)
    except OSError:
        pass
    try:
        _save_excel([{"Error Type": NOT_COMPLETED, "Invoice No.": "-", "Supplier": "-",
                      "Suggested Action": message}], diff_path)
    except OSError:
        diff_path = ""
    return _result(False, 0, 0, "", diff_path, message, error_message=message)


# =============================================================================================
# 3. MATCHING
# =============================================================================================

def _load_table(path):
    """Read a standardized CSV (as text, so IDs like 000123 keep their zeros)."""
    table = pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    missing = [c for c in COLS if c not in table.columns]
    if missing:
        raise ValueError(f"{path} is missing columns: {', '.join(missing)}")
    table["invoice_no"] = table["invoice_no"].str.strip()
    table["amount_usd"] = pd.to_numeric(table["amount_usd"]).round(2)
    table["date"] = pd.to_datetime(table["posting_date"], format="%Y-%m-%d")
    return table


def _amounts_match(amount_a, amount_b):
    """True if the two amounts differ by at most the tolerance."""
    return abs(amount_a - amount_b) <= AMOUNT_TOLERANCE + 1e-9


class Ledger:
    """Collects the master-file rows and the discrepancy list while the tables are matched."""

    def __init__(self):
        self.master_rows = []
        self.discrepancies = []
        self.transactions = 0

    def matched(self, rows, amount_a, amount_b, note):
        """Record one matched transaction."""
        self._add(rows, amount_a, amount_b, note, error_type=None)

    def discrepancy(self, rows, amount_a, amount_b, error_type, note=None, days=None):
        """Record one transaction with a problem; the note defaults to the error type."""
        self._add(rows, amount_a, amount_b, note or error_type, error_type, days)

    def _add(self, rows, amount_a, amount_b, note, error_type, days=None):
        """Write the transaction to the master file (B amount and diff on its first line only)."""
        self.transactions += 1
        diff = round(amount_a - amount_b, 2)
        for i, (_, line) in enumerate(rows.iterrows()):
            first = i == 0
            self.master_rows.append({
                **line.to_dict(),
                "amount_b_usd": amount_b if first else 0.0,
                "diff_usd": diff if first else 0.0,
                "match_status": "DISCREPANCY" if error_type else "MATCHED",
                "reconcile_note": note})
        if error_type:
            self.discrepancies.append({
                "Error Type": error_type,
                "Invoice No.": rows["invoice_no"].iloc[0] or "(none)",
                "Supplier": rows["supplier_name"].iloc[0],
                "A Amount (USD)": amount_a, "B Amount (USD)": amount_b, "Difference (USD)": diff,
                "Suggested Action": ADVICE[error_type].format(diff=abs(diff), days=days),
                "Suggested By": "Rule", "Accountant Confirmation": "",
                "ai_context": {"posting_date_a": rows["posting_date"].iloc[0],
                               "system_note": note}})


def _match_with_invoice(table_a, table_b, ledger):
    """Match records by invoice no. + supplier; split lines are summed first."""
    key = ["invoice_no", "supplier_id"]
    groups_b = dict(list(table_b[table_b["invoice_no"] != ""].groupby(key, sort=False)))

    for group_key, group_a in table_a[table_a["invoice_no"] != ""].groupby(key, sort=False):
        amount_a = round(group_a["amount_usd"].sum(), 2)
        group_b = groups_b.pop(group_key, None)
        if group_b is None:
            ledger.discrepancy(group_a, amount_a, 0.0, MISSING_IN_B)
            continue
        amount_b = round(group_b["amount_usd"].sum(), 2)
        if not _amounts_match(amount_a, amount_b):
            ledger.discrepancy(group_a, amount_a, amount_b, AMOUNT_MISMATCH)
        elif len(group_a) + len(group_b) > 2:
            ledger.matched(group_a, amount_a, amount_b, "Split lines summed and matched")
        else:
            ledger.matched(group_a, amount_a, amount_b, "Matched on invoice no. + supplier")

    for group_b in groups_b.values():
        _record_only_in_b(group_b, ledger)


def _match_without_invoice(table_a, table_b, ledger):
    """Match records without invoice no.: same supplier + amount, closest posting date."""
    unused_b = table_b[table_b["invoice_no"] == ""]

    for index_a, row_a in table_a[table_a["invoice_no"] == ""].iterrows():
        one_row_a = table_a.loc[[index_a]]
        amount_a = row_a["amount_usd"]
        candidates = unused_b[(unused_b["supplier_id"] == row_a["supplier_id"])
                              & unused_b["amount_usd"].apply(_amounts_match, args=(amount_a,))]
        if candidates.empty:
            ledger.discrepancy(one_row_a, amount_a, 0.0, MISSING_IN_B)
            continue

        days_apart = (candidates["date"] - row_a["date"]).abs().dt.days
        best_b, days = days_apart.idxmin(), int(days_apart.min())
        unused_b = unused_b.drop(best_b)
        amount_b = table_b.at[best_b, "amount_usd"]
        if days <= DAYS_TOLERANCE:
            ledger.matched(one_row_a, amount_a, amount_b,
                           f"Matched without invoice no. (dates {days} day(s) apart)")
        else:
            ledger.discrepancy(one_row_a, amount_a, amount_b, DATE_GAP,
                               note=f"No invoice no., dates {days} days apart", days=days)

    for index_b in unused_b.index:
        _record_only_in_b(table_b.loc[[index_b]], ledger)


def _record_only_in_b(rows_b, ledger):
    """Record a transaction found only in table B (A amount 0, "C-IT" becomes "IT")."""
    amount_b = round(rows_b["amount_usd"].sum(), 2)
    rows_b = rows_b.assign(
        amount_usd=0.0,
        department_code=rows_b["department_code"].str.replace(r"^C-", "", regex=True))
    ledger.discrepancy(rows_b, 0.0, amount_b, MISSING_IN_A)


# =============================================================================================
# 4. EXCEL
# =============================================================================================

def _save_excel(rows, path):
    """Write the discrepancy list as a formatted Excel sheet."""
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    col = {name: i for i, name in enumerate(DIFF_COLS)}
    line = Side(style="thin", color="BFBFBF")
    box = Border(left=line, right=line, top=line, bottom=line)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(rows, columns=DIFF_COLS).to_excel(
            writer, index=False, sheet_name="Discrepancy List")
        sheet = writer.sheets["Discrepancy List"]

        for name, width in DIFF_COLUMN_WIDTHS.items():
            sheet.column_dimensions[get_column_letter(col[name] + 1)].width = width

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = box
        sheet.row_dimensions[1].height = 28

        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.border = box
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            row[col["Error Type"]].font = Font(bold=True, color="C00000")
            row[col["A Amount (USD)"]].number_format = "#,##0.00"
            row[col["B Amount (USD)"]].number_format = "#,##0.00"
            row[col["Difference (USD)"]].number_format = "+#,##0.00;-#,##0.00;0.00"
            row[col["Suggested By"]].alignment = Alignment(horizontal="center",
                                                           vertical="center")
            row[col["Suggested By"]].font = Font(italic=True, color="6B7280")
            row[col["Accountant Confirmation"]].fill = PatternFill("solid", fgColor="FFF2CC")

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.page_setup.orientation = "landscape"
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0


# =============================================================================================
# 5. AI
# =============================================================================================

AI_SYSTEM_PROMPT = (
    "You are a senior accounts-payable reconciliation specialist. For each discrepancy between "
    "a branch ledger (system A, originally EUR converted to USD) and the HQ ledger (system B, "
    "USD), write ONE concrete next action for the accountant, max 35 words. Name the most likely "
    "cause (e.g. data-entry error, FX conversion, timing/cut-off, unrecorded invoice, duplicate) "
    "based only on the facts given; do not invent document numbers or facts. Reply with JSON "
    'only: {"suggestions": ["...", "..."]} in the same order as the input.')
RETRY_HTTP_CODES = (429, 500, 502, 503, 504)


def ai_suggestions(discrepancies, config_path="config/ai_settings.json"):
    """Replace the rule-based advice with AI-written advice; keep the rules if anything fails."""
    if not os.path.exists(config_path):
        return False, ""
    try:
        with open(config_path, encoding="utf-8") as f:
            cfg = json.load(f)
        facts = [{"error_type": d["Error Type"], "invoice_no": d["Invoice No."],
                  "supplier": d["Supplier"], "amount_a_usd": d["A Amount (USD)"],
                  "amount_b_usd": d["B Amount (USD)"], "difference_usd": d["Difference (USD)"],
                  **d.get("ai_context", {})}
                 for d in discrepancies]
        reply, model = _ask_ai_with_fallback(cfg, facts)

        reply = reply[reply.find("{"): reply.rfind("}") + 1]
        tips = json.loads(reply)["suggestions"]
        if len(tips) != len(discrepancies) or not all(isinstance(t, str) and t.strip()
                                                      for t in tips):
            raise ValueError("AI reply did not match the discrepancy list")
        for d, tip in zip(discrepancies, tips):
            d["Suggested Action"], d["Suggested By"] = tip.strip(), "AI"
        return True, f"AI suggestions added ({model})."

    except urllib.error.HTTPError as e:
        try:
            reason = json.loads(e.read())["error"]["message"][:160]
        except Exception:
            reason = e.reason
        return False, f"AI suggestions skipped (HTTP {e.code}: {reason}); rule-based advice used."
    except Exception as e:
        return False, f"AI suggestions skipped ({type(e).__name__}: {e}); rule-based advice used."


def _ask_ai_with_fallback(cfg, facts):
    """Try the main model, then the backup model, retrying once when the server is busy."""
    models = [cfg["model"]] + ([cfg["backup_model"]] if cfg.get("backup_model") else [])
    last_error = None
    for model in models:
        for wait in (0, 3):
            time.sleep(wait)
            try:
                return _ask_ai(cfg, model, facts), model
            except urllib.error.HTTPError as e:
                last_error = e
                if e.code == 404:
                    break
                if e.code not in RETRY_HTTP_CODES:
                    raise
            except TimeoutError as e:
                last_error = e
                break
    raise last_error


def _ask_ai(cfg, model, facts):
    """Send one request to an OpenAI-compatible chat API and return the reply text."""
    key = os.environ.get("AI_API_KEY") or cfg.get("api_key", "")
    body = {"model": model,
            "messages": [{"role": "system", "content": AI_SYSTEM_PROMPT},
                         {"role": "user", "content": json.dumps(facts, ensure_ascii=False)}]}
    if cfg.get("reasoning_effort"):
        body["reasoning_effort"] = cfg["reasoning_effort"]
    request = urllib.request.Request(
        cfg["base_url"].rstrip("/") + "/chat/completions",
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"})
    with urllib.request.urlopen(request, timeout=int(cfg.get("timeout", 60))) as response:
        return json.loads(response.read())["choices"][0]["message"]["content"]


# =============================================================================================
# 6. EMAIL
# =============================================================================================

def send_discrepancy_email(diff_path, discrepancies, config_path="config/email_settings.json"):
    """Email the discrepancy list to Accounting; a failure never stops the reconciliation."""
    if not os.path.exists(config_path):
        return False, f"Email not sent: {config_path} not found."
    try:
        with open(config_path, encoding="utf-8") as f:
            cfg = json.load(f)
        to = cfg["to"] if isinstance(cfg["to"], list) else [cfg["to"]]
        count = len(discrepancies)
        affected = sum(abs(d["Difference (USD)"]) for d in discrepancies)
        attachment = os.path.basename(diff_path)

        msg = EmailMessage()
        msg["Subject"] = f"[Action Required] {count} reconciliation discrepancies to review"
        msg["From"], msg["To"] = cfg["sender"], ", ".join(to)
        if cfg.get("cc"):
            msg["Cc"] = ", ".join(cfg["cc"]) if isinstance(cfg["cc"], list) else cfg["cc"]
        msg.set_content(
            f"Dear Accounting team,\n\n"
            f"The automated reconciliation between branch system A and HQ system B found "
            f"{count} discrepancies (total amount affected: ${affected:,.2f}).\n\n"
            f"Please open the attached {attachment}, check each item against the source "
            f"invoice, fill in the 'Accountant Confirmation' column, and re-run the "
            f"reconciliation after corrections.\n\n"
            f"This email was sent automatically by the Finance Automation App.")
        msg.add_alternative(_email_html(count, affected, attachment), subtype="html")
        with open(diff_path, "rb") as f:
            msg.add_attachment(f.read(), maintype="application",
                               subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               filename=attachment)

        host, port = cfg["smtp_host"], int(cfg.get("smtp_port", 587))
        if port == 465:
            server = smtplib.SMTP_SSL(host, port, timeout=20)
        else:
            server = smtplib.SMTP(host, port, timeout=20)
            server.starttls()
        with server:
            password = os.environ.get("SMTP_PASSWORD") or cfg.get("password", "")
            server.login(cfg.get("username", cfg["sender"]), password)
            server.send_message(msg)
        return True, f"Emailed to {', '.join(to)}."
    except Exception as e:
        return False, f"Email failed: {e}"


def _email_html(count, affected, attachment):
    """Build the HTML email body."""
    return f"""\
<div style="background:#F3F4F6;padding:24px;font-family:Segoe UI,Helvetica,Arial,sans-serif">
 <div style="max-width:600px;margin:auto;background:#fff;border-radius:8px;overflow:hidden">
  <div style="background:#1F4E78;color:#fff;padding:18px 24px">
   <div style="font-size:12px;opacity:.8;letter-spacing:1px">FINANCE AUTOMATION APP</div>
   <div style="font-size:20px;font-weight:bold;margin-top:4px">Reconciliation Discrepancy Alert</div>
  </div>
  <div style="padding:22px 24px;color:#111827;font-size:14px;line-height:1.6">
   <p style="margin:0 0 14px">Dear Accounting team,</p>
   <p style="margin:0 0 18px">The automated reconciliation between <b>branch system A</b> and
      <b>HQ system B</b> found issues that need your review.</p>
   <table style="width:100%;border-collapse:collapse;margin-bottom:22px"><tr>
    <td style="background:#FEF2F2;border-left:4px solid #C00000;padding:10px 14px">
     <div style="font-size:12px;color:#6B7280">Discrepancies</div>
     <div style="font-size:22px;font-weight:bold;color:#C00000">{count}</div></td>
    <td style="width:12px"></td>
    <td style="background:#FFFBEB;border-left:4px solid #B45309;padding:10px 14px">
     <div style="font-size:12px;color:#6B7280">Total amount affected</div>
     <div style="font-size:22px;font-weight:bold;color:#B45309">${affected:,.2f}</div></td>
   </tr></table>
   <p style="margin:0 0 6px;font-weight:bold">Next steps</p>
   <ol style="margin:0 0 18px;padding-left:20px">
    <li>Open the attached <b>{html.escape(attachment)}</b>: each item has a suggested action.</li>
    <li>Check each item against the source invoice and fill in the
        <span style="background:#FFF2CC;padding:1px 4px">Accountant Confirmation</span> column.</li>
    <li>Correct the records, then re-run the reconciliation in the app.</li>
   </ol>
  </div>
  <div style="background:#F9FAFB;color:#9CA3AF;font-size:11px;padding:12px 24px">
   This email was sent automatically by the Finance Automation App. Please do not reply.</div>
 </div>
</div>"""


if __name__ == "__main__":
    print(compare_two_tables())
