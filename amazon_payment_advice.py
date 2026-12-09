"""Read-only Amazon payment advice, based on the latest source workbook.

One output row per transaction. ERP document values are references, not
allocations; they must not be totalled across repeated transaction rows.
"""
from collections import defaultdict
import re

import pandas as pd

SHEETS = {"Electronics": "Electronics-Transactions", "COD": "Cod-Transactions"}


def norm(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def text(value):
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def number(value):
    if pd.isna(value):
        return None
    raw = str(value).strip().replace(",", "").replace("₹", "")
    if raw.startswith("(") and raw.endswith(")"):
        raw = "-" + raw[1:-1]
    parsed = pd.to_numeric(raw, errors="coerce")
    return None if pd.isna(parsed) else float(parsed)


def col(frame, *aliases, required=False):
    lookup = {norm(c): c for c in frame.columns}
    for alias in aliases:
        if norm(alias) in lookup:
            return lookup[norm(alias)]
    if required:
        raise ValueError("Missing column: " + " / ".join(aliases))
    return None


ORDER = ("order id", "amazon order id", "order no", "amazon order number", "order number", "merchant order id")
TYPE = ("type", "transaction type", "transaction category", "event type")
AMOUNT = ("total", "transaction total", "transaction amount", "net amount", "settlement amount", "payment amount", "payment received", "rece amount", "amount")
SKU = ("sku", "merchant sku", "seller sku", "item sku")


def read_transactions(xl, sheet):
    matches = [s for s in xl.sheet_names if norm(s) == norm(sheet)]
    if len(matches) != 1:
        raise ValueError(f"Expected one sheet named {sheet}; found {len(matches)}.")
    # Amazon CSV exports can include explanatory rows above the header.
    preview = pd.read_excel(xl, sheet_name=matches[0], header=None, nrows=35)
    for i, row in preview.iterrows():
        names = {norm(v) for v in row if pd.notna(v)}
        if all(names.intersection(map(norm, group)) for group in (ORDER, TYPE, AMOUNT)):
            frame = pd.read_excel(xl, sheet_name=matches[0], header=i, dtype=object)
            frame = frame.dropna(how="all").copy()
            return frame, i + 2
    raise ValueError(f"{sheet}: could not identify Order ID, transaction type and total/amount columns. Check the sheet headers.")


def documents(sales):
    oid = col(sales, "Po Number", "PO Number", *ORDER, required=True)
    doc = col(sales, "Invoice No", "Invoice Number", "Document No", required=True)
    amount = col(sales, "Item Price", "Line Amount", "Gross Amount", required=True)
    event = col(sales, "Sale/Return", "Document Type", required=True)
    sku = col(sales, "Merchant SKU", "SKU", "Product/Item No", "Item No")
    qty = col(sales, "Quantity", "Qty")
    index = defaultdict(list)
    for _, r in sales.iterrows():
        key = text(r[oid])
        if not key:
            continue
        kind = norm(r[event])
        if "return" in kind or "credit" in kind or kind in ("cn", "creditmemo"):
            kind = "Refund"
        elif kind in ("sale", "sales", "invoice", "salesinvoice"):
            kind = "Order"
        else:
            continue
        index[(key, kind)].append((text(r[doc]), number(r[amount]),
                                   text(r[sku]) if sku is not None else "",
                                   number(r[qty]) if qty is not None else None))
    return index


def related_claims(reimbursements):
    index = defaultdict(list)
    if reimbursements.empty:
        return index
    oid = col(reimbursements, *ORDER, required=True)
    amt = col(reimbursements, "Reimbursement Amount", "amount-total", "amount total", required=True)
    reason = col(reimbursements, "Reason")
    for _, r in reimbursements.iterrows():
        key, value = text(r[oid]), number(r[amt])
        if key and value is not None and value != 0:
            index[key].append((value, text(r[reason]) if reason is not None else ""))
    return index


def classify(value, detail=""):
    typ = norm(value)
    context = norm(text(value) + " " + text(detail))
    if typ in ("safet", "safetclaim", "safetclaimreimbursement") or "safetclaim" in context:
        return "SAFE-T Claim"
    if "reimburse" in typ or (typ in ("adjustment", "adjust", "other") and "reimburse" in context):
        return "Reimbursement"
    if "adjust" in typ or "refundreversal" in typ:
        return "Adjustment"
    if typ in ("order", "orderpayment", "payment", "sale", "shipment", "ordercharge"):
        return "Order"
    if typ in ("refund", "orderrefund", "return", "chargeback", "refundpayment"):
        return "Refund"
    return "Other"


def related_payment_events(payments):
    """Reference only: never add Payments sheet amounts to transaction totals."""
    index = defaultdict(list)
    if payments is None or payments.empty:
        return index
    oid = col(payments, *ORDER)
    typ = col(payments, *TYPE)
    amt = col(payments, "total", "transaction total", "transaction amount",
              "Rece Amount", "Payment Received", "amount")
    status = col(payments, "Transaction Status")
    detail = col(payments, "description", "reason", "transaction description")
    if oid is None or typ is None:
        return index
    for _, r in payments.iterrows():
        key = text(r[oid])
        if not key:
            continue
        if status is not None and norm(text(r[status])) not in ("released", "settled", "completed"):
            continue
        kind = classify(r[typ], r[detail] if detail is not None else "")
        if kind not in ("Adjustment", "SAFE-T Claim", "Reimbursement"):
            continue
        value = number(r[amt]) if amt is not None else None
        index[key].append((kind, value))
    return index


ADDED = ["Advice Source Row", "Advice Transaction Category", "Advice Transaction Amount",
         "Invoice Number", "Invoice Amount", "CN Number", "CN Amount",
         "Document Amount Breakdown", "Discrepancy / Remarks", "Needs Review"]


def build_advice(transactions, sales, reimbursements=None, first_row=2, payments=None):
    oid = col(transactions, *ORDER, required=True)
    typ = col(transactions, *TYPE, required=True)
    amt = col(transactions, *AMOUNT, required=True)
    sku = col(transactions, *SKU)
    qty = col(transactions, "quantity", "qty")
    status = col(transactions, "transaction status", "payment status")
    description = col(transactions, "description", "reason", "transaction description")
    docs = documents(sales)
    claims = related_claims(reimbursements if reimbursements is not None else pd.DataFrame())
    events = related_payment_events(payments)
    # Preserve all source columns and do not overwrite original fields.
    source = transactions.copy()
    reserved = {norm(c) for c in ADDED}
    source.columns = [f"Source {c}" if norm(c) in reserved else c for c in source.columns]
    rows = []
    for idx, r in transactions.iterrows():
        key = text(r[oid])
        value = number(r[amt])
        kind = classify(r[typ], r[description] if description is not None else "")
        remarks = []
        review = False
        inv_no = cn_no = breakdown = ""
        inv_amt = cn_amt = None
        if value is None:
            remarks.append("Discrepancy: transaction amount missing or invalid")
            review = True
        if kind in ("Order", "Refund"):
            label = "Invoice" if kind == "Order" else "Credit Note"
            matches = docs.get((key, kind), []) if key else []
            if sku is not None and text(r[sku]) and matches:
                exact = [m for m in matches if m[2] and m[2].casefold() == text(r[sku]).casefold()]
                if exact:
                    matches = exact
                elif any(m[2] for m in matches):
                    remarks.append("Order-level reference only: SKU not matched")
                    review = True
            if not matches:
                remarks.append(f"Discrepancy: {label} missing" if key else "Discrepancy: Order ID missing")
                review = True
            else:
                amounts = defaultdict(list)
                for ref, price, _, _ in matches:
                    if ref:
                        amounts[ref].append(price)
                if any(not m[0] for m in matches):
                    remarks.append(f"Discrepancy: {label} number missing on Sales line")
                    review = True
                if any(m[1] is None for m in matches):
                    remarks.append(f"Discrepancy: {label} amount missing or invalid")
                    review = True
                refs = " | ".join(amounts)
                total = (abs(sum(m[1] for m in matches)) if all(m[0] and m[1] is not None for m in matches) else None)
                breakdown = " | ".join(
                    f"{ref}: " + (f"{abs(sum(vals)):,.2f}" if all(v is not None for v in vals) else "amount missing")
                    for ref, vals in amounts.items())
                if kind == "Order":
                    inv_no, inv_amt = refs, total
                else:
                    cn_no, cn_amt = refs, total
                if len(amounts) > 1:
                    remarks.append("Multiple ERP documents; combined reference, allocation not confirmed")
                    review = True
                if qty is not None and number(r[qty]) is not None:
                    doc_qty = [m[3] for m in matches]
                    if all(q is not None for q in doc_qty):
                        if abs(abs(number(r[qty])) - abs(sum(doc_qty))) > 0.000001:
                            remarks.append("Discrepancy: transaction and ERP reference quantities differ")
                            review = True
        elif kind in ("SAFE-T Claim", "Reimbursement", "Adjustment"):
            direction = "Received" if value is not None and value > 0 else "Debit" if value is not None and value < 0 else "Zero / amount unavailable"
            remarks.append(f"{kind} {direction}" + (f": {value:,.2f}" if value is not None else ""))
            if description is not None and text(r[description]):
                remarks.append(text(r[description]))
        else:
            remarks.append("Review: other transaction type: " + (text(r[typ]) or "missing"))
            review = True
        if status is not None and norm(text(r[status])) not in ("", "released", "settled", "completed"):
            remarks.append("Transaction status: " + text(r[status]))
            review = True
        if key and key in claims:
            values = claims[key]
            amount = sum(v for v, _ in values)
            reasons = " | ".join(dict.fromkeys(reason for _, reason in values if reason))
            remarks.append(f"Related Reimbursement sheet (order-level reference, not additional receipt): {amount:,.2f}" + (f" ({reasons})" if reasons else ""))
        if key and key in events:
            for event in dict.fromkeys(event for event, _ in events[key]):
                values = [v for e, v in events[key] if e == event]
                reference = f"{sum(values):,.2f}" if all(v is not None for v in values) else "amount unavailable"
                remarks.append(f"Related Payments sheet {event} (reference only): {reference}")
        if not remarks:
            remarks.append("ERP document matched")
        rows.append([first_row + int(idx), kind, value, inv_no, inv_amt, cn_no, cn_amt,
                     breakdown, "; ".join(remarks), review])
    extra = pd.DataFrame(rows, columns=ADDED, index=transactions.index)
    # Document reference values repeat on multiple rows by design; make this explicit.
    if not extra.empty:
        for field in ("Invoice Number", "CN Number"):
            repeated = extra[field].ne("") & extra[field].duplicated(keep=False)
            extra.loc[repeated, "Discrepancy / Remarks"] += "; Repeated document reference: do not sum ERP amount across rows"
    return pd.concat([source, extra], axis=1)


def load_advice(path, channel):
    if channel not in SHEETS:
        raise ValueError("Select Electronics or COD")
    with pd.ExcelFile(path) as xl:
        trans, first = read_transactions(xl, SHEETS[channel])
        names = {norm(s): s for s in xl.sheet_names}
        if "sales" not in names:
            raise ValueError("Sales sheet missing; cannot match ERP documents.")
        sales = pd.read_excel(xl, sheet_name=names["sales"], dtype=object)
        reimbursement = (pd.read_excel(xl, sheet_name=names["reimbursement"], dtype=object)
                         if "reimbursement" in names else pd.DataFrame())
        payments = (pd.read_excel(xl, sheet_name=names["payments"], dtype=object)
                    if "payments" in names else pd.DataFrame())
        return build_advice(trans, sales, reimbursement, first, payments)
