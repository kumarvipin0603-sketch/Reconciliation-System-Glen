"""Amazon Payment Advice v15.25 — actual Glen transaction workbook mapping.
One row per Amazon transaction. ERP values are document references, not allocations.
"""
from collections import defaultdict, Counter
import re
import pandas as pd

SHEETS = {'Electronics': 'Electronics-Transactions', 'COD': 'Cod-Transactions'}
ORDER = ('Order ID', 'Po Number', 'Amazon Order Id', 'Order No', 'Amazon Order Number', 'Order Number', 'Merchant Order Id')
TYPE = ('Transaction type', 'Type', 'Transaction Category', 'Event Type')
AMOUNT = ('Total (INR)', 'Total', 'Transaction Total', 'Transaction Amount', 'Net Amount', 'Settlement Amount', 'Payment Amount', 'Payment Received', 'Rece Amount', 'Amount')
SKU = ('SKU', 'Merchant SKU', 'Seller SKU', 'Item SKU')
ADDED = ['Advice Source Row', 'Advice Transaction Category', 'Advice Transaction Amount', 'Invoice Number', 'Invoice Amount', 'CN Number', 'CN Amount', 'Document Amount Breakdown', 'Related Claims / Adjustments', 'Discrepancy / Remarks', 'Needs Review']


def norm(value):
    return re.sub(r'[^a-z0-9]', '', str(value).lower())


def text(value):
    if pd.isna(value): return ''
    if isinstance(value, float) and value.is_integer(): return str(int(value))
    return str(value).strip()


def number(value):
    if pd.isna(value): return None
    raw = str(value).strip().replace(',', '').replace('₹', '')
    if raw.startswith('(') and raw.endswith(')'): raw = '-' + raw[1:-1]
    parsed = pd.to_numeric(raw, errors='coerce')
    return None if pd.isna(parsed) else float(parsed)


def col(frame, *aliases, required=False):
    lookup = {norm(c): c for c in frame.columns}
    for alias in aliases:
        if norm(alias) in lookup: return lookup[norm(alias)]
    if required: raise ValueError('Missing column: ' + ' / '.join(aliases))
    return None


def field(r, c):
    return r[c] if c is not None else None


def read_transactions(xl, sheet):
    matches = [s for s in xl.sheet_names if norm(s) == norm(sheet)]
    if len(matches) != 1: raise ValueError(f'Expected one sheet named {sheet}; found {len(matches)}.')
    preview = pd.read_excel(xl, sheet_name=matches[0], header=None, nrows=35)
    for i, row in preview.iterrows():
        names = {norm(v) for v in row if pd.notna(v)}
        if all(names.intersection(map(norm, group)) for group in (ORDER, TYPE, AMOUNT)):
            frame = pd.read_excel(xl, sheet_name=matches[0], header=i, dtype=object)
            return frame.dropna(how='all').copy(), i + 2
    raise ValueError(f'{sheet}: could not identify Order ID, Transaction type and Total (INR).')


def classify(value, detail=''):
    typ, desc = norm(text(value)), norm(text(detail))
    if typ in ('order','orderpayment','payment','sale','shipment','ordercharge'): return 'Order'
    if typ in ('refund','orderrefund','return','refundpayment'): return 'Refund'
    if 'safet' in typ or 'safetclaim' in desc: return 'SAFE-T Claim'
    if 'reimburse' in typ or 'reimburse' in desc: return 'Reimbursement'
    if 'adjust' in typ or 'refundreversal' in typ: return 'Adjustment'
    if 'feerefund' in typ or 'feerefund' in desc: return 'Fee Refund'
    if 'unavailablebalance' in typ: return 'Reserve Balance'
    if 'servicefee' in typ or typ in ('fee','fees'): return 'Service Fee'
    return 'Other'


def documents(sales):
    oid = col(sales, 'Po Number', *ORDER, required=True)
    doc = col(sales, 'Invoice No', 'Invoice Number', 'Document No', required=True)
    amount = col(sales, 'Gross Amount', 'Item Price', 'Line Amount', required=True)
    event = col(sales, 'Sale/Return', 'Document Type', required=True)
    sku = col(sales, 'Merchant SKU', 'SKU', 'Product/Item No', 'Item No')
    qty = col(sales, 'Quantity', 'Qty')
    index = defaultdict(list)
    for _, r in sales.iterrows():
        key = text(r[oid]); kind = norm(r[event])
        if not key: continue
        if 'return' in kind or 'credit' in kind or kind == 'cn': kind = 'Refund'
        elif kind in ('sale','sales','invoice','salesinvoice'): kind = 'Order'
        else: continue
        index[(key,kind)].append((text(r[doc]), number(r[amount]), text(field(r,sku)), number(field(r,qty))))
    return index


def related_claims(reimbursements):
    index = defaultdict(list)
    if reimbursements is None or reimbursements.empty: return index
    oid = col(reimbursements, *ORDER, required=True)
    amt = col(reimbursements, 'Reimbursement Amount', 'amount-total', required=True)
    reason = col(reimbursements, 'Reason')
    for _, r in reimbursements.iterrows():
        key, val = text(r[oid]), number(r[amt])
        if key and val is not None and val != 0: index[key].append((val,text(field(r,reason))))
    return index


def related_payment_events(payments):
    index = defaultdict(list)
    if payments is None or payments.empty: return index
    oid = col(payments, *ORDER); typ = col(payments, *TYPE); amt = col(payments, *AMOUNT)
    status = col(payments,'Transaction Status'); detail = col(payments,'description','reason','Product Details')
    if oid is None or typ is None: return index
    for _,r in payments.iterrows():
        key = text(r[oid]); kind = classify(r[typ],field(r,detail))
        if not key or kind not in ('Adjustment','SAFE-T Claim','Reimbursement'): continue
        if status is not None and norm(text(r[status])) not in ('released','settled','completed'): continue
        index[key].append((kind,number(field(r,amt))))
    return index



PAYMENT_DOCUMENT = ('Payment Document', 'Payment Document No', 'Payment Document Number', 'Payment Doc No')
PENDING_DOCUMENT = 'Payment Document Pending'
DOCUMENT_GROUP = 'Payment Document Group'


def payment_document_key(value):
    raw = text(value)
    return '' if raw.casefold() in ('', '-', '--', '---', 'n/a', 'na', 'none', 'nan', 'null') else raw


def with_payment_documents(advice):
    """Keep original payment document values and flag unassigned rows."""
    result = advice.copy()
    doc = col(result, *PAYMENT_DOCUMENT)
    if doc is None:
        raise ValueError('Payment Document column is missing. Upload the revised Amazon workbook.')
    result[DOCUMENT_GROUP] = result[doc].map(payment_document_key)
    missing = result[DOCUMENT_GROUP].eq('')
    if missing.any():
        result.loc[missing, 'Discrepancy / Remarks'] = (
            result.loc[missing, 'Discrepancy / Remarks'].fillna('').astype(str)
            .map(lambda x: (x + '; ' if x else '') + 'Payment Document Pending')
        )
        result.loc[missing, 'Needs Review'] = True
    return result


def payment_document_summary(advice):
    """Sum signed Amazon amounts once per source row, not ERP references."""
    groups = []
    for key, rows in advice.groupby(DOCUMENT_GROUP, sort=True, dropna=False):
        amount = pd.to_numeric(rows['Advice Transaction Amount'], errors='coerce')
        category = rows['Advice Transaction Category']
        def subtotal(kinds):
            return round(float(amount[category.isin(kinds)].sum()), 2)
        groups.append({
            'Payment Document': key or PENDING_DOCUMENT,
            'Transactions': len(rows),
            'Order Payments': subtotal(['Order']),
            'Refunds': subtotal(['Refund']),
            'SAFE-T Claims': subtotal(['SAFE-T Claim']),
            'Reimbursements': subtotal(['Reimbursement']),
            'Adjustments': subtotal(['Adjustment']),
            'Fee Refunds': subtotal(['Fee Refund']),
            'Reserve Movements': subtotal(['Reserve Balance']),
            'Service Fees': subtotal(['Service Fee']),
            'Other Transactions': subtotal(['Other']),
            'Net Transaction Amount': round(float(amount.sum()), 2),
            'Invalid Amount Rows': int(amount.isna().sum()),
            'Needs Review': int(rows['Needs Review'].sum()),
        })
    return pd.DataFrame(groups)


def transaction_events(frames):
    index = defaultdict(list)
    for channel, frame in frames.items():
        oid = col(frame,*ORDER,required=True); typ=col(frame,*TYPE,required=True); amt=col(frame,*AMOUNT,required=True)
        detail=col(frame,'Product Details','description','reason'); date=col(frame,'Date','date/time','Transaction Date'); doc=col(frame,*PAYMENT_DOCUMENT)
        for _,r in frame.iterrows():
            key=text(r[oid]); kind=classify(r[typ],field(r,detail)); value=number(r[amt])
            if not re.fullmatch(r'\d{3}-\d{7}-\d{7}',key) or kind not in ('Adjustment','SAFE-T Claim','Reimbursement','Fee Refund'): continue
            when=text(field(r,date))[:10]; note=text(field(r,detail))
            val=f'{value:+,.2f}' if value is not None else 'amount unavailable'
            payment_doc=payment_document_key(field(r,doc)) or PENDING_DOCUMENT
            index[key].append(f'{channel} | {payment_doc} | {when} | {kind} {val}'+(f' | {note}' if note else ''))
    return index


def build_advice(transactions, sales, reimbursements=None, first_row=2, payments=None, linked=None):
    oid = col(transactions,*ORDER,required=True); typ = col(transactions,*TYPE,required=True); amt = col(transactions,*AMOUNT,required=True)
    sku = col(transactions,*SKU); qty = col(transactions,'quantity','qty')
    detail = col(transactions,'Product Details','description','reason','transaction description')
    status = col(transactions,'Transaction Status','Payment Status')
    docs=documents(sales); claims=related_claims(reimbursements); events=related_payment_events(payments)
    if linked is None: linked=transaction_events({"Current":transactions})
    source=transactions.copy(); reserved={norm(c) for c in ADDED}
    source.columns=[f'Source {c}' if norm(c) in reserved else c for c in source.columns]
    rows=[]; seen=[]
    for idx,r in transactions.iterrows():
        key=text(r[oid]); value=number(r[amt]); kind=classify(r[typ],field(r,detail)); remarks=[]; related=[]; review=False
        inv_no=cn_no=breakdown=''; inv_amt=cn_amt=None; doc_keys=[]
        if value is None: remarks.append('Discrepancy: transaction amount missing or invalid'); review=True
        if kind in ('Order','Refund'):
            label='Invoice' if kind=='Order' else 'Credit Note'
            matches=docs.get((key,kind),[]) if key not in ('','---','-') else []
            if sku is not None and text(r[sku]) and matches:
                exact=[m for m in matches if m[2] and m[2].casefold()==text(r[sku]).casefold()]
                if exact: matches=exact
                elif any(m[2] for m in matches): remarks.append('Order-level reference only: SKU not matched'); review=True
            if not matches:
                remarks.append(f'Discrepancy: {label} missing' if key not in ('','---','-') else 'Discrepancy: Order ID missing'); review=True
            else:
                amounts=defaultdict(list)
                for ref,price,_,_ in matches:
                    if ref: amounts[ref].append(price)
                if any(not m[0] for m in matches): remarks.append(f'Discrepancy: {label} number missing on Sales line'); review=True
                if any(m[1] is None for m in matches): remarks.append(f'Discrepancy: {label} amount missing or invalid'); review=True
                refs=' | '.join(amounts)
                total=round(abs(sum(m[1] for m in matches)),2) if all(m[0] and m[1] is not None for m in matches) else None
                breakdown=' | '.join(f'{ref}: '+(f'{abs(sum(vals)):,.2f}' if all(v is not None for v in vals) else 'amount missing') for ref,vals in amounts.items())
                doc_keys=[(kind,ref) for ref in amounts]
                if kind=='Order': inv_no,inv_amt=refs,total
                else: cn_no,cn_amt=refs,total
                if len(amounts)>1: remarks.append('Multiple ERP documents; combined reference, allocation not confirmed'); review=True
                if qty is not None and number(r[qty]) is not None:
                    doc_qty=[m[3] for m in matches]
                    if all(q is not None for q in doc_qty) and abs(abs(number(r[qty]))-abs(sum(doc_qty)))>0.000001:
                        remarks.append('Discrepancy: transaction and ERP reference quantities differ'); review=True
        elif kind in ('SAFE-T Claim','Reimbursement','Adjustment','Fee Refund','Reserve Balance','Service Fee'):
            direction='Received' if value is not None and value>0 else 'Debit' if value is not None and value<0 else 'Zero / amount unavailable'
            remarks.append(f'{kind} {direction}'+(f': {value:,.2f}' if value is not None else ''))
            if detail is not None and text(r[detail]): remarks.append(text(r[detail]))
            if kind=='Reserve Balance': remarks.append('Reserve movement; not order payment')
        else:
            remarks.append('Review: other transaction type: '+(text(r[typ]) or 'missing'))
            if detail is not None and text(r[detail]): remarks.append(text(r[detail]))
            review=True
        if status is not None and norm(text(r[status])) not in ('','released','settled','completed'):
            remarks.append('Transaction status: '+text(r[status])); review=True
        if kind in ('Order','Refund') and key in linked:
            related.extend(linked[key])
        if kind in ('Order','Refund') and key in claims:
            vals=claims[key]; reasons=' | '.join(dict.fromkeys(reason for _,reason in vals if reason))
            related.append(f'Related Reimbursement sheet (order-level reference, not additional receipt): {sum(v for v,_ in vals):,.2f}'+(f' ({reasons})' if reasons else ''))
        if kind in ('Order','Refund') and key in events:
            for event in dict.fromkeys(e for e,_ in events[key]):
                vals=[v for e,v in events[key] if e==event]
                reference=f'{sum(vals):,.2f}' if all(v is not None for v in vals) else 'amount unavailable'
                related.append(f'Related Payments sheet {event} (reference only): {reference}')
        if not remarks: remarks.append('ERP document matched')
        rows.append([first_row+int(idx),kind,value,inv_no,inv_amt,cn_no,cn_amt,breakdown,'; '.join(related),'; '.join(remarks),review]); seen.append(doc_keys)
    counts=Counter(k for keys in seen for k in keys)
    for row,keys in zip(rows,seen):
        if any(counts[k]>1 for k in keys):
            row[9]+='; Repeated document reference: do not sum ERP amount across rows'; row[10]=True
    return pd.concat([source,pd.DataFrame(rows,columns=ADDED,index=transactions.index)],axis=1)


def load_advice(path,channel):
    if channel not in SHEETS: raise ValueError('Select Electronics or COD')
    with pd.ExcelFile(path) as xl:
        frames={name:read_transactions(xl,sheet) for name,sheet in SHEETS.items()}
        trans,first=frames[channel]; names={norm(s):s for s in xl.sheet_names}
        if 'sales' not in names: raise ValueError('Sales sheet missing; cannot match ERP documents.')
        def read(name,aliases):
            if name not in names: return pd.DataFrame()
            wanted={norm(a) for a in aliases}
            return pd.read_excel(xl,sheet_name=names[name],dtype=object,usecols=lambda c:norm(c) in wanted)
        sales=read('sales',(*ORDER,'Invoice No','Invoice Number','Document No','Gross Amount','Item Price','Line Amount','Sale/Return','Document Type',*SKU,'Product/Item No','Item No','Quantity','Qty'))
        reimb=read('reimbursement',(*ORDER,'Reimbursement Amount','amount-total','Reason'))
        payments=read('payments',(*ORDER,*TYPE,*AMOUNT,'Transaction Status','description','reason','Product Details'))
        return build_advice(trans,sales,reimb,first,payments,transaction_events({name:pair[0] for name,pair in frames.items()}))
