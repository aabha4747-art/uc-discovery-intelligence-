import io, re, json, sqlite3, hashlib
from openpyxl import load_workbook
import pandas as pd
SHEETS=['01_Source_Inventory','02_Raw_Survey','03_Raw_Interviews','04_Public_Feedback','05_Business_Research','06_Master_Evidence','07_Classification_Codebook','08_Golden_Set','09_AI_Output','10_AI_Evaluation','11_AI_Error_Log','12_Opportunity_Matrix']
ID_FIELDS={
    '01_Source_Inventory':'Source ID','02_Raw_Survey':'Respondent ID','03_Raw_Interviews':'Evidence ID',
    '04_Public_Feedback':'Source ID','05_Business_Research':'Business ID','06_Master_Evidence':'Master ID',
    '07_Classification_Codebook':'Field ID','08_Golden_Set':'Golden ID','09_AI_Output':'Master ID',
    '10_AI_Evaluation':'Evaluation ID','11_AI_Error_Log':'Error ID','12_Opportunity_Matrix':'Opportunity ID'
}
PRIMARY_LIMITS={'01_Source_Inventory':13,'02_Raw_Survey':20,'03_Raw_Interviews':8,'04_Public_Feedback':7,'05_Business_Research':14,'06_Master_Evidence':52,'07_Classification_Codebook':16,'08_Golden_Set':20,'09_AI_Output':50,'10_AI_Evaluation':20,'11_AI_Error_Log':12,'12_Opportunity_Matrix':12}
ID_PATTERNS={
    '01_Source_Inventory':r'SRC\d+', '02_Raw_Survey':r'S\d+', '03_Raw_Interviews':r'(?:INT|E)\d+',
    '04_Public_Feedback':r'SRC\d+', '05_Business_Research':r'BIZ\d+', '06_Master_Evidence':r'ME\d+',
    '07_Classification_Codebook':r'[FCV]\d+', '08_Golden_Set':r'GS\d+', '09_AI_Output':r'ME\d+',
    '10_AI_Evaluation':r'(?:GS|ME)\d+', '11_AI_Error_Log':r'(?:ERR|E)\d+', '12_Opportunity_Matrix':r'OPP\d+'
}
def _find_header(ws):
    id_field=ID_FIELDS[ws.title]
    for header_row in range(1, min(ws.max_row or 1, 40)+1):
        values=[ws.cell(header_row,c).value for c in range(1,(ws.max_column or 1)+1)]
        names=[str(v).strip() for v in values if v is not None]
        if id_field in names:
            return header_row, [str(v).strip() if v is not None else None for v in values]
    return None, None

def parse(raw):
    w=load_workbook(io.BytesIO(raw),read_only=False,data_only=False)
    missing=set(SHEETS)-set(w.sheetnames)
    if missing:
        w.close(); raise ValueError('Missing worksheets: '+', '.join(sorted(missing)))
    tables={}
    for name in SHEETS:
        ws=w[name]; header_row,headers=_find_header(ws); records=[]
        if headers:
            for row in ws.iter_rows(min_row=(header_row+1),values_only=True):
                if not row or not any(v is not None for v in row): continue
                record={}
                for i,key in enumerate(headers):
                    if not key: continue
                    value=row[i] if i < len(row) else None
                    record[key]=None if (isinstance(value,str) and value.startswith('=')) else value
                id_value=str(record.get(ID_FIELDS[name]) or '')
                pattern=ID_PATTERNS.get(name)
                if id_value and (pattern is None or re.fullmatch(pattern,id_value)):
                    records.append(record)
                    if len(records)>=PRIMARY_LIMITS.get(name,records.__len__()+1): break
        tables[name]=records
    w.close(); return tables

def persist(conn,raw,tables):
    conn.execute('CREATE TABLE IF NOT EXISTS datasets (id TEXT PRIMARY KEY, original BLOB NOT NULL, tables TEXT NOT NULL)')
    key=hashlib.sha256(raw).hexdigest(); conn.execute('INSERT OR IGNORE INTO datasets VALUES (?,?,?)',(key,raw,json.dumps(tables,default=str))); conn.commit(); return key

def load(conn,key):
    row=conn.execute('SELECT tables FROM datasets WHERE id=?',(key,)).fetchone(); return json.loads(row[0]) if row else None

def evidence(t):
    e=pd.DataFrame(t[SHEETS[5]]); a=pd.DataFrame(t[SHEETS[8]])
    if e.empty or a.empty: return e
    fields=list(a.columns[:17]); a=a[fields]; a=a[~a['Master ID'].duplicated(keep=False)]
    e=e.drop(columns=[c for c in fields[1:] if c in e],errors='ignore'); return e.merge(a,on='Master ID',how='left',validate='many_to_one')

def audit(t):
    ids=[r['Master ID'] for r in t[SHEETS[5]]]; out=[r['Master ID'] for r in t[SHEETS[8]]]; return {'missing':sorted(set(ids)-set(out)),'duplicate evidence':sorted({x for x in ids if ids.count(x)>1}),'duplicate output':sorted({x for x in out if out.count(x)>1}),'unexpected':sorted(set(out)-set(ids))}

def agreement(t):
    fields={'Experience':'Experience','Repeat Behaviour':'Repeat Behaviour','90-Day Eligibility':'90-Day Eligibility','Demand Trigger':'Demand Trigger','Alternative Provider':'Alternative Provider','Barrier':'Standardised Barrier','Driver':'Standardised Driver','Data Quality Flag':'Data Quality Flag'}
    outputs=t[SHEETS[8]]; lookup={r['Master ID']:r for r in outputs if sum(x['Master ID']==r['Master ID'] for x in outputs)==1}; rows=[]
    for g in t[SHEETS[7]]:
        a=lookup.get(g['Master ID'],{})
        for h,f in fields.items():
            x,y=g.get('Human '+h),a.get(f); norm=lambda z:{s.strip().casefold() for s in str(z).split(';') if s.strip()}; rows.append({'ID':g['Master ID'],'Field':f,'Result':'Not evaluated' if not x or not y or g.get('Review Status')!='Reviewed' else 'Match' if norm(x)==norm(y) else 'Mismatch'})
    return pd.DataFrame(rows)

def init_worktables(conn):
    conn.executescript("""
    CREATE TABLE IF NOT EXISTS human_reviews (id INTEGER PRIMARY KEY AUTOINCREMENT, master_id TEXT, reviewer TEXT, status TEXT, corrected TEXT, notes TEXT, reasons TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS import_history (id INTEGER PRIMARY KEY AUTOINCREMENT, filename TEXT, dataset_id TEXT, record_count INTEGER, created_at TEXT);
    CREATE TABLE IF NOT EXISTS scenarios (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT, weights TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS ai_runs (id INTEGER PRIMARY KEY AUTOINCREMENT, provider TEXT, model TEXT, status TEXT, requested INTEGER, succeeded INTEGER, failed INTEGER, log TEXT, created_at TEXT);
    """); conn.commit()

def add_review(conn,master_id,reviewer,status,corrected,notes,reasons):
    init_worktables(conn); conn.execute('INSERT INTO human_reviews(master_id,reviewer,status,corrected,notes,reasons,created_at) VALUES(?,?,?,?,?,?,datetime("now"))',(master_id,reviewer,status,json.dumps(corrected),notes,reasons)); conn.commit()

def weighted_opportunities(t,weights=None):
    weights=weights or {'Evidence Strength':30,'Cross-Source Support':20,'Retention Relevance':25,'Product Controllability':15,'Validation Feasibility':10}
    total=sum(weights.values())
    rows=[]
    for r in t[SHEETS[11]]:
        if str(r.get('Opportunity Type','')).casefold()=='natural demand constraint': continue
        score=sum(float(r.get(k) or 1)*float(weights.get(k,0))/100/5*100 for k in weights)
        rows.append({**r,'Weighted Score':round(score,1),'Weight Total':total})
    return pd.DataFrame(rows).sort_values('Weighted Score',ascending=False) if rows else pd.DataFrame(columns=['Opportunity ID','Weighted Score','Weight Total'])


def validate_citations(answer_ids, available_ids):
    available = {
        str(x).strip().upper()
        for x in available_ids
        if x is not None
    }

    if answer_ids is None:
        return [], []

    if isinstance(answer_ids, str):
        answer_ids = [answer_ids]

    if not isinstance(answer_ids, list):
        return [], ["Invalid citation structure"]

    claimed = set()
    malformed = set()

    for item in answer_ids:
        if not isinstance(item, str):
            malformed.add("Invalid citation item")
            continue

        parts = re.split(r"[,;]", item)

        for part in parts:
            token = part.strip().upper()
            token = token.strip("[]()").strip()

            if not token:
                continue

            if re.fullmatch(r"ME\d+", token):
                claimed.add(token)
            else:
                malformed.add(token)

    valid = sorted(claimed & available)
    invalid = sorted((claimed - available) | malformed)

    return valid, invalid


def normalise(value):
    if value is None: return set()
    return {str(x).strip().casefold() for x in str(value).split(';') if str(x).strip()}
