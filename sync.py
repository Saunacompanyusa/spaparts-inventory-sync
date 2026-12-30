#!/usr/bin/env python3
"""Spa Parts inventory -> Shopify out-of-stock sync. Cloud (GitHub Actions) version.
Reads config from environment variables. Fetches latest Spa Parts 'Daily Report'
xlsx from IMAP, parses Qty On Hand, and syncs the 'spaparts-oos' tag that gates
add-to-cart. Does NOT change inventory quantities or prices."""
import imaplib, email, os, io, json, urllib.request, urllib.parse, time, datetime, sys
def log(m): print(f"{datetime.datetime.utcnow().isoformat(timespec='seconds')}Z  {m}", flush=True)
E=os.environ

def fetch_report():
    M=imaplib.IMAP4_SSL(E.get('IMAP_HOST','mail.spacemail.com'), int(E.get('IMAP_PORT','993')))
    M.login(E['IMAP_USER'], E['IMAP_PASS']); M.select('INBOX')
    crit=['FROM', E['FROM']] if E.get('FROM') else (['SUBJECT', E['SUBJECT']] if E.get('SUBJECT') else ['ALL'])
    typ,data=M.search(None,*crit); ids=data[0].split()
    if not ids: M.logout(); raise RuntimeError('no matching emails')
    for mid in reversed(ids[-15:]):
        typ,md=M.fetch(mid,'(RFC822)'); msg=email.message_from_bytes(md[0][1])
        for part in msg.walk():
            fn=part.get_filename() or ''
            if fn.lower().endswith('.xlsx') or 'spreadsheet' in (part.get_content_type() or ''):
                payload=part.get_payload(decode=True); M.logout()
                log(f"report: subj={msg.get('Subject')!r} from={msg.get('From')!r} ({len(payload)} bytes)")
                return payload
    M.logout(); raise RuntimeError('no .xlsx attachment found')

def parse_zeros(xb):
    import openpyxl
    ws=openpyxl.load_workbook(io.BytesIO(xb), read_only=True, data_only=True).active
    zeros=set(); instock=set()
    for i,row in enumerate(ws.iter_rows(values_only=True)):
        if i<2: continue
        code=row[0] if len(row)>0 else None; qty=row[3] if len(row)>3 else None
        if code is None or str(code).strip()=='': continue
        c=str(code).strip()
        if qty in (0,0.0): zeros.add(c)
        elif isinstance(qty,(int,float)) and qty>0: instock.add(c)
    return zeros,instock

SHOP='88eada-3.myshopify.com'
def mint():
    r=urllib.request.urlopen(urllib.request.Request(f'https://{SHOP}/admin/oauth/access_token',
        data=urllib.parse.urlencode({'grant_type':'client_credentials','client_id':E['SHOPIFY_CLIENT_ID'],'client_secret':E['SHOPIFY_CLIENT_SECRET']}).encode()))
    return json.load(r)['access_token']
def gql(tok,q,v=None):
    for a in range(6):
        try:
            req=urllib.request.Request(f'https://{SHOP}/admin/api/2024-01/graphql.json',data=json.dumps({'query':q,'variables':v or {}}).encode(),headers={'X-Shopify-Access-Token':tok,'Content-Type':'application/json'})
            return json.load(urllib.request.urlopen(req))
        except urllib.error.HTTPError as e:
            if e.code in (429,502,503): time.sleep(2); continue
            raise

def sync(tok,zeros,instock):
    cur={}; cursor=None
    Q='query($c:String){products(first:200,query:"tag:spaparts-oos",after:$c){nodes{id variants(first:1){nodes{sku}}} pageInfo{hasNextPage endCursor}}}'
    while True:
        d=gql(tok,Q,{'c':cursor})['data']['products']
        for n in d['nodes']:
            cur[n['id']]=(n['variants']['nodes'][0]['sku'] if n['variants']['nodes'] else '') or ''
        if not d['pageInfo']['hasNextPage']: break
        cursor=d['pageInfo']['endCursor']
    zero_pid={}
    V='query($s:String!){productVariants(first:3,query:$s){nodes{sku product{id}}}}'
    for code in zeros:
        ns=[x for x in gql(tok,V,{'s':f'sku:{code}'})['data']['productVariants']['nodes'] if x['sku']==code]
        if ns: zero_pid[ns[0]['product']['id']]=code
    to_tag=[p for p in zero_pid if p not in cur]
    to_untag=[p for p,s in cur.items() if s in instock]
    for p in to_tag: gql(tok,'mutation($id:ID!,$t:[String!]!){tagsAdd(id:$id,tags:$t){userErrors{message}}}',{'id':p,'t':['spaparts-oos']}); time.sleep(0.12)
    for p in to_untag: gql(tok,'mutation($id:ID!,$t:[String!]!){tagsRemove(id:$id,tags:$t){userErrors{message}}}',{'id':p,'t':['spaparts-oos']}); time.sleep(0.12)
    return len(cur),len(to_tag),len(to_untag)

try:
    z,ins=parse_zeros(fetch_report()); log(f"parsed: {len(z)} zero, {len(ins)} in-stock")
    had,t,u=sync(mint(),z,ins); log(f"DONE was_gated={had} +tag={t} -tag={u}")
except Exception as e:
    log(f"ERROR {type(e).__name__}: {e}"); sys.exit(1)
