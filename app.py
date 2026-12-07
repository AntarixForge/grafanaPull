from __future__ import annotations
import argparse, json, logging, os, re, sys
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import requests
from requests.auth import HTTPBasicAuth
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

APP_DIR = Path(__file__).resolve().parent
CONFIG_DIR = Path(os.getenv('APPDATA', str(APP_DIR / 'config'))) / 'GrafanaExcelSync'
SETTINGS_FILE = CONFIG_DIR / 'settings.json'
LOG_DIR = APP_DIR / 'logs'
LOG_DIR.mkdir(parents=True, exist_ok=True); CONFIG_DIR.mkdir(parents=True, exist_ok=True)


def setup_logging():
    logging.basicConfig(filename=LOG_DIR/'automation.log', level=logging.INFO,
        format='%(asctime)s %(levelname)s %(message)s', encoding='utf-8')

def load_settings():
    try: return json.loads(SETTINGS_FILE.read_text(encoding='utf-8')) if SETTINGS_FILE.exists() else {}
    except Exception: logging.exception('Settings read failed'); return {}

def save_settings(s): SETTINGS_FILE.write_text(json.dumps(s, indent=2), encoding='utf-8')
def root_window():
    r=tk.Tk(); r.withdraw(); r.attributes('-topmost', True); return r

def normalize_grafana_url(value):
    value=(value or '').strip().rstrip('/')
    if not value: raise RuntimeError('Grafana URL was not provided.')
    if '://' not in value: value='http://'+value
    p=urlsplit(value)
    if not p.netloc: raise RuntimeError('Invalid Grafana URL.')
    # Keep reverse-proxy subpaths, but strip dashboard-specific paths.
    path=p.path.rstrip('/')
    for marker in ('/d/', '/dashboard/', '/dashboards'):
        if marker in path: path=path.split(marker,1)[0]
    return urlunsplit((p.scheme,p.netloc,path,'','')).rstrip('/')

def credentials(settings, base_url, scheduled=False):
    try: import keyring
    except ImportError: keyring=None
    servers=settings.setdefault('servers',{}); cfg=servers.setdefault(base_url,{})
    username=cfg.get('username',''); service=f'GrafanaExcelSync::{base_url}'
    password=keyring.get_password(service,username) if keyring and username else None
    if username and password: return username,password
    if scheduled: raise RuntimeError(f'No saved credentials for {base_url}. Run interactively first.')
    root=root_window()
    if not username: username=simpledialog.askstring('Grafana login',f'Username for {base_url}:',parent=root)
    if not username: root.destroy(); raise RuntimeError('Username not provided.')
    password=simpledialog.askstring('Grafana login',f'Password for {username}:',show='*',parent=root); root.destroy()
    if not password: raise RuntimeError('Password not provided.')
    if not keyring: raise RuntimeError('Install keyring: python -m pip install keyring')
    keyring.set_password(service,username,password); cfg['username']=username; save_settings(settings)
    return username,password

def grafana_session(url,user,pwd):
    s=requests.Session(); s.auth=HTTPBasicAuth(user,pwd); s.headers['Accept']='application/json'; s.verify=True; s.base_url=url.rstrip('/'); return s

def api_get(s,path):
    r=s.get(s.base_url+path,timeout=30)
    if r.status_code in (401,403): raise RuntimeError(f'Grafana API returned HTTP {r.status_code} for {path}; check credentials and permissions.')
    r.raise_for_status(); return r.json()

def get_dashboards(s): return sorted(api_get(s,'/api/search?type=dash-db'),key=lambda x:(x.get('title') or '').lower())
def choose_dashboard(ds,settings,scheduled=False):
    if scheduled:
        d=next((x for x in ds if x.get('uid')==settings.get('dashboard_uid')),None)
        if not d: raise RuntimeError('Saved dashboard no longer exists. Run interactively and select again.')
        return d
    root=root_window(); win=tk.Toplevel(root); win.title('Select Grafana dashboard'); win.geometry('680x460'); win.attributes('-topmost',True)
    tk.Label(win,text='Select dashboard to export',font=('Segoe UI',11,'bold')).pack(padx=12,pady=10,anchor='w')
    frame=tk.Frame(win); frame.pack(fill='both',expand=True,padx=12,pady=6); sb=tk.Scrollbar(frame); sb.pack(side='right',fill='y')
    lb=tk.Listbox(frame,yscrollcommand=sb.set,font=('Segoe UI',10),exportselection=False); lb.pack(side='left',fill='both',expand=True); sb.config(command=lb.yview)
    for d in ds: lb.insert('end',f"{d.get('title','(untitled)')} | UID: {d.get('uid','')}")
    for i,d in enumerate(ds):
        if d.get('uid')==settings.get('dashboard_uid'): lb.selection_set(i); lb.see(i); break
    out={'d':None}
    def accept():
        if lb.curselection(): out['d']=ds[lb.curselection()[0]]; win.destroy()
    tk.Button(win,text='Export selected dashboard',command=accept).pack(pady=12); win.protocol('WM_DELETE_WINDOW',win.destroy); root.wait_window(win); root.destroy()
    if not out['d']: raise RuntimeError('No dashboard selected.')
    return out['d']
def choose_workbook(settings,scheduled=False):
    p=settings.get('workbook_path')
    if scheduled:
        if not p or not Path(p).is_file(): raise RuntimeError('Saved workbook missing; run interactively and select it.')
        return Path(p)
    root=root_window(); selected=filedialog.askopenfilename(parent=root,title='Choose existing Excel workbook',initialfile=Path(p).name if p else '',filetypes=[('Excel workbook','*.xlsx')]); root.destroy()
    if not selected: raise RuntimeError('No Excel workbook selected.')
    return Path(selected)
def walk_panels(panels):
    for p in panels or []:
        if p.get('type')=='row': yield from walk_panels(p.get('panels',[]))
        else:
            yield p
            if p.get('panels'): yield from walk_panels(p['panels'])
def get_ds(s,ds):
    if isinstance(ds,dict): return ds
    if isinstance(ds,str) and ds:
        try: return api_get(s,f'/api/datasources/uid/{ds}')
        except Exception: return {'uid':ds,'type':'unknown','name':ds}
    return {}
def get_var_values(dashboard):
    out={}
    for v in dashboard.get('templating',{}).get('list',[]):
        name=v.get('name'); cur=v.get('current') or {}; value=cur.get('value')
        if name and value is not None: out[name]=value
    return out

def substitute(expr, variables, time_range):
    # 1. Resolve dashboard time range
    expr = expr.replace('${__range}', time_range)
    expr = expr.replace('$__range', time_range)

    # 2. Resolve dashboard variables first
    for name, val in variables.items():
        if isinstance(val, list):
            val = '|'.join(map(str, val))

        val = str(val)

        expr = expr.replace('${' + name + '}', val)
        expr = expr.replace('$' + name, val)

    # 3. Resolve Grafana custom All value AFTER substitution
    # vm and instance currently contain ['$__all']
    expr = re.sub(
        r'\$__all\b',
        '.*',
        expr,
        flags=re.IGNORECASE
    )

    # 4. Detect remaining Grafana built-in variables
    unresolved_builtins = sorted(set(
        re.findall(r'\$\{?__[A-Za-z_][A-Za-z0-9_]*\}?', expr)
    ))

    if unresolved_builtins:
        raise RuntimeError(
            'Unresolved Grafana built-in variables: '
            + ', '.join(unresolved_builtins)
        )

    # 5. Detect remaining dashboard variables
    unresolved = sorted(set(
        re.findall(
            r'\$\{([A-Za-z_][A-Za-z0-9_]*)\}'
            r'|\$([A-Za-z_][A-Za-z0-9_]*)',
            expr
        )
    ))

    if unresolved:
        names = sorted({
            name
            for match in unresolved
            for name in match
            if name
        })
        raise RuntimeError(
            'Unresolved dashboard variables: '
            + ', '.join('$' + name for name in names)
        )

    return expr


# Handle dashboard time range
    expr = expr.replace('$__range', time_range)
    expr = expr.replace('${__range}', time_range)
    for name,val in variables.items():
        if isinstance(val,list): val='|'.join(map(str,val))
        val=str(val)
        expr=expr.replace('${'+name+'}',val).replace('$'+name,val)
    # Grafana built-in interval is not a fixed value; do not silently guess.
    unresolved = sorted(set(
        re.findall(
            r'\$\{?__(?:interval|rate_interval|range|range_s|range_ms|from|to)\}?',
            expr
        )
    ))

    if unresolved:
        raise RuntimeError(
            'Unresolved Grafana built-in variables: '
            + ', '.join(unresolved)
        )
    unresolved = sorted(set(
        re.findall(
            r'\$\{?([A-Za-z_][A-Za-z0-9_]*)\}?',
            expr
        )
        ))

    if unresolved:
        raise RuntimeError(
            'Unresolved dashboard variables: '
            + ', '.join('$' + v for v in unresolved)
        )
    return expr
def frame_to_rows(frame):
    fields=frame.get('schema',{}).get('fields',[]); vals=frame.get('data',{}).get('values',[])
    if not fields or not vals: return []
    n=max((len(x) for x in vals if isinstance(x,list)),default=0); result=[]
    for i in range(n):
        row={}
        for j,f in enumerate(fields):
            col=vals[j] if j<len(vals) and isinstance(vals[j],list) else []
            row[f.get('name',f'Field {j+1}')]=col[i] if i<len(col) else None
            for label_name,label_value in (f.get('labels') or {}).items():
                row.setdefault(label_name,label_value)
        result.append((row,fields))
    return result
def identity(row):
    # Prefer common VM identity fields; then use stable non-value labels.
    preferred=('instance','vm','vm_name','hostname','host','node','ip','ip_address')
    lower={str(k).lower():v for k,v in row.items()}
    for k in preferred:
        if lower.get(k) not in (None,''): return f'{k}:{lower[k]}'
    for k,v in row.items():
        if str(k).lower() not in ('time','timestamp','value') and isinstance(v,str) and v:
            return f'{k}:{v}'
    return 'row:1'
def merge_table_targets(session, panel, dashboard, variables, time_from, time_to, range_text):
    ds_default=panel.get('datasource') or dashboard.get('datasource') or {}
    merged={}; columns=[]; errors=[]; query_count=0
    for target in panel.get('targets') or []:
        if target.get('hide'): continue
        expr=target.get('expr')
        if not expr: continue
        ds=get_ds(session,target.get('datasource') or ds_default)
        if (ds.get('type') or '').lower()!='prometheus':
            errors.append(f"{ds.get('name') or ds.get('type') or 'Datasource'}: adapter not implemented"); continue
        query_count+=1
        try:
            expr=substitute(expr,variables,range_text)
            ref=target.get('refId','A')
            q={'refId':ref,'datasource':{'type':'prometheus','uid':ds.get('uid')},'expr':expr,
               'instant':bool(target.get('instant',True)),'range':not bool(target.get('instant',True)),
               'format':target.get('format','table'),'intervalMs':60000,'maxDataPoints':1000}
            response=session.post(session.base_url+'/api/ds/query',json={'queries':[q],'from':time_from,'to':time_to},timeout=90)
            response.raise_for_status(); result=response.json().get('results',{}).get(ref,{})
            if result.get('error'): raise RuntimeError(result['error'])
            for frame in result.get('frames') or []:
                for row,fields in frame_to_rows(frame):
                    # Drop Grafana's time field for instant table snapshots.
                    row={k:v for k,v in row.items() if str(k).lower() not in ('time','timestamp')}
                    if not row: continue
                    key=identity(row); dest=merged.setdefault(key,{})
                    for k,v in row.items():
                        # Preserve distinct fields; Grafana commonly names value fields by query/ref.
                        name=k
                        if name in dest and dest[name]!=v: name=f'{name} ({ref})'
                        dest[name]=v
                        if name not in columns: columns.append(name)
        except Exception as e:
            logging.exception('Panel %s target %s failed',panel.get('title'),target.get('refId')); errors.append(f"{target.get('refId','?')}: {e}")
    rows=[merged[k] for k in sorted(merged)]
    return columns,rows,query_count,errors

def safe_sheet_name(name,existing):
    base=re.sub(r'[\\/*?:\[\]]','_',name).strip("' ") or 'Dashboard Export'
    base=base[:25]; candidate=base; i=2
    while candidate in existing: candidate=(base[:27-len(str(i))]+f'_{i}')[:31]; i+=1
    return candidate

def append_panel_data(path,dashboard_title,panel_exports,collected):
    wb=load_workbook(path); written=0; summary=[]
    for panel_title,columns,rows,errors in panel_exports:
        if not columns:
            detail = '; '.join(errors) if errors else 'No columns returned by query'
            summary.append((panel_title, 0, detail))
            continue

        if not rows:
            detail = '; '.join(errors) if errors else 'Query returned columns but no rows'
            summary.append((panel_title, 0, detail))
            continue
        # One worksheet per dashboard panel; repeat syncs append to the same panel worksheet.
        desired=re.sub(r'[\\/*?:\[\]]','_',f'{dashboard_title}_{panel_title}')[:31]
        if desired not in wb.sheetnames: ws=wb.create_sheet(desired)
        else: ws=wb[desired]
        if ws.cell(1,1).value is None:
            for idx, heading in enumerate(['Collected At (IST)']+columns, 1): ws.cell(1,idx,heading)
            for c in ws[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F4E78'); c.alignment=Alignment(wrap_text=True)
        else:
            existing=[ws.cell(1,c).value for c in range(2,ws.max_column+1)]
            # Add newly discovered dashboard columns without disturbing old columns.
            for col in columns:
                if col not in existing:
                    ws.cell(1,ws.max_column+1,col); existing.append(col)
        headers=[ws.cell(1,c).value for c in range(2,ws.max_column+1)]
        for row in rows:
            ws.append([collected]+[row.get(h) for h in headers]); written+=1
            for cell in ws[ws.max_row]: cell.alignment=Alignment(vertical='top',wrap_text=True)
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        for col_cells in ws.columns:
            letter=col_cells[0].column_letter
            width=min(max(max((len(str(c.value)) if c.value is not None else 0 for c in col_cells),default=10)+2,12),42)
            ws.column_dimensions[letter].width=width
        summary.append((panel_title,len(rows),'; '.join(errors)))
    try: wb.save(path)
    except PermissionError: raise RuntimeError('Close the Excel workbook before syncing; it is currently locked.')
    return written,summary

def main():
    parser=argparse.ArgumentParser(description='Export selected Grafana dashboard table panels into an existing Excel workbook.')
    parser.add_argument('--scheduled',action='store_true'); parser.add_argument('--from-time',default=None,help='Grafana time start, e.g. now-5m or 2026-12-04T00:00:00Z'); parser.add_argument('--to-time',default='now')
    args=parser.parse_args(); setup_logging(); settings=load_settings()
    try:
        if args.scheduled: url=normalize_grafana_url(settings.get('grafana_url',''))
        else:
            root=root_window(); entered=simpledialog.askstring('Grafana server','Grafana base URL (host/IP or full URL):',initialvalue=settings.get('grafana_url',''),parent=root); root.destroy(); url=normalize_grafana_url(entered or settings.get('grafana_url',''))
        user,pwd=credentials(settings,url,args.scheduled); session=grafana_session(url,user,pwd)
        health=api_get(session,'/api/health'); logging.info('Connected to Grafana %s',health.get('version'))
        dashboards=get_dashboards(session)
        if not dashboards: raise RuntimeError('No dashboards found or account lacks dashboard search permission.')
        dashboard_ref=choose_dashboard(dashboards,settings,args.scheduled); workbook=choose_workbook(settings,args.scheduled)
        wrapper=api_get(session,f"/api/dashboards/uid/{dashboard_ref['uid']}"); dashboard=wrapper.get('dashboard',{})
        # Use dashboard's own time range by default; no hardcoded 24h override.
        time_cfg=dashboard.get('time') or {}; time_from=args.from_time or time_cfg.get('from') or 'now-5m'; time_to=args.to_time
        range_text='5m'
        m=re.fullmatch(r'now-(\d+)([smhdwMy])',str(time_from))
        if m: range_text=m.group(1)+m.group(2)
        variables = get_var_values(dashboard)

        print("\n--- DASHBOARD VARIABLES ---")
        for name, value in variables.items():
            print(f"{name} = {value}")

        print("\n--- END VARIABLES ---")

        panels = []
        for panel in walk_panels(dashboard.get('panels',[])):
            if panel.get('type')!='table' or not panel.get('targets'): continue
            cols,rows,qcount,errs=merge_table_targets(session,panel,dashboard,variables,time_from,time_to,range_text)
            panels.append((panel.get('title') or f"Panel_{panel.get('id','unknown')}",cols,rows,errs))
        if not panels: raise RuntimeError('No table panels with query targets were found in this dashboard.')
        collected=datetime.now().astimezone().strftime('%Y-%m-%d %H:%M:%S %Z')
        written,summary=append_panel_data(workbook,dashboard_ref.get('title','Dashboard'),panels,collected)
        settings.update({'grafana_url':url,'dashboard_uid':dashboard_ref.get('uid'),'dashboard_title':dashboard_ref.get('title'),'workbook_path':str(workbook),'servers':settings.get('servers',{})}); save_settings(settings)
        msg=f"Export complete\nDashboard: {dashboard_ref.get('title')}\nTable panels: {len(panels)}\nVM/table rows appended: {written}\nWorkbook: {workbook}\n\n"+'\n'.join(f'{n}: {count} rows'+(f' | {err}' if err else '') for n,count,err in summary)
        logging.info(msg.replace('\n',' | ')); print(msg)
        if not args.scheduled: root=root_window(); messagebox.showinfo('Grafana → Excel',msg,parent=root); root.destroy()
    except Exception as e:
        logging.exception('Sync failed'); print(f'SYNC FAILED: {e}',file=sys.stderr)
        if not args.scheduled: root=root_window(); messagebox.showerror('Grafana → Excel - Error',str(e),parent=root); root.destroy()
        sys.exit(1)
if __name__=='__main__': main()
