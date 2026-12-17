"""Round-trip employee master data with a validated, atomic import preview."""
import csv
import io
from datetime import date, datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from core import digest, milli, money, uid, valid_date

FIELDS = [
    ('員工代碼','employee_code'),('姓名','name'),('職稱','title'),
    ('身分','employment_type'),('在職／啟用','active'),
    ('預設投保額','default_insurance_milli'),('收款帳號','bank_account'),
    ('身分證字號','national_id'),('投保單位代號','insurance_unit'),
    ('到職日期','employed_on'),('退休(離職)日期','left_on'),
    ('列入農會撥款','payout_enabled'),('列入健保申報','nhi_export_enabled'),
    ('醫師差額扣稅人員','tax_difference_role')]
HEADERS = [h for h,k in FIELDS]
FLAGS = {'active','payout_enabled','nhi_export_enabled','tax_difference_role'}
TYPES = {'公職':'civil','勞工':'contract','約聘':'contract','其他':'other',
         'civil':'civil','contract':'contract','other':'other'}
IDENTIFIERS = {'employee_code','bank_account','national_id','insurance_unit'}

def display_employee(e):
    values=[]
    for h,k in FIELDS:
        v=e.get(k)
        if k in FLAGS:v='V' if v else ''
        elif k=='employment_type':v={'civil':'公職','contract':'勞工','other':'其他'}[v]
        elif k=='default_insurance_milli':v=money(v).replace(',','')
        values.append('' if v is None else str(v))
    return values

def export_employees(store,path):
    path=Path(path)
    rows=[display_employee(e) for e in store.employees()]
    if path.suffix.lower()=='.csv':
        with path.open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.writer(f);writer.writerow(HEADERS)
            # Prevent spreadsheet formula execution while allowing our CSV round-trip.
            writer.writerows([["'"+v if v.startswith(('=', '+', '-', '@', "'", '\t', '\r', '\n')) else v for v in row] for row in rows])
    elif path.suffix.lower()=='.xlsx':
        wb=openpyxl.Workbook();ws=wb.active;ws.title='員工資料'
        ws.append(HEADERS)
        for row in rows:ws.append(row)
        for row in ws:
            for c in row:
                c.data_type='s';c.number_format='@'
                c.font=Font(name='Microsoft JhengHei',size=11)
                c.alignment=Alignment(vertical='center')
        for c in ws[1]:
            c.font=Font(name='Microsoft JhengHei',size=11,bold=True,color='FFFFFF')
            c.fill=PatternFill('solid',fgColor='174B66')
        for i,(h,k) in enumerate(FIELDS,1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=24 if k in IDENTIFIERS else 20
        ws.freeze_panes='C2';ws.auto_filter.ref=ws.dimensions;ws.row_dimensions[1].height=30
        help_sheet=wb.create_sheet('填寫說明')
        for line in [
            '請保留員工資料工作表與全部表頭；每列一位員工。',
            '新增：員工代碼留空自動編號，或填入未使用的代碼；更新：保留現有員工代碼。',
            '身分填公職、勞工或其他；V代表勾選，空白代表未勾選。',
            '預設投保額填非負金額，最多三位小數；日期填西元YYYY-MM-DD。',
            '更新會使用該列全部欄位，空白可清除原欄位；未列入的員工不會刪除。',
            '帳號、身分證及投保單位代號請保持文字格式，以保留開頭的0。',
            '姓名不可空白；身分證字號可留空待補，填寫時須10碼且不可重複。',
            '新增人員後重新開啟匯入作業；已保存批次與草稿保留原有人員快照。',
            '建議使用xlsx；CSV請以文字方式匯入Excel，避免Excel自動改變帳號。']:
            help_sheet.append([line])
        help_sheet.column_dimensions['A'].width=115
        wb.save(path);wb.close()
    else:raise ValueError('請使用 .xlsx 或 .csv 格式。')
    return len(rows)

def read_rows(path):
    path=Path(path)
    if path.stat().st_size>50*1024*1024:raise ValueError('檔案不可超過50MB。')
    if path.suffix.lower()=='.csv':
        data=path.read_bytes()
        try:text=data.decode('utf-8-sig')
        except UnicodeDecodeError:
            try:text=data.decode('cp950')
            except UnicodeDecodeError:raise ValueError('CSV請存成UTF-8或繁體中文Big5編碼。')
        rows=list(csv.reader(io.StringIO(text)))
        rows=[[v[1:] if len(v)>1 and v[0]=="'" and v[1] in "=+-@'\t\r\n" else v for v in row] for row in rows]
    elif path.suffix.lower()=='.xlsx':
        wb=openpyxl.load_workbook(path,read_only=True,data_only=False)
        try:
            ws=wb['員工資料'] if '員工資料' in wb.sheetnames else wb.worksheets[0]
            if ws.max_row and ws.max_row>10001:raise ValueError('單次最多匯入10000位員工，請移除多餘空白列。')
            rows=[]
            for row in ws:
                if any(c.data_type=='f' for c in row):raise ValueError('員工資料不可含公式，請貼上為值後匯入。')
                rows.append([c.value for c in row])
        finally:wb.close()
    else:raise ValueError('僅支援.xlsx與.csv；舊版.xls請先另存成.xlsx。')
    if not rows:raise ValueError('檔案沒有資料。')
    if len(rows)>10001:raise ValueError('單次最多匯入10000位員工。')
    return rows

def preview_employees(store,path):
    rows=read_rows(path);headers=[str(v or '').strip() for v in rows[0]]
    missing=[h for h in HEADERS if h not in headers]
    if missing:raise ValueError('缺少欄位：'+ '、'.join(missing)+'。請先匯出員工資料作為範本。')
    if any(headers.count(h)!=1 for h in HEADERS):raise ValueError('表頭不可重複。')
    existing=store.employees();by_code={e['employee_code']:e for e in existing}
    reserved=set(by_code);seen=set();people=[];errors=[]
    known_names={e['name'].strip() for e in existing};next_code=1
    # Reserve supplied codes before generating numbers for blank codes.
    ci=headers.index('員工代碼')
    reserved.update(str(row[ci]).strip() for row in rows[1:] if len(row)>ci and row[ci] is not None)
    for rowno,row in enumerate(rows[1:],2):
        if not any(v is not None and str(v).strip() for v in row):continue
        try:
            e={}
            for h,k in FIELDS:
                idx=headers.index(h);v=row[idx] if idx<len(row) else None
                if k in IDENTIFIERS and v is not None and not isinstance(v,str):
                    raise ValueError(h+'須設為文字格式，避免帳號或代碼遺失開頭的0。')
                if isinstance(v,(date,datetime)):v=v.strftime('%Y-%m-%d')
                text='' if v is None else str(v).strip()
                if k in FLAGS:
                    if text.upper() in {'V','✓','✔','1','TRUE','是','在職','啟用'}:v=1
                    elif text.upper() in {'','0','FALSE','否','離職','停用'}:v=0
                    else:raise ValueError(h+'請填V或留空。')
                elif k=='default_insurance_milli':v=milli(text or '0')
                elif k=='employment_type':
                    if text not in TYPES:raise ValueError('身分請填公職、勞工或其他。')
                    v=TYPES[text]
                elif k in {'employed_on','left_on'}:v=valid_date(text) if text else None
                else:v=text
                e[k]=v
            if not e['name']:raise ValueError('姓名不可空白。')
            if e['national_id'] and len(e['national_id'])!=10:raise ValueError('身分證字號須10碼，或留空待補。')
            if e['employed_on'] and e['left_on'] and e['left_on']<e['employed_on']:raise ValueError('退休(離職)日期不可早於到職日期。')
            code=e['employee_code']
            if not code:
                if e['name'] in known_names:raise ValueError('已有同名員工，更新請填原員工代碼；確為不同人請指定新的員工代碼。')
                while f'E{next_code:03d}' in reserved:next_code+=1
                code=e['employee_code']=f'E{next_code:03d}';reserved.add(code)
            if code in seen:raise ValueError('檔案中員工代碼重複：'+code)
            seen.add(code);old=by_code.get(code)
            e['id']=old['id'] if old else uid()
            people.append({'row':rowno,'action':'更新' if old else '新增','employee':e});known_names.add(e['name'])
        except ValueError as exc:errors.append(f'第{rowno}列：{exc}')
    identities={e['national_id']:e['employee_code'] for e in existing if e.get('national_id')}
    # Require a code for existing identities; never merge people by name.
    for item in people:
        e=item['employee'];nid=e['national_id'];code=e['employee_code']
        if nid and nid in identities and identities[nid]!=code:
            errors.append(f"第{item['row']}列：身分證字號已由員工代碼{identities[nid]}使用；更新請保留原員工代碼。")
        elif nid:identities[nid]=code
    final={e['employee_code']:e for e in existing}
    final.update({x['employee']['employee_code']:x['employee'] for x in people})
    if sum(e['active'] and e['tax_difference_role'] for e in final.values())>1:
        errors.append('在職醫師差額扣稅人員最多一位，請先取消其他人員的勾選。')
    if errors:raise ValueError('\n'.join(errors[:30])+ ('\n其餘錯誤請修正後再檢查。' if len(errors)>30 else ''))
    if not people:raise ValueError('沒有可匯入的員工。')
    return {'people':people,'baseline':digest(existing),'filename':Path(path).name,'sha256':digest(Path(path).read_bytes())}

def commit_employees(store,preview):
    if digest(store.employees())!=preview['baseline']:raise ValueError('員工資料已變動，請重新匯入並預覽。')
    backup=store.path.parent/'backups'/('員工批次匯入前_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'.sqlite')
    store.backup(backup)
    with store.db:
        store.db.execute('BEGIN IMMEDIATE')
        if digest(store.employees())!=preview['baseline']:raise ValueError('員工資料已變動，請重新預覽。')
        for item in preview['people']:store._save_employee(item['employee'])
        store._touch()
        store.audit('employees_import','employees','bulk',None,{'file':preview['filename'],'sha256':preview['sha256'],'count':len(preview['people']),'backup':str(backup)},'使用者確認批次匯入；已保存批次快照不變')
    return backup
