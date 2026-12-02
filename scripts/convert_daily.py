"""需給日報橫向日期版轉換器。放入 scripts/convert_daily.py 使用。"""
from common import *

# 以原始報表固定區塊與列名核對，避免抓錯庫存金額項目。
def _date(v):
    if isinstance(v,(datetime,date)):
        return v.date() if isinstance(v,datetime) else v
    if v is None: return None
    try: return datetime.strptime(str(v).strip()[:10].replace('-','/'),'%Y/%m/%d').date()
    except ValueError: return None

def _dates(ws,header_row,start_col):
    """Read dates, resolving same-workbook =日期!C2 references when cached dates are invalid."""
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    from openpyxl import load_workbook
    from pathlib import Path
    import re
    result=[]
    formula_ws=None
    if getattr(ws, '_daily_source_path', None):
        formula_ws=ws._daily_formula_sheet
    for col in range(start_col,ws.max_column+1):
        dt=_date(ws.cell(header_row,col).value)
        if dt is None and formula_ws is not None:
            formula=formula_ws.cell(header_row,col).value
            match=re.fullmatch(r"=['\"]?日期['\"]?!\$?([A-Z]+)\$?(\d+)",str(formula or '').strip(),re.I)
            if match:
                ref=f'{match.group(1)}{match.group(2)}'
                dt=_date(ws._daily_date_sheet[ref].value)
        if dt is not None:result.append((col,dt))
    return result

def _metric(out,ws,header_row,start_col,data_row,kpi,unit,source,cutoff,validator=None,target_by_month=None):
    dated=[(col,dt,number(ws.cell(data_row,col).value)) for col,dt in _dates(ws,header_row,start_col) if dt<=cutoff]
    # 月內尚未出現有效非零實績時，整月的預設零值不視為已發布資料。
    # 尚未有正值前的零通常是報表預設值；正式開工後的零才保留。
    first_valid={}
    for col,dt,v in dated:
        if v is not None and v>0 and (validator is None or validator(v)):
            key=(dt.year,dt.month)
            first_valid[key]=min(first_valid.get(key,dt),dt)
    for col,dt,v in dated:
        # 供應率 0% 是已發布日期的有效資料（如休假日），不可跳過。
        if kpi not in ('全省供應率日推移','BO點數日推移') and dt<first_valid.get((dt.year,dt.month),date.max): continue
        if v is None: continue
        if validator and not validator(v): continue
        out.append(dict(year=dt.year,month=dt.month,kpi=kpi,
            item=f'{dt.year}/{dt.month}/{dt.day}',actual=v,
            target=(target_by_month or {}).get((dt.year,dt.month)),last=None,
            unit=unit,source=source))

def _check(ws,row,col,label):
    v=str(ws.cell(row,col).value or '').replace(' ','').replace('　','')
    if label not in v:
        raise ValueError(f'{ws.title}!{ws.cell(row,col).coordinate} 應為「{label}」，實際是「{v}」；報表格式可能已改版')



def _restore_formula_caches(cached, formula):
    """Repair only supported same-workbook references on daily output sheets.

    Never evaluate arbitrary Excel expressions. Fail closed on unsupported formula
    forms and leave unrelated cells and KPI logic untouched.
    """
    import re
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.utils.datetime import from_excel
    from datetime import time

    refs = re.compile(r"^=(?:'([^']+)'|([^'!]+))!\$?([A-Z]+)\$?(\d+)$", re.I)
    funcs = re.compile(r"^=(ROUND|VALUE)\((.+?)(?:,\s*(\d+))?\)$", re.I)
    sums = re.compile(r"^=SUM\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$", re.I)
    # Inventory totals are simple additions of cells in the same column.
    # The source workbook may contain valid values but zeroed cached formulas.
    additions = re.compile(r"^=\$?([A-Z]+)\$?(\d+)(?:\+\$?([A-Z]+)\$?(\d+))+$", re.I)
    memo = {}
    def value(sheet, address, seen=frozenset()):
        key=(sheet,address)
        if key in memo:return memo[key]
        if key in seen:raise ValueError(f'循環公式：{sheet}!{address}')
        old=cached[sheet][address].value
        expression=formula[sheet][address].value
        if not isinstance(expression,str) or not expression.startswith('='):
            return old
        seen=seen|{key}
        m=refs.fullmatch(expression.strip())
        if m:
            target=m.group(1) or m.group(2)
            result=value(target,m.group(3)+m.group(4),seen)
        else:
            m=funcs.fullmatch(expression.strip())
            if m:
                fn,inner,precision=m.groups()
                result=eval_inner(sheet,inner,seen)
                if result is not None and fn.upper()=='ROUND':
                    result=round(float(result),int(precision or 0))
                elif result is not None and fn.upper()=='VALUE':
                    try:result=float(result)
                    except (ValueError,TypeError):result=None
            else:
                m=sums.fullmatch(expression.strip())
                if m:
                    c1,r1,c2,r2=m.groups()
                    from openpyxl.utils.cell import column_index_from_string, get_column_letter
                    vals=[value(sheet,f'{get_column_letter(c)}{r}',seen) for c in range(column_index_from_string(c1),column_index_from_string(c2)+1) for r in range(int(r1),int(r2)+1)]
                    result=sum(float(v) for v in vals if isinstance(v,(int,float))) if all(v is not None for v in vals) else None
                elif additions.fullmatch(expression.strip()):
                    terms=re.findall(r'\$?([A-Z]+)\$?(\d+)',expression.strip()[1:],re.I)
                    vals=[value(sheet,f'{col}{row}',seen) for col,row in terms]
                    result=sum(float(v) for v in vals) if all(isinstance(v,(int,float)) for v in vals) else None
                else:return old
        memo[key]=result
        return result
    def eval_inner(sheet,expression,seen):
        m=refs.fullmatch('='+expression.strip())
        if m:return value(m.group(1) or m.group(2),m.group(3)+m.group(4),seen)
        try:return float(expression)
        except ValueError:return None

    repairs=[]
    for name,header,first,rows in (
        ('當月份',3,9,[*range(5,32),*range(40,48),*range(89,97)]),
        ('附件一(A庫存金額)',4,4,[6,7,8,9]),
        ('附件二(期貨)',4,3,[*range(6,27)]),
    ):
        ws=cached[name]
        for col in range(first,ws.max_column+1):
            for r in [header,*rows]:
                cell=ws.cell(r,col)
                if cell.value not in (None,0,time(0,0)):continue
                resolved=value(name,cell.coordinate)
                if r==header and isinstance(resolved,(int,float)):
                    try:resolved=from_excel(resolved,cached.epoch)
                    except (ValueError,OverflowError):continue
                if resolved is None or resolved==cell.value:continue
                if r!=header and not isinstance(resolved,(int,float)):continue
                cell.value=resolved
                repairs.append((name,cell.coordinate))
    print(f'公式快取補正：{len(repairs)} 格（僅支援已確認的日期／來源／加總公式）')

def convert(path):
    path=Path(path)
    wb=load_workbook(path,data_only=True,read_only=False)
    for name in ('當月份','附件一(A庫存金額)','附件二(期貨)'):
        if name not in wb.sheetnames: raise ValueError(f'{path.name}：缺少工作表「{name}」')
    main=wb['當月份']; a=wb['附件一(A庫存金額)']; future=wb['附件二(期貨)']
    formula_book=load_workbook(path,data_only=False,read_only=False)
    _restore_formula_caches(wb,formula_book)
    if '日期' in wb.sheetnames:
        main._daily_source_path=path
        main._daily_date_sheet=wb['日期']
        main._daily_formula_book=load_workbook(path,read_only=False,data_only=False)
        main._daily_formula_sheet=main._daily_formula_book['當月份']
    _check(main,5,1,'管理全商品')
    _check(main,6,2,'主商品')
    _check(main,13,2,'其他')
    _check(main,18,2,'LEXUS零件')
    _check(main,26,3,'二通路零件')
    _check(main,47,1,'TOYOTA全商品')
    _check(main,96,1,'TOYOTA全商品')
    _check(a,9,1,'總計')
    _check(future,19,1,'合計')
    _check(future,26,1,'合計')
    # 以管理全商品最後一個正值日期決定正式截止日，排除尚未更新的未來零值。
    valid=[dt for col,dt in _dates(main,3,9) if (number(main.cell(5,col).value) or 0)>0]
    if not valid: raise ValueError(f'{path.name}：找不到管理全商品有效日期')
    cutoff=max(valid)
    # For dated daily files, the official cutoff is the day before the report date.
    # Do not publish future/preliminary values even if cells contain nonzero formulas.
    import re
    from datetime import timedelta
    match=re.search(r'需給日報-(\d{1,2})-(\d{1,2})(?:\s*\(\d+\))?$',path.stem)
    if match:
        month,day=map(int,match.groups()[:2])
        report_dates=[]
        for year in (cutoff.year-1,cutoff.year,cutoff.year+1):
            try: report_dates.append(date(year,month,day))
            except ValueError: pass
        report_date=min(report_dates,key=lambda d:abs((d-cutoff).days))
        expected=report_date-timedelta(days=1)
        if expected not in valid:
            raise ValueError(f'{path.name}：缺少報表日前一天 {expected} 的有效資料')
        cutoff=expected
    out=[]
    # 庫存金額：依使用者指定口徑，只取「主商品＋其他」。
    # 不包含 LEXUS 零件、二通路零件，也不採管理全商品總額。
    for col,dt in _dates(main,3,9):
        if dt>cutoff: continue
        primary=number(main.cell(6,col).value)
        other=number(main.cell(13,col).value)
        if primary is None or other is None: continue
        if primary<0 or other<0: continue
        value=primary+other
        if value<=0: continue
        out.append(dict(year=dt.year,month=dt.month,kpi='庫存金額日推移',
            item=f'{dt.year}/{dt.month}/{dt.day}',actual=value,target=None,last=None,
            unit='元',source=path.name))
    # 供應率目標：當月份表第 38 列的 YYYY/M 對應第 47 列 TOYOTA全商品。
    # 每月各自取目標，絕不沿用上月或硬編碼。
    supply_targets={}
    for col in range(1,9):
        label=str(main.cell(38,col).value or '').strip()
        match=__import__('re').fullmatch(r'(20\d{2})/(\d{1,2})',label)
        target=number(main.cell(47,col).value)
        if target is None or not 0<target<=100:
            continue
        if match:
            key=(int(match.group(1)),int(match.group(2)))
        elif col==5 and str(formula_book['當月份'].cell(38,5).value).strip().upper()=='=E3' and str(formula_book['當月份'].cell(3,5).value).replace(' ','').upper()=='=YEAR(日期!C2)&"/"&MONTH(日期!C2)':
            # 11/14 日報的月份標題公式快取錯誤（1900/1），但 E5 是當月目標欄。
            # 僅在原始公式確認為「日期!C2 當月」時，採已驗證截止日的年月。
            key=(cutoff.year,cutoff.month)
        else:
            continue
        supply_targets[key]=target
    _metric(out,main,38,9,47,'全省供應率日推移','%',path.name,cutoff,lambda x:0<=x<=100,target_by_month=supply_targets)
    _metric(out,main,87,9,96,'BO點數日推移','點',path.name,cutoff,lambda x:x>=0)
    # 首頁 KPI 使用原始日報「合計」欄的當月累計值，不採最新一天的實績。
    # 供應率為正式加權統計，絕不可用逐日百分比算術平均替代。
    def append_official_total(header_row, data_row, kpi, unit, check):
        columns=[c for c in range(1,main.max_column+1) if str(main.cell(header_row,c).value or '').strip()=='合計']
        if len(columns)!=1:
            raise ValueError(f'{path.name}：{kpi} 找不到唯一的合計欄')
        value=number(main.cell(data_row,columns[0]).value)
        if value is None or not check(value):
            raise ValueError(f'{path.name}：{kpi} 合計數值異常：{value}')
        out.append(dict(year=cutoff.year,month=cutoff.month,kpi=kpi,
            item=f'{cutoff.year}/{cutoff.month}/{cutoff.day}',actual=value,
            target=supply_targets.get((cutoff.year,cutoff.month)) if unit=='%' else None,
            last=None,unit=unit,source=path.name))
    append_official_total(38,47,'全省供應率當月累計','%',lambda v:0<=v<=100)
    append_official_total(87,96,'BO點數當月累計','點',lambda v:v>=0)
    # 第二層每日商品別：與第一層使用相同工作表、日期及截止日。
    # 以第一層已發布的日期為準，避免 Excel 未來日期的預設 0 被誤認為實績。
    detail_specs=(
        ('全省供應率日推移','全省供應率日明細',38,range(40,47),'%'),
        ('BO點數日推移','BO點數日明細',87,range(89,96),'點'),
    )
    for summary_kpi,detail_kpi,header,product_rows,unit in detail_specs:
        published={(r['year'],r['month'],int(r['item'].split('/')[-1])) for r in out if r['kpi']==summary_kpi}
        for col,dt in _dates(main,header,9):
            if dt>cutoff or (dt.year,dt.month,dt.day) not in published:continue
            for row in product_rows:
                item=' '.join(str(main.cell(row,1).value or '').split())
                value=number(main.cell(row,col).value)
                if not item or value is None:continue
                if unit=='%' and not 0<=value<=100:continue
                if unit=='點' and value<0:continue
                out.append(dict(year=dt.year,month=dt.month,day=dt.day,
                    kpi=detail_kpi,item=item,actual=value,target=(number(main.cell(row,5).value) if unit=='%' else None),last=None,
                    unit=unit,source=path.name))

    # 庫存金額第二層：主商品及其他八個商品別，與總額相同的正式日期。
    inventory_rows=(7,8,9,10,12,15,16,17)  # 排除 C 日野及 E 噴射泵
    for col,dt in _dates(main,3,9):
        if dt>cutoff: continue
        for row in inventory_rows:
            v=number(main.cell(row,col).value)
            if v is None or v<0: continue
            item=' '.join(str(main.cell(row,3).value or '').split())
            if not item: continue
            out.append(dict(year=dt.year,month=dt.month,day=dt.day,kpi='庫存金額日明細',
                item=item,actual=v,target=number(main.cell(row,5).value),
                last=number(main.cell(row,4).value),unit='元',source=path.name))
    # A 類庫存來源 1/3/4：目標位於 C 欄，日期由 D 欄開始。
    for col,dt in _dates(a,4,4):
        if dt>cutoff: continue
        for row in (6,7,8):
            imp=str(a.cell(row,2).value or '').strip()
            if imp not in ('1','3','4'): continue
            v=number(a.cell(row,col).value)
            if v is None or v<0: continue
            out.append(dict(year=dt.year,month=dt.month,day=dt.day,kpi='A類庫存日明細',
                item='來源'+imp,actual=v,target=number(a.cell(row,3).value),last=None,
                unit='元',source=path.name))
    # 月末日報的 Average 是正式月平均（不是 11/30 期末值）。
    # 僅當截止日為該月最後一天才發布為「已完成月份」的月平均。
    # 依 Average 標題及進口別定位，不硬編 AI6:AI8。
    import calendar
    if cutoff.day == calendar.monthrange(cutoff.year, cutoff.month)[1]:
        average_cols=[]
        for header in a.iter_rows(min_row=1,max_row=min(5,a.max_row)):
            for cell in header:
                if str(cell.value or '').strip().casefold() == 'average':
                    average_cols.append(cell.column)
        if len(set(average_cols)) != 1:
            raise ValueError(f'{path.name}：附件一找不到唯一 Average 欄')
        avg_col=average_cols[0]
        averages={}
        # 限定第一個「商品別／進口別」表格，避免工作表下方其他區塊重複來源編號。
        heading_rows=[r for r in range(1,min(a.max_row,15)+1)
                      if '商品別' in str(a.cell(r,1).value or '')
                      and '進口別' in str(a.cell(r,2).value or '')]
        if not heading_rows:raise ValueError(f'{path.name}：找不到附件一來源別表頭')
        start_row=heading_rows[0]+1
        end_row=next((r for r in range(start_row,min(a.max_row,start_row+20)+1)
                     if '總計' in str(a.cell(r,1).value or '')),None)
        if end_row is None:raise ValueError(f'{path.name}：無法辨識附件一來源別總計列')
        for row in range(start_row,end_row):
            if str(a.cell(row,1).value or '').strip().upper()!='A': continue
            imp=str(a.cell(row,2).value or '').strip()
            if imp not in ('1','3','4'): continue
            if imp in averages:raise ValueError(f'{path.name}：附件一來源{imp}重複')
            avg=number(a.cell(row,avg_col).value)
            if avg is None or avg<0: raise ValueError(f'{path.name}：附件一來源{imp}的Average無效')
            averages[imp]=avg
        if set(averages)!=set(('1','3','4')):
            raise ValueError(f'{path.name}：附件一Average缺少A類來源1/3/4')
        for imp,avg in averages.items():
            out.append(dict(year=cutoff.year,month=cutoff.month,kpi='A類進口別月平均',
                item='來源'+imp,actual=avg,target=None,last=None,unit='元',
                source=path.name+'／附件一 Average'))
    # 完整月份：附件二第一區 Average 是正式「期貨金額」月平均，不能取月底值。
    # 第一區止於第一個「合計」，不得納入第二區 D/LEXUS。
    if cutoff.day == calendar.monthrange(cutoff.year, cutoff.month)[1]:
        avg_headers=[cell.column for cell in future[4] if str(cell.value or '').strip().lower()=='average']
        if len(set(avg_headers))!=1:
            raise ValueError(f'{path.name}：附件二第一區找不到唯一 Average 欄')
        avcol=avg_headers[0]
        first_total=next((r for r in range(6,future.max_row+1)
                          if str(future.cell(r,1).value or '').strip()=='合計'),None)
        if first_total is None:raise ValueError(f'{path.name}：附件二第一區缺少合計')
        future_averages=[]
        for row_no in range(6,first_total):
            product=str(future.cell(row_no,1).value or '').strip().upper()
            import_code=str(future.cell(row_no,2).value or '').strip()
            if not product or not import_code:continue
            val=number(future.cell(row_no,avcol).value)
            if val is None or val<0:raise ValueError(f'{path.name}：附件二 {product}-{import_code} Average 無效')
            future_averages.append((f'{product}-{import_code}',val))
        if len({key for key,_ in future_averages})!=len(future_averages):
            raise ValueError(f'{path.name}：附件二第一區重複商品/進口別')
        total=number(future.cell(first_total,avcol).value)
        if total is None or abs(sum(v for _,v in future_averages)-total)>max(1,abs(total)*0.00001):
            raise ValueError(f'{path.name}：附件二第一區 Average 與合計不相符')
        for item,actual in future_averages:
            out.append(dict(year=cutoff.year,month=cutoff.month,kpi='期貨第一區月平均',
                item=item,actual=actual,target=None,last=None,unit='元',source=path.name+'／附件二第一區 Average'))
    # A 類各進口別年度月目標：同一份日報內有獨立目標工作表。
    # 逐月依月份標題搜尋，不使用固定欄位，也不將目標加到實績。
    target_sheet_name='A類各進口別庫存金額目標'
    if target_sheet_name in wb.sheetnames:
        tws=wb[target_sheet_name]
        month_columns={}
        for tr in tws.iter_rows(min_row=1,max_row=min(5,tws.max_row)):
            seen={}
            for cell in tr:
                raw=cell.value
                try: month=int(raw)
                except (TypeError,ValueError): continue
                if 1<=month<=12 and (isinstance(raw,(int,float)) or str(raw).strip()==str(month)):
                    seen[month]=cell.column
            if len(seen)==12:
                month_columns=seen
                break
        if not month_columns:
            raise ValueError(f'{path.name}：A類來源別月目標缺少完整的 1～12 月標題')
        source_rows={}
        for tr in tws.iter_rows(min_row=1,max_row=tws.max_row):
            label=str(tr[0].value or '').strip().upper().replace(' ','')
            m=re.match(r'^A([134])(?:TMC|KZ|TMAP|$)',label)
            if m:
                if m.group(1) in source_rows:
                    raise ValueError(f'{path.name}：A類月目標來源{m.group(1)}重複')
                source_rows[m.group(1)]=tr[0].row
        if set(source_rows)!=set(('1','3','4')):
            raise ValueError(f'{path.name}：A類月目標缺少來源1/3/4')
        for imp,row in sorted(source_rows.items()):
            for mo,col in sorted(month_columns.items()):
                target=number(tws.cell(row,col).value)
                if target is None or target<0:
                    raise ValueError(f'{path.name}：來源{imp} {mo}月目標無效')
                out.append(dict(year=cutoff.year,month=mo,kpi='A類進口別月目標',
                    item='來源'+imp,actual=target,target=None,last=None,unit='元',
                    source=path.name+'／'+target_sheet_name))
    # 期貨第一區 TOYOTA 商品別+進口別；零值為有效值，不可略過。
    future_product_names={'A':'A 豐田','N':'N 用品補修件'}
    for col,dt in _dates(future,4,3):
        if dt>cutoff: continue
        for row in range(6,19):
            prod=str(future.cell(row,1).value or '').strip()
            imp=str(future.cell(row,2).value or '').strip()
            if not prod or not imp: continue
            v=number(future.cell(row,col).value)
            if v is None or v<0: continue
            out.append(dict(year=dt.year,month=dt.month,day=dt.day,kpi='期貨金額日明細',
                item=f'{future_product_names.get(prod.upper(),prod)} / 來源{imp}',actual=v,target=None,last=None,unit='元',source=path.name))
    _metric(out,a,4,4,9,'A類庫存日推移','元',path.name,cutoff,lambda x:x>0)
    # 期貨金額：依正式 KPI 定義，只取附件二第一區 TOYOTA「合計」，不再加上第二區 D/LEXUS。
    for col,dt in _dates(future,4,3):
        if dt>cutoff: continue
        v=number(future.cell(19,col).value)
        if v is None: continue
        if v<=0: continue
        out.append(dict(year=dt.year,month=dt.month,kpi='期貨金額日推移',
            item=f'{dt.year}/{dt.month}/{dt.day}',actual=v,target=None,last=None,
            unit='元',source=path.name))
    formula_book.close()
    wb.close()
    if not out: raise ValueError(f'{path.name}：無有效日報資料')
    # daily 資料每一日須保留，不可使用 common.dedupe()（其 key 未包含日期）。
    unique={}
    for r in out: unique[(r['year'],r['month'],r.get('day'),r['kpi'],r['item'])]=r
    print(f'{path.name}：正式資料截止 {cutoff}，取得 {len(unique)} 筆日報 KPI')
    return list(unique.values())
