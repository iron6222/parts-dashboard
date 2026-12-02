import argparse,datetime,sys,re
from common import *
from convert_yangmei import convert as yangmei
from convert_taichung import convert as taichung
from convert_renwu import convert as renwu
from convert_daily import convert as daily
from convert_monthly import convert as monthly, convert_daily_history
from convert_finance import convert as finance, validate as validate_finance

PARSERS={'yangmei':yangmei,'taichung':taichung,'renwu':renwu,'daily':daily,'monthly':monthly}
def validate(rows,area):
    if not rows:raise ValueError(f'{area}: 沒有有效資料')
    for r in rows:
        if not 2000<=r['year']<=2100 or not 1<=r['month']<=12:raise ValueError(f'{area}: 年月異常 {r}')
        if r.get('actual') is None:raise ValueError(f'{area}: 實績缺值 {r}')
        if r.get('unit')=='%' and not (0<=r['actual']<=(250 if r.get('category')=='庫位使用率' else 100)):raise ValueError(f'{area}: 百分比異常 {r}')
    keys=[(r['year'],r['month'],r.get('day'),r['kpi'],r.get('item','')) if area.startswith('daily') else canonical_key(r) for r in rows]
    if len(keys)!=len(set(keys)):raise ValueError(f'{area}: 重複 KPI 鍵')

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--area',choices=[*PARSERS,'finance','all'],default='all');args=ap.parse_args()
    areas=list(PARSERS) if args.area=='all' else ([args.area] if args.area!='finance' else [])
    reports={}; data={}
    for area in areas:
        paths=files(area)
        if not paths:
            print(f'略過 {area}：沒有新 Excel；沿用既有 JSON');continue
        rows=[]
        accepted=[]
        rejected=[]
        if area == 'daily':
            # Archived Excel reports are cumulative snapshots. Only the newest report
            # covering each reporting month is needed; Dec 1 belongs to November.
            # This also prevents repeatedly opening dozens of near-identical files.
            from datetime import date as _select_date, timedelta as _timedelta
            latest_by_month={}
            undated=[]
            for candidate_path in paths:
                m=re.search(r'-(\d{1,2})-(\d{1,2})(?:\s*\(\d+\))?$',candidate_path.stem)
                if not m:
                    undated.append(candidate_path);continue
                report_month,report_day=map(int,m.groups())
                # Infer calendar year from the current reporting window and nearby dates.
                today=_select_date.today()
                options=[]
                for year in (today.year-1,today.year,today.year+1):
                    try: options.append(_select_date(year,report_month,report_day))
                    except ValueError: pass
                if not options:
                    undated.append(candidate_path);continue
                report_date=min(options,key=lambda d:abs((d-today).days))
                period=(report_date-_timedelta(days=1)).strftime('%Y-%m')
                old=latest_by_month.get(period)
                if old is None or (report_date,candidate_path.name)>(old[0],old[1].name):
                    latest_by_month[period]=(report_date,candidate_path)
            # Keep a legacy non-dated file only if there is no dated file.
            paths=[v[1] for v in latest_by_month.values()]
            if not paths:paths=undated
            print('日報各月最新快照：',', '.join(x.name for x in paths),flush=True)
            # 單份日報故障不可拖垮其他模組；但不可讓舊日報覆蓋較新的正式資料。
            # 每份報表各自解析，僅保留成功解析且符合資料日期的版本。
            from datetime import date as _date
            candidates=[]
            for path in paths:
                print(f'解析 {path.relative_to(ROOT)}', flush=True)
                try:
                    parsed=PARSERS[area](path)
                    validate(parsed, f'daily/{path.name}')
                    dates=[]
                    for r in parsed:
                        if r.get('kpi') in ('A類進口別月目標','A類進口別月平均','期貨第一區月平均'):
                            continue  # 年度目標為月份資料，不參與日報截止日期判斷
                        y,m,d=(int(r['year']),int(r['month']),int(r['day'])) if r.get('day') is not None else map(int,r['item'].split('/'))
                        dates.append(_date(y,m,d))
                    latest=max(dates)
                    # 支援舊檔名「需給日報-DD」及新檔名「需給日報-MM-DD」。
                    # 以 Excel 實際截止日為準，檔名只用來驗證報表日期是否合理。
                    match=re.fullmatch(r'(?:需給日報|(?:#U[0-9a-fA-F]{4})+)-(?:(\d{1,2})-)?(\d{1,2})(?:\s*\(\d+\))?', path.stem)
                    if match:
                        month_text, day_text = match.groups()
                        report_day=int(day_text)
                        if month_text:
                            report_month=int(month_text)
                            # Excel 通常截至報表日的前一天；允許跨月、跨年。
                            report_dates=[]
                            for year in (latest.year-1,latest.year,latest.year+1):
                                try: report_dates.append(_date(year,report_month,report_day))
                                except ValueError: pass
                            if not report_dates:
                                raise ValueError(f'檔名日期不合法：{path.name}')
                            report_date=min(report_dates,key=lambda d:abs((d-latest).days))
                            lag=(report_date-latest).days
                            if not 0<=lag<=3:
                                raise ValueError(f'檔名報表日 {report_date} 與正式截止日 {latest} 不符（差 {lag} 天）')
                        elif not 1<=report_day<=31:
                            raise ValueError(f'檔名日期不合法：{path.name}')
                        # 舊檔名不含月份，不以當前月份推斷；只用資料日期排序。
                    candidates.append((latest,path,parsed))
                except Exception as exc:
                    rejected.append({'file':path.name,'reason':str(exc)})
                    print(f'警告：略過異常日報 {path.name}：{exc}',flush=True)
            if rejected:
                # A newly downloaded daily report must not silently fail while older data gets deployed.
                # Fail closed for dated reports newer than the latest successfully parsed report.
                import re as _re
                best=max((x[0] for x in candidates),default=None)
                for err in rejected:
                    m=_re.search(r'需給日報-(\d{1,2})-(\d{1,2})',err['file'])
                    if m and best:
                        year=best.year
                        dates=[]
                        for y in (year-1,year,year+1):
                            try:dates.append(_date(y,int(m.group(1)),int(m.group(2))))
                            except ValueError:pass
                        if dates and min(dates,key=lambda d:abs((d-best).days))>best:
                            raise ValueError(f'最新日報解析失敗，禁止舊資料部署：{err}')
                if not candidates:raise ValueError(f'所有日報解析失敗：{rejected}')
            if candidates:
                # 優先採用資料截止日最新的一份完整日報，避免同月份舊資料覆蓋新資料。
                latest,path,rows=max(candidates,key=lambda x:(x[0],x[1].name))
                # Select the newest validated snapshot independently for each month.
                # The most recent December report must not erase November history.
                by_month={}
                annual_goals={}
                # 月目標是跨全年的靜態資料，不可讓12月日報的目標列
                # 覆蓋掉11月已歸檔的30天日報與正式Average。
                for report_cutoff,report_path,parsed in sorted(candidates,key=lambda x:(x[0],x[1].name)):
                    grouped={}
                    for r in parsed:
                        if r['kpi']=='A類進口別月目標':
                            annual_goals[(r['year'],r['month'],r['item'])]=r
                            continue
                        key=(int(r['year']),int(r['month']))
                        grouped.setdefault(key,[]).append(r)
                    for period,period_rows in grouped.items():
                        old=by_month.get(period)
                        # 只按該月份實際內容選取最近快照，避免跨年目標誤覆蓋。
                        if old is None or report_cutoff>=old[0]:
                            by_month[period]=(report_cutoff,period_rows,report_path.name)
                rows=[r for _cutoff,part,_name in by_month.values() for r in part] + list(annual_goals.values())
                accepted=[v[2] for v in by_month.values()]
                existing=load_json(ROOT/'data'/'ordering_daily.json',{}).get('rows',[])
                if existing:
                    existing_dates=[]
                    for r in existing:
                        try:
                            y,m,d=(int(r['year']),int(r['month']),int(r['day'])) if r.get('day') is not None else map(int,r['item'].split('/'))
                            existing_dates.append(_date(y,m,d))
                        except (KeyError,ValueError,TypeError):pass
                    if existing_dates and max(existing_dates)>latest:
                        print(f'警告：既有 JSON 截止日 {max(existing_dates)} 比新檔 {latest} 晚，保留既有 JSON',flush=True)
                        rows=[]
                    else:
                        # Only merge an existing month if it is newer than our snapshot;
                        # otherwise a validated full-month snapshot takes precedence.
                        months={(r['year'],r['month']) for r in rows}
                        rows.extend(r for r in existing if (r['year'],r['month']) not in months)
                if rows:
                    rows=list({(r['year'],r['month'],r.get('day'),r['kpi'],r['item']):r for r in rows}.values());validate(rows,area)
                    data[area]=rows
            else:
                print('警告：沒有有效日報，沿用既有 ordering_daily.json',flush=True)
            reports[area]={'count':len(data.get(area,[])),'files':accepted,'skipped':rejected}
            continue
        for path in paths:
            print(f'解析 {path.relative_to(ROOT)}',flush=True)
            rows.extend(PARSERS[area](path))
        rows=dedupe(rows);validate(rows,area)
        data[area]=rows;reports[area]={'count':len(rows),'files':[p.name for p in paths]}
    finance_doc=None
    if args.area in ('all','finance'):
        paths=files('finance')
        if paths:
            # Only newest snapshot: never combine old complete snapshots and double-count.
            latest=max(paths,key=lambda p:(p.stat().st_mtime,p.name))
            print(f'解析收支分析 {latest.relative_to(ROOT)}')
            finance_doc=finance(latest)
            counts=validate_finance(finance_doc)
            reports['finance']={'count':sum(counts.values()),'sheets':counts,'files':[latest.name]}
        else:print('略過 finance：沒有新 Excel；沿用既有 JSON')
    # 庫存月數僅採正式 KPI Excel 的「※1 全商品（月）」。
    if args.area in ('all','monthly'):
        from convert_kpi_months import convert as convert_kpi_months
        kpi_paths=files('kpi_months')
        if kpi_paths:
            official=[]
            for path in kpi_paths:
                print(f'解析正式庫存月數 {path.relative_to(ROOT)}',flush=True)
                official.extend(convert_kpi_months(path))
            official=dedupe(official)
            validate(official,'kpi_months')
            base=data.get('monthly',load_json(ROOT/'data'/'ordering_monthly.json',{}).get('rows',[]))
            base=[r for r in base if r.get('kpi')!='庫存月數']
            merged=dedupe(base+official)
            validate(merged,'monthly')
            data['monthly']=merged
            reports['kpi_months']={'count':len(official),'files':[p.name for p in kpi_paths]}
        else:
            print('警告：沒有正式 KPI Excel；未匯入其他統計標準的庫存月數',flush=True)
    # 月平均補齊：正式月報優先；缺漏時採用次月1日Excel的 Average。
    # 絕不以月底「期末餘額」冒充「月平均」，避免改變KPI定義。
    if 'daily' in data:
        daily_rows=data['daily']
        monthly_rows=list(data.get('monthly',load_json(ROOT/'data'/'ordering_monthly.json',{}).get('rows',[])))
        additions=[]
        for yr,mo in sorted({(int(r['year']),int(r['month'])) for r in daily_rows}):
            for kpi,source,required in (
                ('A類庫存','A類進口別月平均',{'來源1','來源3','來源4'}),
                ('期貨金額','期貨第一區月平均',None)):
                # 如正式月報已有完整的同月來源明細，不更動。
                old=[r for r in monthly_rows if int(r['year'])==yr and int(r['month'])==mo and r['kpi']==kpi]
                if old:continue
                items=[r for r in daily_rows if int(r['year'])==yr and int(r['month'])==mo and r['kpi']==source]
                if not items:continue
                item_names={str(r['item']) for r in items}
                if required is not None and item_names!=required:
                    raise ValueError(f'{yr}/{mo} 的 {source} 來源數不足：{item_names}')
                if len(item_names)!=len(items):raise ValueError(f'{yr}/{mo} {source} 重複來源')
                for r in items:
                    key=str(r['item'])
                    item='進口別 '+key.replace('來源','') if kpi=='A類庫存' else key
                    target=None
                    if kpi=='A類庫存':
                        target_candidates=[d['actual'] for d in daily_rows if int(d['year'])==yr and int(d['month'])==mo and d['kpi']=='A類進口別月目標' and d['item']==key]
                        if len(set(target_candidates))==1 and target_candidates:target=target_candidates[0]
                    additions.append(dict(year=yr,month=mo,warehouse='訂貨管理',category='訂貨KPI',
                        kpi=kpi,item=item,actual=r['actual'],target=target,last=None,
                        unit='元',source=r.get('source',''),note='完整月份Excel Average；正式月報優先'))
        if additions:
            monthly_rows=dedupe(monthly_rows+additions)
            validate(monthly_rows,'monthly')
            data['monthly']=monthly_rows
            reports['daily_month_average']={'count':len(additions),'periods':sorted({f'{r["year"]}-{r["month"]:02d}' for r in additions})}
    # 先驗證所有更新，再寫檔，任何解析失敗則停止部署。
    for area,rows in data.items():
        name='ordering_daily.json' if area=='daily' else ('ordering_monthly.json' if area=='monthly' else f'{area}.json')
        save_json(ROOT/'data'/name,{'schemaVersion':1,'area':area,'rows':rows})
    # V8：逐日歷史資料與 10 月日報分開產生，不覆蓋現有 daily JSON。
    if args.area in ('all','monthly'):
        history=[]
        for path in files('monthly'):
            history.extend(convert_daily_history(path))
        if history:
            # 同日同 KPI 若重複出現在不同報表，以檔名較新的版本覆蓋。
            unique={}
            for r in history:unique[(r['year'],r['month'],r.get('day'),r['kpi'],r['item'])]=r
            history=list(unique.values())
            # 歷史日明細以日期作唯一鍵，不能套用月結 canonical_key。
            assert len(history)==len(unique)
            save_json(ROOT/'data'/'ordering_daily_history.json',{'schemaVersion':1,'rows':history})
            reports['monthly_daily']={'count':len(history)}
    if finance_doc is not None:save_json(ROOT/'data'/'finance.json',{'schemaVersion':1,**finance_doc})
    # 合併三倉；未更新倉別沿用既有資料，不能因單倉更新清空其他倉。
    warehouse=[]
    for area in ('yangmei','taichung','renwu'):
        warehouse.extend(data.get(area,load_json(ROOT/'data'/f'{area}.json',{}).get('rows',[])))
    if warehouse:save_json(ROOT/'data'/'warehouse.json',{'schemaVersion':1,'rows':dedupe(warehouse)})
    save_json(ROOT/'data'/'manifest.json',{'schemaVersion':1,'updatedAt':datetime.now(__import__("datetime").timezone.utc).isoformat(),'updated':reports,'warehouseRows':len(warehouse)})
    print('驗證完成',reports)
if __name__=='__main__':
    try:main()
    except Exception as e:print('驗證失敗，停止發布：',e,file=sys.stderr);sys.exit(1)
