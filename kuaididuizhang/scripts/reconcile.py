"""Local monthly courier reconciliation. Python >= 3.10, openpyxl."""
import argparse
import csv
import io
import json
import re
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zipfile import BadZipFile

import openpyxl as xl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel, WINDOWS_EPOCH

ID = ('运单编号','快递单号','运单号','物流单号','面单号','快递单号(运单号)')
PRICE = ('运费','运费(元)','运费（元）','结算运费','应收运费')
SEND = ('寄件日期','寄件时间','发件日期','发货日期','收件日期')
PRINT = ('打印时间','打印日期','快递单打印时间','面单打印时间')
STATE = ('回收状态','是否回收','是否已回收','面单状态','运单状态','快递单状态','单号状态','回收标记')
VOID = {'已回收','回收成功','是','已作废','作废','手工作废','1','TRUE'}
ACTIVE = {'未回收','否','未标记回收','正常','已打印','未作废','已使用','有效','0','FALSE','已签收','已揽收'}
ZERO = Decimal('0')


def require(ok, msg):
    if not ok:
        raise ValueError(msg)


def clean(x):
    return '' if x is None else str(x).strip()


def cell(row, index):
    return clean(row[index]) if index is not None and index < len(row) else ''


def sheets(path, chosen):
    if path.suffix.lower()=='.csv':
        data=path.read_bytes()
        try:
            text=data.decode('utf-8-sig')
        except UnicodeDecodeError:
            text=data.decode('gb18030')
        yield path.stem,list(csv.reader(io.StringIO(text))),WINDOWS_EPOCH
        return
    require(path.suffix.lower()=='.xlsx','文件仅支持 .xlsx 或 .csv')
    wb=xl.load_workbook(path,read_only=True,data_only=True,keep_links=False)
    try:
        for ws in wb:
            if not chosen or chosen==ws.title:
                yield ws.title,list(ws.values),wb.epoch
    finally:
        wb.close()


def table(path, chosen, bill):
    choices=[]
    for name,rows,epoch in sheets(path,chosen):
        for i,row in enumerate(rows[:80]):
            header=[re.sub(r'\s+','',clean(v)) for v in row]
            def find(keys):
                return next((header.index(k) for k in keys if k in header),None)
            cols=[find(keys) for keys in (ID,PRICE,SEND if bill else PRINT,STATE)]
            if cols[0] is not None and (not bill or cols[1] is not None):
                choices.append((name,rows,i,epoch,cols))
                break
    require(len(choices)==1,f'{path.name} 识别到 {len(choices)} 张候选表，请检查表头或指定工作表')
    return choices[0]


def asdate(value,epoch,year=None):
    if isinstance(value,datetime):return value.date()
    if isinstance(value,date):return value
    s=clean(value)
    if re.fullmatch(r'\d{5}(?:\.\d+)?',s):return from_excel(float(s),epoch).date()
    if re.fullmatch(r'\d{8}',s):return datetime.strptime(s,'%Y%m%d').date()
    m=re.match(r'^(?:(\d{4})[年./-])?(\d{1,2})[月./-](\d{1,2})(?:日|\s|T|$)',s)
    require(m and (m[1] or year),'日期无法识别，请核实日期列及年份')
    return date(int(m[1] or year),int(m[2]),int(m[3]))


def money(s,n):
    try:
        v=Decimal(re.sub('[,￥¥元 ]','',s))
        require(v.is_finite() and v==v.quantize(Decimal('.01')),f'第 {n} 行金额精度异常')
        return v
    except InvalidOperation:
        raise ValueError(f'第 {n} 行缺少可读取的金额，请检查数值或先重算公式')


def read_bill(a):
    name,rows,h,epoch,(ix,price,when,_)=table(a.bill,a.bill_sheet,True)
    title=''.join(clean(x) for r in rows[:h] for x in r)
    period=re.search(r'(20\d\d)年.{0,30}?(\d{1,2})月',title)
    month=a.month
    if period:
        declared=f'{period[1]}-{int(period[2]):02}'
        require(not month or month==declared,'指定月份与月结单标题不一致')
        month=declared
    dates=set(); items=[]; total=None
    for n,r in enumerate(rows[h+1:],h+2):
        k=cell(r,ix).upper(); s=cell(r,price)
        if any(clean(v).rstrip('：:') in ('合计','总计','总合计') for v in r[:price]):
            require(total is None,'存在多个合计行，请检查分段账单')
            if s:total=money(s,n)
            continue
        if not k and not s:
            require(not cell(r,when),f'账单第 {n} 行缺少单号和运费')
            continue
        require(re.fullmatch(r'[A-Z0-9-]+',k) and (not k.startswith('KK') or re.fullmatch(r'KK\d+',k)),f'账单第 {n} 行单号缺失或格式异常')
        day=None
        if when is not None:
            require(cell(r,when),f'账单第 {n} 行缺少日期')
            day=asdate(r[when],epoch,month and month[:4]);dates.add(day.strftime('%Y-%m'))
        group='目标' if k.startswith('KK3001') else '手机' if k.startswith('KK0000') else '其他'
        items.append((k,n,day,money(s,n),group))
    require(items,'未找到月结明细')
    if not month and len(dates)==1:month=next(iter(dates))
    require(month and (not dates or dates=={month}),'无法确认单一账期或寄件日期与账期冲突，请检查月结单并指定 --month')
    datetime.strptime(month,'%Y-%m')
    amount=sum((r[3] for r in items),ZERO)
    require(total is None or total==amount,f'明细合计 {amount} 与原表合计 {total} 不符，请核实')
    return month,items,{'账期':month,'账单表':name,'账单行数':len(items),'总运费':str(amount),'原表合计':'一致' if total is not None else '无可读合计，按明细计算'}


def read_backend(a,month):
    name,rows,h,epoch,(ix,_,when,status)=table(a.backend,a.backend_sheet,False)
    require(when is not None or a.filtered,'缺少打印时间，须确认已按整月打印时间筛选后使用 --filtered')
    active=Counter(); void=Counter(); links=[]; count=0; included=0
    for n,r in enumerate(rows[h+1:],h+2):
        if not any(clean(x) for x in r):continue
        count+=1
        if when is not None:
            require(cell(r,when),f'后台第 {n} 行缺少打印时间')
            day=asdate(r[when],epoch,month[:4])
            if day.strftime('%Y-%m')!=month:
                require(not a.filtered,'后台出现其他月份，检查筛选范围')
                continue
        else:day=None
        included+=1
        raw=cell(r,ix).upper(); state=cell(r,status).upper()
        require(raw,f'后台第 {n} 行没有运单号，请检查导出范围')
        if 'KK3001' not in raw:continue
        keys=re.findall(r'(?<![A-Z0-9])KK3001\d+(?![A-Z0-9])',raw)
        require(len(keys)==1 and len(re.findall(r'KK\d+',raw))==1 and raw.count('KK3001')==1,f'后台第 {n} 行单号不明确，请拆分为每张面单一行')
        mark='已回收' in raw or '已作废' in raw
        require(not (mark and state in ACTIVE),f'后台第 {n} 行存在相反的回收标记')
        require(state in ACTIVE|VOID or (not state and (mark or a.no_recycled)),f'后台第 {n} 行缺少明确的回收状态，请根据页面补全')
        recycled=mark or state in VOID
        require(not (a.no_recycled and recycled),'发现回收记录，与 --no-recycled 冲突')
        k=keys[0];(void if recycled else active)[k]+=1
        links.append((k,n,day,'已回收' if recycled else '未标记回收'))
    require(a.expected is None or count==a.expected,f'后台输入 {count} 行，与预期总数不符')
    require(included,'未读取到当月后台记录，请检查打印时间')
    return active,void,links,{'后台表':name,'后台输入行数':count,'当月后台行数':included,'后台当月目标行数':len(links),'后台日期依据':'打印时间' if when is not None else '已确认整月筛选'}


def add_sheet(wb,title,columns,widths,rows):
    ws=wb.create_sheet(title);ws.freeze_panes='B2';ws.sheet_view.showGridLines=False
    for j,width in enumerate(widths,1):ws.column_dimensions[get_column_letter(j)].width=width
    for i,values in enumerate([columns]+rows,1):
        warn=i>1 and any(x in ('仅后台','仅账单','已回收仍列账','状态冲突','重复') for x in values)
        bg='15334E' if i==1 else 'FFF0CC' if warn else 'EAF4F6' if i%2==0 else 'FFFFFF'
        ws.row_dimensions[i].height=26
        for j,v in enumerate(values,1):
            z=ws.cell(i,j,v)
            if isinstance(v,str):z.data_type='s'
            if isinstance(v,Decimal):z.number_format='#,##0.00'
            if isinstance(v,date):z.number_format='yyyy-mm-dd'
            z.fill=PatternFill('solid',fgColor=bg);z.font=Font(name='微软雅黑',size=10,bold=i==1,color='FFFFFF' if i==1 else '173951')
            z.alignment=Alignment(vertical='center',indent=1)
    ws.auto_filter.ref=ws.dimensions


def main():
    p=argparse.ArgumentParser(description=__doc__)
    for key in ('bill','backend','out'):p.add_argument('--'+key,type=Path,required=key=='bill')
    for key in ('bill-sheet','backend-sheet','month'):p.add_argument('--'+key)
    for key in ('inspect','filtered','no-recycled'):p.add_argument('--'+key,action='store_true')
    p.add_argument('--expected',type=int);a=p.parse_args()
    if a.month:require(re.fullmatch(r'\d{4}-\d{2}',a.month),'月份格式为 YYYY-MM')
    month,bill,info=read_bill(a)
    b=Counter(k for k,_,_,_,g in bill if g=='目标')
    for group in ('目标','手机','其他'):
        data=[r for r in bill if r[-1]==group]
        info[group+'账单行数']=len(data);info[group+'运费']=str(sum((r[3] for r in data),ZERO))
    info['账单目标票数']=len(b)
    if a.inspect:
        print(json.dumps(info,ensure_ascii=False));return
    require(a.backend and a.out and a.out.suffix.lower()=='.xlsx','请提供 --backend 和新的 --out 文件名（.xlsx）')
    act,void,links,meta=read_backend(a,month);info.update(meta)
    def label(k):
        if k in void and k in act:return '状态冲突'
        if k in void:return '已回收仍列账' if k in b else '已回收'
        if k in act and k in b:return '匹配'
        return '仅账单' if k in b else '仅后台'
    keys=sorted(set(b)|set(act)|set(void))
    same=[k for k in keys if label(k)=='匹配'];different=[k for k in keys if label(k) in ('仅账单','仅后台','已回收仍列账','状态冲突')]
    duplicates=[k for k in keys if b[k]>1 or act[k]+void[k]>1]
    info.update({'后台已回收票数':len(void),'后台未回收且无冲突票数':len(set(act)-set(void)),'双方匹配票数':len(same),'仅后台':len(set(act)-set(void)-set(b)),'仅账单（含已回收仍列账，不含冲突）':len(set(b)-set(act)),'其中已回收仍列账':len((set(b)&set(void))-set(act)),'状态冲突':len(set(act)&set(void)),'重复目标单号数':len(duplicates)})
    wb=xl.Workbook();wb.remove(wb.active)
    add_sheet(wb,'摘要',['核对项目','结果'],[54,40],[(k,Decimal(v) if '运费' in k else v) for k,v in info.items()])
    for title,subset in [('差异',different),('匹配',same),('重复',duplicates),('回收记录',sorted(void))]:
        add_sheet(wb,title,['完整运单号','结果','账单次数','后台未回收次数','后台回收次数'],[26,23,15,22,20],[(k,label(k),b[k],act[k],void[k]) for k in subset])
    add_sheet(wb,'账单明细',['运单号','原表行','寄件日期','运费（元）','类型','结果'],[26,13,18,18,13,24],[(k,n,d,v,g,label(k) if g=='目标' else '不参与匹配') for k,n,d,v,g in bill])
    add_sheet(wb,'后台目标明细',['运单号','原表行','打印日期','回收标记','结果'],[26,13,18,21,24],[(k,n,d,s,label(k)) for k,n,d,s in links])
    buf=io.BytesIO();wb.save(buf);buf.seek(0)
    check=xl.load_workbook(buf,read_only=True,data_only=True)
    for sheet,expected in [('匹配',same),('差异',different),('重复',duplicates),('回收记录',sorted(void)),('账单明细',[r[0] for r in bill]),('后台目标明细',[r[0] for r in links])]:
        require([r[0] for r in check[sheet].iter_rows(min_row=2,values_only=True)]==expected,'报告回读不一致')
    check.close()
    with a.out.open('xb') as f:f.write(buf.getvalue())
    print(json.dumps(info,ensure_ascii=False));print('报告已验证',a.out)



# Multi-source mode. Configuration is local JSON, never executable code.
from collections import defaultdict
import sys


def multi(config):
    base=config.resolve().parent
    job=json.loads(config.read_text(encoding='utf-8-sig'))
    month=job['month']; datetime.strptime(month,'%Y-%m')
    require(re.fullmatch(r'\d{4}-\d{2}',month),'账期使用 YYYY-MM')
    out=base/job['out'];require(out.suffix.lower()=='.xlsx','输出需为 xlsx')
    rules=job['carriers'];sources=job['sources'];aliases={}
    for courier,rule in rules.items():
        for alias in [courier,*rule.get('aliases',[])]:
            key=clean(alias).casefold();require(key and key not in aliases,'承运商别名为空或冲突');aliases[key]=courier
    labels=set();files=set();records=[];audit=[];counts=defaultdict(Counter);origins=defaultdict(list);fees=defaultdict(Decimal);coverage=defaultdict(set)
    for s in sources:
        name=s['name'];role=s['role'];bill=role=='bill'
        require(role in ('bill','platform') and name and name not in labels,'来源名须唯一，角色为 bill 或 platform');labels.add(name)
        path=(base/s['file']).resolve(); chosen=s.get('sheet'); mapping=s.get('columns',{})
        require(set(mapping)<=set(['id','carrier','date','amount','status']),'未知列映射')
        require(bool(s.get('carrier')) != ('carrier' in mapping),name+' 需指定固定承运商或承运商列，二选一')
        if not bill:require('status' in mapping or s.get('active_only') is True,name+' 未确认有效单状态')
        candidates=[]
        for tab,rows,epoch in sheets(path,chosen):
            for h,r in enumerate(rows[:80]):
                header=[clean(x) for x in r]; match=[x for x in header if x in ID] if 'id' not in mapping else [mapping['id']]
                if not match or not all(x in header for x in [*mapping.values(),*match]):continue
                require(len(match)==1 and all(header.count(x)==1 and x for x in [*mapping.values(),*match]),name+' 表头有歧义')
                cols={k:header.index(x) for k,x in {'id':match[0],**mapping}.items()}
                require(len(set(cols.values()))==len(cols),name+' 字段重复映射')
                candidates.append((tab,rows,h,epoch,cols));break
        require(len(candidates)==1,name+' 未唯一定位表头，请检查 sheet 和 columns')
        tab,rows,h,epoch,cols=candidates[0];require((path,tab) not in files,'同一工作表重复导入');files.add((path,tab))
        if 'date' not in cols:require(s.get('filtered') is True,name+' 无日期，需确认仅含当月记录')
        valid={clean(x).upper() for x in s.get('active',[])};void={clean(x).upper() for x in s.get('void',[])}
        require(not valid&void and '' not in valid|void,name+' 状态映射冲突或为空')
        total=ZERO;expected=None;nrows=used=0
        for n,r in enumerate(rows[h+1:],h+2):
            if not any(clean(v) for v in r):continue
            def val(k):return cell(r,cols.get(k))
            loc=f'{name} 第{n}行 '
            raw=val('id');amt=val('amount')
            if any(clean(v).rstrip(':：') in ('合计','总计','总合计') for v in r) and raw.rstrip(':：') in ('','合计','总计','总合计'):
                if amt:
                    require(expected is None,loc+'多个合计');expected=money(amt,n)
                continue
            nrows+=1
            price=money(amt,n) if 'amount' in cols else None
            if price is not None:total+=price
            day=None
            if 'date' in cols:
                require(val('date'),loc+'日期为空');day=asdate(r[cols['date']],epoch,month[:4])
                if day.strftime('%Y-%m')!=month:
                    require(not bill and not s.get('filtered'),loc+'日期超出账期');continue
            used+=1
            courier=aliases.get(clean(s.get('carrier') or val('carrier')).casefold());require(courier,loc+'未知承运商')
            rule=rules[courier];coverage[courier].add(role)
            require(raw and not isinstance(r[cols['id']],(float,datetime,date)) and not (isinstance(r[cols['id']],int) and len(raw)>15),loc+'单号为空或数字精度不可靠，请使用文本')
            k=raw if rule.get('case_sensitive') else raw.upper()
            require(re.fullmatch(r'[A-Za-z0-9_-]+',k) and not re.fullmatch(r'\d+[Ee][+-]?\d+',k),loc+'请提供一行一个完整文本单号')
            tag='账单' if bill else '有效';state=val('status').upper()
            if 'status' in cols:
                require(state in valid|void,loc+'未知状态，请补充 active 或 void')
                if state in void:tag='账单作废' if bill else '作废'
            external=[v for prefix,v in rule.get('external',{}).items() if k.startswith(prefix)]
            require(len(external)<=1,loc+'多个外部前缀冲突')
            reason='';prefix=rule.get('prefixes',[])
            if tag not in ('作废','账单作废'):
                if external:tag='范围外';reason=external[0]
                elif prefix and not any(k.startswith(p) for p in prefix):tag='范围外';reason='其他前缀'
            key=(courier,k);counts[key][tag]+=1
            if tag=='有效':origins[key].append(name)
            if tag=='账单' and price is not None:fees[key]+=price
            records.append((courier,k,name,role,n,day,state,tag,reason,price))
        require(nrows>0 and nrows==s.get('expected',nrows),name+' 输入行数不符或空表')
        require(expected is None or total==expected,name+' 明细与原表合计不符')
        audit.append([name,tab,role,nrows,used,mapping.get('date','已确认整月'),mapping.get('status','账单明细' if bill else '已确认仅有效'),total if 'amount' in cols else None,'一致' if expected is not None else '未核验'])
    require(records and {s['role'] for s in sources}=={'bill','platform'},'至少提供账单与平台各一份，并检查账期')
    results=[];stats=defaultdict(Counter)
    for (c,k),cnt in sorted(counts.items()):
        b,a,v=cnt['账单'],cnt['有效'],cnt['作废'];ss=stats[c];names=origins[c,k];cross=len({s.get('platform_id',s['name']) for s in sources if s['name'] in names})>1
        if a and v or b and cnt['账单作废']:status='状态冲突'
        elif b and a:status='匹配'
        elif b and v:status='已回收仍列账'
        elif b:status='仅账单'
        elif a:status='仅后台'
        elif v or cnt['账单作废']:status='作废'
        else:status='范围外'
        dup=b>1 or a>1;ss[status]+=1;ss['账单票数']+=int(b>0);ss['重复']+=int(dup);ss['跨平台']+=int(cross);ss['作废行']+=v
        results.append([c,k,status,b,a,v,'重复' if dup else '', '跨来源' if cross else '', '、'.join(sorted(set(names))),fees.get((c,k))])
    wb=xl.Workbook();wb.remove(wb.active)
    summary=[];fields=['账单票数','匹配','仅账单','已回收仍列账','仅后台','状态冲突','重复','跨平台','作废行']
    for c,st in sorted(stats.items()):
        parts=[r for r in records if r[0]==c and r[3]=='bill'];ok=coverage[c]=={'bill','platform'}
        def subtotal(tag):
            values=[r[-1] for r in parts if r[7]==tag]
            return sum(values,ZERO) if parts and all(v is not None for v in values) else None
        summary.append([month,c,'双侧有数据' if ok else '缺少一侧数据',*[st[f] for f in fields],subtotal('账单'),subtotal('范围外')])
    add_sheet(wb,'摘要',['账期','快递商','数据覆盖',*fields,'目标账单金额','范围外金额'],[14,21,23]+[18]*len(fields)+[20,20],summary)
    head=['快递商','运单号','结果','账单行数','有效行数','平台作废行','重复标记','多来源','有效来源','账单已知金额'];width=[20,29,23,14,14,16,15,17,42,22]
    for title,subset in [('待复核',[r for r in results if r[2] not in ('匹配','作废','范围外') or r[6]]),('全部单号',results)]:add_sheet(wb,title,head,width,subset)
    add_sheet(wb,'来源明细',['快递商','单号','来源','角色','原行号','日期','原状态','规则分类','范围外原因','金额'],[18,28,28,16,13,18,20,18,24,18],records)
    add_sheet(wb,'输入校验',['来源','工作表','角色','输入行数','当月行数','日期依据','状态依据','输入金额','原合计'],[26,24,15,15,15,24,25,18,16],audit)
    buf=io.BytesIO();wb.save(buf);buf.seek(0);check=xl.load_workbook(buf,read_only=True)
    for tab,data in [('全部单号',results),('来源明细',records)]:require([r[:2] for r in check[tab].iter_rows(min_row=2,values_only=True)]==[tuple(r[:2]) for r in data],'回读失败')
    check.close()
    with out.open('xb') as f:f.write(buf.getvalue())
    print(json.dumps([dict(zip(headrow,row)) for headrow in [['账期','快递商','数据覆盖',*fields,'目标账单金额','范围外金额']] for row in summary],ensure_ascii=False,default=str));print('报告已验证',out)


if __name__=='__main__':
    try:
        if '--config' in sys.argv:
            parser=argparse.ArgumentParser();parser.add_argument('--config',type=Path,required=True);multi(parser.parse_args().config)
        else:main()
    except (KeyError,TypeError,ValueError,OSError,BadZipFile,InvalidOperation) as e:raise SystemExit(f'核对中止，请检查配置或数据，{e}')
