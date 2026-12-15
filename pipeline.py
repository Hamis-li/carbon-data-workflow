"""Shared server-side pipeline for Streamlit, tests and Docker."""
from __future__ import annotations
import csv,hashlib,io,json,math,re,time,uuid,zipfile
from datetime import date,datetime,time as clock_time,timedelta,timezone
from operator import itemgetter
import pandas as pd
import openpyxl
from quality import quality_html

MAX_BYTES=3*1024*1024
MAX_ROWS=50000
MAX_UNZIPPED=32*1024*1024
PROVINCES='北京 天津 河北 山西 内蒙古 辽宁 吉林 黑龙江 上海 江苏 浙江 安徽 福建 江西 山东 河南 湖北 湖南 广东 广西 海南 重庆 四川 贵州 云南 陕西 甘肃 青海 宁夏 新疆 西藏 台湾 香港 澳门'.split()
ENGLISH=['Beijing','Tianjin','Hebei','Shanxi','Inner mongolia','Liaoning','Jilin','Heilongjiang','Shanghai','Jiangsu','Zhejiang','Anhui','Fujian','Jiangxi','Shandong','Henan','Hubei','Hunan','Guangdong','Guangxi','Hainan','Chongqing','Sichuan','Guizhou','Yunnan','Shaanxi','Gansu','Qinghai','Ningxia','Xinjiang','Tibet','Taiwan','Hong Kong','Macao']
CODES=[110000,120000,130000,140000,150000,210000,220000,230000,310000,320000,330000,340000,350000,360000,370000,410000,420000,430000,440000,450000,460000,500000,510000,520000,530000,610000,620000,630000,640000,650000,540000,710000,810000,820000]
CODE_MAP=dict(zip(PROVINCES,CODES));EN_MAP={a.lower():b for a,b in zip(ENGLISH,PROVINCES)}
EN_MAP.update({'xizang':'西藏','hongkong':'香港','macau':'澳门'})
PARTS=['coal_mt','oil_mt','gas_mt','cement_mt'];NUMERIC=['total_mt',*PARTS]
REPAIR_SHEET='补录_百万吨'
REPAIR_NOTES='补录说明'
REPAIR_MARK='碳数工坊 · 省年补录 · Mt CO₂'
_PART_VALUES=itemgetter(*PARTS)
COLUMNS=['province','province_code','year',*NUMERIC,'source_sheet','source_row','source_column']
ISSUE_COLUMNS=['province','year','source_sheet','source_row','source_column','reason']
ALIASES={'province':['province','province_cn','省份','省名','地区'],'year':['year','年份','年'],'total_mt':['total_mt','emission_mt','排放总量（百万吨）','排放量（百万吨）','total','排放总量'],'coal_mt':['coal_mt','煤排放量'],'oil_mt':['oil_mt','石油排放量'],'gas_mt':['gas_mt','天然气排放量'],'cement_mt':['cement_mt','水泥排放量']}
RULES=['CEADs年度清单按第2—5行标签匹配四项，读取第6行总量，不重复加总能源收支明细。','CSV列数超过表头的记录整行隔离。含逗号的数字或备注请用双引号包围。','统一省名、行政代码、整数年份与百万吨二氧化碳单位。','总量为空但四个分项齐全时，用四项之和补齐并记入修改记录。其他缺失不填0。','完全重复保留一条。分项完全相同且仅派生总量存在浮点舍入差时保留原填总量。其余同省同年数值冲突整组隔离。','不能识别的省名、无效年份、负排放、分项不平衡记录单独列出原因。','没有前一年或五年前的正值时，不计算相应增长率。地图缺测保持为空。']

_MISSING={'','-','—','–','na','n/a','null','nan'}
_NUMBER=re.compile(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?')
_GROUPED=re.compile(r'[+-]?\d{1,3}([,， ])\d{3}(?:\1\d{3})*(?:\.\d*)?(?:[Ee][+-]?\d+)?')
_EXTRA_FIELDS='CSV 列数超过表头，整行未读取。千分位或备注含逗号时请用双引号包围该字段'
_ANNUAL_PARTS={
 label:key for key,labels in {
  'coal_mt':('raw coal total','coal total','coal','煤','煤炭','原煤','煤排放量','原煤合计'),
  'oil_mt':('crude oil total','oil total','oil','油','石油','原油','石油排放量','原油合计'),
  'gas_mt':('natural gas total','natural gas','气','天然气','天然气排放量','天然气合计'),
  'cement_mt':('cement','cement total','水泥','水泥排放量'),
 }.items() for label in labels
}

def province_name(value):
 text=str(value or '').strip()
 if text.lower() in EN_MAP:return EN_MAP[text.lower()]
 for suffix in ['维吾尔自治区','壮族自治区','回族自治区','特别行政区','自治区','省','市']:
  if text.endswith(suffix):text=text[:-len(suffix)];break
 return text if text in PROVINCES else None

def number(value,*,grouping=True):
 """Only remove separators after checking every group. Invalid is not missing."""
 if value is None:return None
 if type(value) in (int,float):
  try:return float(value)
  except OverflowError:return float('nan')
 text=str(value).strip()
 if text.lower() in _MISSING:return None
 if _NUMBER.fullmatch(text):return float(text)
 match=_GROUPED.fullmatch(text) if grouping else None
 if match:return float(text.replace(match[1],''))
 return float('nan')

def tabular_rows(table,sheet,*,csv_preview=None):
 rows=iter(table)
 first=next(rows,None)
 if first is None:raise ValueError('文件没有数据记录。')
 header=[str(v or '').strip().lower() for v in first];mapping={}
 for key,options in ALIASES.items():
  matches=[i for i,h in enumerate(header) if h in options]
  if len(matches)>1:raise ValueError(f'{key}存在多个候选列，请只保留一列。')
  if matches:mapping[key]=matches[0]
 if not all(k in mapping for k in ['province','year','total_mt']):raise ValueError('表头未识别，需要province、year、total_mt。请下载模板后整理。')
 records=[]
 if csv_preview is not None:
  csv_preview.append(first[:8])
  next_line=rows.line_num+1
 for i,row in enumerate(rows,2):
  source_row=i
  if csv_preview is not None:
   if i>MAX_ROWS+1:raise ValueError('输入超过50,000条，请分批上传。')
   if i<=9:csv_preview.append(row[:8])
   # One quoted CSV field can span multiple physical lines.
   source_row,next_line=next_line,rows.line_num+1
  if not any(v is not None and str(v).strip() for v in row):continue
  if csv_preview is not None and len(row)>len(header):
   # A stray comma may have shifted any field, including the province and year.
   record={'_row_issue':_EXTRA_FIELDS}
  else:
   record={key:row[col] if col<len(row) else None for key,col in mapping.items()}
  record.update(source_sheet=sheet,source_row=source_row,source_column=None)
  records.append(record)
  if len(records)>MAX_ROWS:raise ValueError('输入超过50,000条，请分批上传。')
 return records

def excel_rows(sheet,preview):
 limit='表格超过50,000条或100列，请分批整理。'
 if (sheet.max_row or 0)>MAX_ROWS+1 or (sheet.max_column or 0)>100:raise ValueError(limit)
 # Streaming writers can omit or understate worksheet dimensions. Check actual rows too.
 sheet.reset_dimensions()
 for i,row in enumerate(sheet.values,1):
  if i>MAX_ROWS+1 or len(row)>100:raise ValueError(limit)
  if i<=9:preview.append(list(row[:8]))
  yield row

def annual_part_rows(top,year):
 """Use labels instead of assuming that the four components stay in order."""
 mapping={}
 for index in range(1,5):
  labels={' '.join(str(v).split()).casefold() for v in top[index][:2] if v is not None}
  keys={_ANNUAL_PARTS[label] for label in labels if label in _ANNUAL_PARTS}
  if len(keys)!=1:
   why='标签冲突' if keys else '标签缺失或无法识别'
   raise ValueError(f'{year}年第{index+1}行分项{why}，请核对 A、B 列的煤、石油、天然气和水泥标签。')
  key=keys.pop()
  if key in mapping:
   raise ValueError(f'{year}年第{mapping[key]+1}行和第{index+1}行分项标签重复，请核对四项名称。')
  mapping[key]=index
 return mapping

def read_source(content:bytes,filename:str,unit='mt'):
 if len(content)>MAX_BYTES:raise ValueError('文件超过3MB，请分批上传。')
 if filename.lower().endswith('.csv'):
  preview=[]
  try:
   with io.TextIOWrapper(io.BytesIO(content),encoding='utf-8-sig',newline='') as stream:
    records=tabular_rows(csv.reader(stream,strict=True),'CSV',csv_preview=preview)
  except UnicodeDecodeError:raise ValueError('CSV请保存为UTF-8编码后上传。')
  except csv.Error:raise ValueError('CSV引号或分隔符不正确。')
  return records,'统一字段CSV',preview,unit
 if not filename.lower().endswith('.xlsx'):raise ValueError('仅支持.xlsx与UTF-8编码的.csv。')
 try:
  with zipfile.ZipFile(io.BytesIO(content)) as archive:
   if len(archive.infolist())>1000 or sum(a.file_size for a in archive.infolist())>MAX_UNZIPPED:raise ValueError('Excel解压后过大，请精简文件或分批上传。')
 except zipfile.BadZipFile:raise ValueError('Excel文件不完整，或不是.xlsx格式。')
 workbook=openpyxl.load_workbook(io.BytesIO(content),read_only=True,data_only=True)
 try:
  years=[s for s in workbook.sheetnames if len(s)==4 and s.isdigit()]
  header=next(workbook[years[0]].iter_rows(min_row=1,max_row=1,max_col=100,values_only=True),()) if years else ()
  # A normal tabular sheet can also be named after a year and have extra columns.
  labels={str(v).strip().lower() for v in header if v is not None}
  tabular=all(labels.intersection(ALIASES[k]) for k in ('province','year','total_mt'))
  if not tabular and any(province_name(p) for p in header[2:]):
   notes=workbook['NOTE'].values if 'NOTE' in workbook else ()
   if not any('Mt' in str(v) or '百万吨' in str(v) for row in notes for v in row):raise ValueError('年度清单没有找到Mt单位说明，无法确认单位。')
   records=[];preview=[]
   for name in sorted(years):
    sheet=workbook[name]
    # Reading the six needed rows once avoids repeated streaming reads.
    top=list(sheet.iter_rows(min_row=1,max_row=8,max_col=100,values_only=True))
    if len(top)<6 or 'Total apparent CO2 emissions' not in str(top[5][0]):raise ValueError(f'{name}年总量行与模板不符，请核对第6行。')
    part_rows=annual_part_rows(top,name)
    for c in range(2,len(top[0])):
     if not any(row[c] is not None and str(row[c]).strip() for row in top[:6]):continue
     vals={k:top[r][c] for k,r in part_rows.items()}
     records.append({'province':top[0][c],'year':name,'total_mt':top[5][c],**vals,'source_sheet':name,'source_row':6,'source_column':openpyxl.utils.get_column_letter(c+1)})
    if not preview:preview=[list(r[:8]) for r in top]
    if len(records)>MAX_ROWS:raise ValueError('记录超过50,000条。')
   return records,'CEADs省级年度清单',preview,'mt'
  sheet=workbook[workbook.sheetnames[0]]
  preview=[]
  records=tabular_rows(excel_rows(sheet,preview),sheet.title)
  # An exported repair workbook always holds Mt, even if its source was in tonnes.
  if (sheet.title==REPAIR_SHEET and REPAIR_NOTES in workbook.sheetnames
      and workbook[REPAIR_NOTES]['A1'].value==REPAIR_MARK):
   return records,'省年补录工作簿',preview,'mt'
  return records,'统一字段Excel',preview,unit
 finally:workbook.close()

def duplicate_reference(group):
 """Select one representative or return None if any reported values conflict."""
 first=group[0]
 if len(group)==1:return first
 parts=_PART_VALUES(first)
 same=True
 for row in group:
  if _PART_VALUES(row)!=parts:return None
  if row['total_mt']!=first['total_mt']:same=False
 if same:return first
 # Compare with one *reported* total, never transitively via a derived value.
 # This bound only covers floating-point arithmetic, not the balance tolerance.
 reported=next((r for r in group if not r.get('_derived')),None)
 if reported is None:return None
 for row in group:
  a,b=reported['total_mt'],row['total_mt']
  if a==b:continue
  if not row.get('_derived') or min(a,b)==0 or abs(a-b)>4*math.ulp(max(a,b)):
   return None
 return reported

def clean_records(raw,unit='mt',*,scope=None):
 if unit not in ['mt','tonnes']:raise ValueError('请选择有效排放单位。')
 units_per_mt=1_000_000 if unit=='tonnes' else 1
 groups={};issues=[];changes={'renamed':0,'derived':0,'converted':0,'exact_duplicates':0,'derived_duplicates':0,'conflicts':0}
 # Bounded to this call. Do not retain uploaded strings across Streamlit sessions.
 names={}
 years={}
 def issue(r,reason):issues.append({'province':str(r.get('province') or ''),'year':str(r.get('year') or ''),'source_sheet':r.get('source_sheet',''),'source_row':r.get('source_row'),'source_column':r.get('source_column'),'reason':reason})
 for r in raw:
  if r.get('_row_issue'):issue(r,r['_row_issue']);continue
  original=str(r.get('province') or '').strip()
  province=names.get(original)
  if province is None:
   province=province_name(original)
   if province and len(names)<128:names[original]=province
  if not province:issue(r,'省名无法对应34个省级地区');continue
  token=r.get('year')
  year=years.get(token) if isinstance(token,str) else None
  if year is None:
   value=number(token,grouping=False)
   if value is None or not 1900<=value<=2100 or not value.is_integer():
    issue(r,'年份不是1900—2100之间的整数');continue
   year=int(value)
   if isinstance(token,str) and len(years)<256:years[token]=year
  pair=(province,year)
  if scope is not None:scope.add(pair)
  vals={}
  for key in NUMERIC:
   token=r.get(key)
   value=number(token) if token is not None else None
   if value is not None and (not math.isfinite(value) or value<0):
    issue(r,f'{key} 含无效数字或负数。请核对小数点和千分位分组')
    break
   vals[key]=value
  if len(vals)!=len(NUMERIC):
   continue
  derived=vals['total_mt'] is None
  parts=_PART_VALUES(vals)
  if None not in parts:
   parts_total=sum(parts)
   if not math.isfinite(parts_total):
    issue(r,'四项之和超出有效数字范围');continue
   if derived:
    vals['total_mt']=parts_total;changes['derived']+=1
   # Compare in input units. The absolute tolerance is one tonne in both formats.
   tolerance=max(1e-6*units_per_mt,vals['total_mt']*1e-6)
   difference=abs(parts_total-vals['total_mt'])
   # Allow for rounding the four components and summing them at the scale of the totals.
   roundoff=4*math.ulp(max(parts_total,vals['total_mt']))
   if difference>tolerance+roundoff:
    issue(r,'四项之和与总量不一致');continue
  elif vals['total_mt'] is None:
   issue(r,'总量缺失且分项不完整，未填0');continue
  if original!=province:changes['renamed']+=1
  if units_per_mt!=1:changes['converted']+=1
  item={'province':province,'province_code':CODE_MAP[province],'year':year,**vals,
        'source_sheet':r.get('source_sheet'),'source_row':r.get('source_row'),'source_column':r.get('source_column')}
  if derived:item['_derived']=True
  groups.setdefault(pair,[]).append(item)
 records=[]
 for group in groups.values():
  kept=duplicate_reference(group)
  if kept is None:
   changes['conflicts']+=len(group)
   for r in group:issue(r,'同省同年数值冲突，整组隔离')
   continue
  for row in group:
   if row is kept:continue
   if row['total_mt']==kept['total_mt']:
    changes['exact_duplicates']+=1
    issue(row,'完全重复，保留一条')
   else:
    changes['derived_duplicates']+=1
    issue(row,'分项相同且派生总量仅有舍入差，保留原填总量')
  # Convert after comparison so rounding during conversion cannot mask a conflict.
  kept.pop('_derived',None)
  if units_per_mt!=1:
   for key in NUMERIC:
    if kept[key] is not None:kept[key]/=units_per_mt
  records.append(kept)
 records.sort(key=lambda r:(r['province_code'],r['year']))
 return records,issues,changes

def percent_change(current, previous):
 if previous<=0:return None
 value=(current-previous)/previous*100
 return value if math.isfinite(value) else None

def growth_exceeds(value, threshold):
 # A mathematically exact 10% can be represented as 10.000000000000009%.
 return value is not None and math.isfinite(value) and value>threshold and not math.isclose(value,threshold,rel_tol=0,abs_tol=1e-12)

def with_growth_threshold(analysis, growth_pct):
 """Update the selection for plots and exports without recomputing annual totals."""
 features=[]
 for row in analysis['features']:
  growth=row['growth_pct']
  focus=growth_exceeds(growth,growth_pct) and row['total_mt']>=analysis['threshold']
  features.append({**row,'focus':focus})
 return {**analysis,'growth_threshold_pct':growth_pct,'features':features}

def analyse(records):
 if not records:return {'years':[],'provinces':[],'annual':[],'features':[],'latest':None,'base':None,'threshold':None,'growth_threshold_pct':10,'missing_regions':PROVINCES}
 # Cleaning leaves at most one row per province and year. Index it once.
 by_year={}
 for row in records:
  by_year.setdefault(row['year'],{})[row['province']]=row
 years=sorted(by_year)
 provinces=list(dict.fromkeys(r['province'] for r in records))
 annual=[]
 for year in years:
  rows=by_year[year]
  total=sum(r['total_mt'] for r in rows.values())
  annual.append({'year':year,'total_mt':total,'coverage':len(rows),'complete':len(rows)==len(provinces)})
 latest=years[-1]
 base=latest-5 if latest-5 in by_year else None
 recent=by_year[latest]
 threshold=float(pd.Series([r['total_mt'] for r in recent.values()]).quantile(.75))

 def change(row,year):
  earlier=by_year.get(year,{}).get(row['province'])
  if earlier:return percent_change(row['total_mt'],earlier['total_mt'])

 features=[{**r,'growth_pct':change(r,base),'yoy_pct':change(r,latest-1)} for r in recent.values()]
 features.sort(key=lambda r:-r['total_mt'])
 analysis={'years':years,'provinces':provinces,'annual':annual,'features':features,'latest':latest,'base':base,'threshold':threshold,'missing_regions':[p for p in PROVINCES if p not in recent]}
 return with_growth_threshold(analysis,10)

def diagnose(raw,scope,records,issues,changes):
 """Use valid input keys, including quarantined ones, to avoid overstating coverage."""
 reasons={}
 for item in issues:
  key=(item['reason'],item['source_sheet'])
  group=reasons.setdefault(key,{'原因':key[0],'原表':key[1],'条数':0,'位置示例':[]})
  group['条数']+=1
  if len(group['位置示例'])<5:
   column=item['source_column']
   group['位置示例'].append(f"{column}{item['source_row']}" if column else f"第{item['source_row']}行")
 for group in reasons.values():group['位置示例']='、'.join(group['位置示例'])
 lookup={(r['province'],r['year']):r for r in records}
 regions=sorted({p for p,y in scope},key=CODE_MAP.get)
 years=[y for p,y in scope]
 coverage=[];gaps=[]
 if years:
  for year in range(min(years),max(years)+1):
   missing=[p for p in regions if (p,year) not in scope]
   rejected=[p for p in regions if (p,year) in scope and (p,year) not in lookup]
   gaps.extend({'province':p,'year':year,'status':status}
               for status,provinces in [('未提供',missing),('未保留',rejected)] for p in provinces)
   coverage.append({'年份':year,'保留地区数':len(regions)-len(missing)-len(rejected),
                    '未提供':'、'.join(missing) or '—','有记录但未保留':'、'.join(rejected) or '—'})
 jumps=[]
 for row in records:
  previous=lookup.get((row['province'],row['year']-1))
  if not previous:continue
  growth=percent_change(row['total_mt'],previous['total_mt'])
  if growth is None or abs(growth)<50-1e-12:continue
  jumps.append({'地区':row['province'],'年份':row['year'],'上年总量':previous['total_mt'],'当年总量':row['total_mt'],
                '同比（%）':round(growth,2),'原表':row['source_sheet'],'位置':f"{row['source_column'] or ''}{row['source_row']}"})
 expected=len(regions)*len(coverage)
 malformed=sum('_row_issue' in r for r in raw)
 missing=sum((r.get('total_mt') is None or str(r['total_mt']).strip().lower() in _MISSING)
             for r in raw if '_row_issue' not in r)
 return {'retention_pct':100*len(records)/len(raw),'missing_total':missing,'malformed_csv':malformed,
         'incomplete_parts':sum(any(r[k] is None for k in PARTS) for r in records),
         'duplicates':changes['exact_duplicates']+changes['derived_duplicates'],'conflicts':changes['conflicts'],
         'regions':regions,'expected':expected,'absent':expected-len(scope),'rejected':len(scope)-len(records),
         'coverage':coverage,'gaps':gaps,'reasons':sorted(reasons.values(),key=lambda r:-r['条数']),'jumps':jumps}

def process_file(content:bytes,filename:str,unit='mt'):
 start=time.perf_counter();raw,kind,preview,actual_unit=read_source(content,filename,unit);read_end=time.perf_counter()
 if not raw:raise ValueError('没有读取到数据记录。')
 scope=set()
 records,issues,changes=clean_records(raw,actual_unit,scope=scope)
 clean_end=time.perf_counter()
 quality=diagnose(raw,scope,records,issues,changes)
 analysis=analyse(records);end=time.perf_counter()
 return {'file':{'name':filename,'bytes':len(content),'sha256':hashlib.sha256(content).hexdigest(),'format':kind,'input_unit':actual_unit,'unit':'百万吨二氧化碳'},'raw_preview':preview,'raw_records':raw[:30],'records':records,'issues':issues,'changes':changes,'summary':{'input':len(raw),'kept':len(records),'excluded':len(issues)},'quality':quality,'analysis':analysis,'rules':RULES,'run':{'id':str(uuid.uuid4()),'at':datetime.now(timezone.utc).isoformat(),'ms':(end-start)*1000,'runtime':'Python服务器计算','persistent':False},'stages':[{'title':'收集与读取','ms':(read_end-start)*1000,'detail':f'读取{kind}，提取{len(raw)}条原始记录。'},{'title':'清洗并统一格式','ms':(clean_end-read_end)*1000,'detail':f'保留{len(records)}条，单独列出{len(issues)}条原因；统一省名、年份和单位。'},{'title':'统计计算','ms':(end-clean_end)*1000,'detail':'完成质量诊断、年度汇总、末年排名、增长与条件筛选。'}]}

def safe_csv(rows,columns=None):
 df=pd.DataFrame(rows,columns=columns) if not rows else pd.DataFrame(rows)
 if columns:df=df.reindex(columns=columns)
 for col in df.select_dtypes(include=['object','string']).columns:
  df[col]=df[col].map(lambda x:"'"+x if isinstance(x,str) and x.startswith(('=','+','-','@')) else x)
 return df.to_csv(index=False).encode('utf-8-sig')

def json_safe(value):
 if isinstance(value,dict):return {k:json_safe(v) for k,v in value.items()}
 if isinstance(value,list):return [json_safe(v) for v in value]
 if isinstance(value,(date,clock_time)):return value.isoformat()
 if isinstance(value,timedelta):return str(value)
 if isinstance(value,float) and not math.isfinite(value):return None
 return value

def processing_report(result):
 """Export the current settings without building CSV files and a ZIP archive."""
 return json.dumps(json_safe(result),ensure_ascii=False,indent=2,allow_nan=False).encode('utf-8')

def build_exports(result):
 """Use the same filtered analysis and JSON bytes for both downloads."""
 report=processing_report(result)
 package=io.BytesIO()
 info=result['file']
 sources=f"输入文件：{info['name']}\n文件SHA-256：{info['sha256']}\n地图：所提供的标准地图矢量数据包，标注审图号GS(2020)4619号。"
 with zipfile.ZipFile(package,'w',zipfile.ZIP_DEFLATED) as archive:
  archive.writestr('统一格式数据.csv',safe_csv(result['records'],COLUMNS))
  archive.writestr('问题清单.csv',safe_csv(result['issues'],ISSUE_COLUMNS))
  archive.writestr('数据质量报告.html',quality_html(result))
  archive.writestr('末年统计.csv',safe_csv(result['analysis']['features'],[*COLUMNS,'growth_pct','yoy_pct','focus']))
  archive.writestr('完整处理记录.json',report)
  archive.writestr('数据来源与规则.txt',sources+'\n\n'+'\n'.join(result['rules']))
 return package.getvalue(),report
