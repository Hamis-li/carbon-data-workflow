import csv,io,json,sys,unittest,zipfile
from datetime import datetime,timedelta
from pathlib import Path
from unittest.mock import patch
import openpyxl
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from pipeline import process_file,clean_records,analyse,province_name,with_growth_threshold,build_exports
from quality import quality_html
from repair_book import repair_book
from research import comparison_rows
ROOT=Path(__file__).resolve().parents[1]
class PipelineTests(unittest.TestCase):
 def test_heatmap_reserves_empty_years_and_regions_with_only_rejected_rows(self):
  from charts import heatmap
  source=process_file(b'province,year,total_mt\nBeijing,2020,0\nBeijing,2022,8\nHebei,2023,-5\n','gaps.csv')
  plot=heatmap(source['records'],{'features':source['analysis']['features'],'provinces':['北京','河北'],'years':[2020,2022,2023]}).data[0]
  self.assertEqual(list(plot.x),[2020,2021,2022,2023])
  self.assertEqual(list(plot.y),['北京','河北'])
  self.assertEqual([list(row) for row in plot.z],[[0,None,8,None],[None]*4])
  self.assertFalse(plot.connectgaps)

 def test_repair_workbook_keeps_zeros_and_rechecks_partial_and_full_edits(self):
  result=process_file((ROOT/'data/gaps-example.csv').read_bytes(),'gaps.csv')
  self.assertEqual(result['quality']['gaps'],[
   {'province':'北京','year':2021,'status':'未提供'},
   {'province':'天津','year':2021,'status':'未保留'}])
  book=openpyxl.load_workbook(io.BytesIO(repair_book(result)))
  sheet=book.active
  self.assertEqual(sheet.max_row,10)
  self.assertEqual(list(sheet.values)[1:3],[
   ('北京',2021,None,None,None,None,None,'未提供',None),
   ('天津',2021,None,None,None,None,None,'未保留','第 5 行')])
  self.assertEqual(sheet['C4'].value,0)
  self.assertIn(result['file']['sha256'],[c.value for c in book['补录说明']['B']])
  for total,kept in [(None,7),(-1,7),(5,8)]:
   sheet['C2']=total
   buf=io.BytesIO();book.save(buf)
   edited=process_file(buf.getvalue(),'corrected.xlsx')
   self.assertEqual(edited['summary']['kept'],kept)
   self.assertEqual(edited['quality']['rejected'],9-kept)
  for col,value in zip('DEFG',[1,2,3,7]):sheet[f'{col}3']=value
  buf=io.BytesIO();book.save(buf)
  edited=process_file(buf.getvalue(),'corrected.xlsx')
  self.assertEqual(edited['summary'],{'input':9,'kept':9,'excluded':0})
  self.assertEqual(edited['quality']['gaps'],[])
  self.assertEqual([r['total_mt'] for r in edited['records']],[0,5,18,12,13,14,15,16,17])

 def test_repair_workbook_normalizes_tonnes_once_and_never_copies_untrusted_metadata(self):
  header=['province','year','total_mt','coal_mt','oil_mt','gas_mt','cement_mt']
  raw=self.streaming_excel([header,['北京',2021,3500000,1000000,500000,2000000,0],
                            ['Tianjin','2021.0',1],['天津',2021,2],['unknown',2021,3]],name='=1+5')
  source=process_file(raw,'=1+6.xlsx','tonnes')
  buf=repair_book(source)
  book=openpyxl.load_workbook(io.BytesIO(buf))
  self.assertEqual(book.active.max_row,3)
  self.assertEqual(book.active['I2'].value,'第 3 行、第 4 行')
  self.assertFalse(any(c.data_type=='f' for sheet in book for row in sheet for c in row))
  self.assertFalse(any('=1+' in str(c.value) for sheet in book for row in sheet for c in row))
  reloaded=process_file(buf,'edited.xlsx','tonnes')
  self.assertEqual(reloaded['file']['input_unit'],'mt')
  self.assertEqual(reloaded['changes']['converted'],0)
  row=reloaded['records'][0]
  self.assertEqual([row[k] for k in header[2:]],[3.5,1,0.5,2,0])
  # A similarly named sheet in an unrelated workbook must respect the user's selection.
  raw=self.streaming_excel([header,['北京',2021,3500000]],name=book.active.title)
  self.assertEqual(process_file(raw,'user.xlsx','tonnes')['records'][0]['total_mt'],3.5)

 def test_repair_workbook_handles_all_invalid_and_full_calendar(self):
  source=process_file(b'province,year,total_mt\nBeijing,2020,-1\nTianjin,2022,-5\n','bad.csv')
  self.assertEqual(source['records'],[])
  sheet=openpyxl.load_workbook(io.BytesIO(repair_book(source))).active
  self.assertEqual(sheet.max_row,7)
  self.assertEqual([row[1] for row in list(sheet.values)[1:]],[2020,2020,2021,2021,2022,2022])
  self.assertTrue(all(cell.value is None for cell in sheet['C'][1:]))

 def test_mixed_year_tokens_and_repeated_names_preserve_source_rows(self):
  raw=[{'province':p,'year':y,'total_mt':'12.5','source_row':i}
       for i,(p,y) in enumerate([('Beijing','2021'),('北京','2021.0'),('Beijing',2022.0),
                                 ('Beijing','20 21'),('北京','2021'),('上海',float('nan')),
                                 ('上海',2022.2),('上海','2022')],2)]
  records,issues,changes=clean_records(raw)
  self.assertEqual([(r['province'],r['year'],r['source_row']) for r in records],
                   [('北京',2021,2),('北京',2022,4),('上海',2022,9)])
  self.assertEqual(changes['exact_duplicates'],2)
  self.assertEqual(changes['renamed'],2)
  self.assertCountEqual([i['source_row'] for i in issues],[3,5,6,7,8])

 def streaming_excel(self,rows,name='数据',annual=False):
  wb=openpyxl.Workbook(write_only=True)
  if annual:wb.create_sheet('NOTE').append(['单位 Mt'])
  sheet=wb.create_sheet(name)
  for row in rows:sheet.append(row)
  buf=io.BytesIO()
  wb.save(buf)
  return buf.getvalue()
 def test_excel_without_dimensions(self):
  header=['province','year','total_mt']
  content=self.streaming_excel([header,[],['北京',2022,100]+[None]*96+['备注']])
  result=process_file(content,'table.xlsx')
  self.assertEqual(result['summary']['kept'],1)
  self.assertEqual(result['records'][0]['source_row'],3)
  self.assertEqual(result['raw_preview'][2][:3],['北京',2022,100])
  self.assertEqual(len(result['raw_preview'][2]),8)
 def test_excel_without_dimensions_limits(self):
  header=['province','year','total_mt']
  row=['北京',2022,100]
  with patch('pipeline.MAX_ROWS',1):
   self.assertEqual(process_file(self.streaming_excel([header,row]),'ok.xlsx')['summary']['kept'],1)
   for rows in ([header,[],row],[header,row+[None]*97+['超宽']],[header+[None]*97+['超宽'],row]):
    with self.assertRaisesRegex(ValueError,'50,000条或100列'):
     process_file(self.streaming_excel(rows),'large.xlsx')
 def test_annual_excel_without_dimensions(self):
  rows=[['地区',None,'北京'],['煤',None,40],['油',None,30],['气',None,20],['水泥',None,10],['Total apparent CO2 emissions',None,100]]
  result=process_file(self.streaming_excel(rows,'2022',annual=True),'annual.xlsx')
  self.assertEqual(result['records'][0]['total_mt'],100)
  self.assertEqual(result['records'][0]['source_column'],'C')
  with self.assertRaisesRegex(ValueError,'第6行'):
   process_file(self.streaming_excel(rows[:3],'2022',annual=True),'short.xlsx')
 def test_original_workbook(self):
  from app_assets import sample_bytes
  r=process_file(sample_bytes(),'sample.xlsx')
  self.assertEqual(r['summary'],{'input':780,'kept':780,'excluded':0})
  self.assertAlmostEqual(r['analysis']['annual'][-1]['total_mt'],13402.458335645555,places=7)
  self.assertEqual(len(r['analysis']['years']),26)
  self.assertEqual(len([a for a in r['analysis']['features'] if a['focus']]),5)
  self.assertEqual(len(r['analysis']['missing_regions']),4)
  q=r['quality']
  self.assertEqual((q['expected'],q['absent'],q['rejected'],q['retention_pct']),(780,0,0,100))
  self.assertEqual(len(q['jumps']),16)
  self.assertEqual(q['reasons'],[])
 def test_dirty_records(self):
  r=process_file((ROOT/'data/issues-example.csv').read_bytes(),'issues.csv')
  self.assertEqual(r['summary'],{'input':8,'kept':2,'excluded':6})
  self.assertEqual(r['changes']['derived'],1);self.assertEqual(r['changes']['exact_duplicates'],1);self.assertEqual(r['changes']['conflicts'],2)
  self.assertIsNone(r['analysis']['base'])
  q=r['quality']
  self.assertEqual((q['retention_pct'],q['duplicates'],q['conflicts'],q['missing_total']),(25,1,2,2))
  self.assertEqual(sum(row['条数'] for row in q['reasons']),6)
  self.assertEqual(q['reasons'][0]['位置示例'],'第7行、第8行')
  self.assertEqual(q['coverage'][0]['有记录但未保留'],'河北、山西、陕西')
  package,report=build_exports(r)
  self.assertEqual(json.loads(report)['quality'],q)
  with zipfile.ZipFile(io.BytesIO(package)) as archive:
   self.assertEqual(archive.read('数据质量报告.html'),quality_html(r))
   self.assertIn('保留率 25.0%',quality_html(r).decode())
 def test_report_for_no_valid_records_and_untrusted_name(self):
  sample=b'province,year,total_mt\nunknown,x,-1\n'
  r=process_file(sample,'<script>bad()</script>.csv')
  self.assertEqual(r['quality']['expected'],0)
  self.assertEqual(r['quality']['coverage'],[])
  html=quality_html(r).decode()
  self.assertIn('无法计算覆盖范围',html)
  self.assertIn('&lt;script&gt;',html)
  self.assertNotIn('<script>',html)
  with self.assertRaisesRegex(ValueError,'没有读取到数据记录'):
   process_file(b'province,year,total_mt\n','empty.csv')
 def test_gaps_and_jumps_never_impute_or_exclude(self):
  content=b'province,year,total_mt\nBeijing,2017,10\nBeijing,2018,5\nBeijing,2020,30\nTianjin,2017,0\nTianjin,2018,20\nTianjin,2020,-1\n'
  r=process_file(content,'sample.csv')
  q=r['quality']
  self.assertEqual((q['expected'],q['absent'],q['rejected']),(8,2,1))
  self.assertEqual(q['incomplete_parts'],5)
  self.assertEqual([row['同比（%）'] for row in q['jumps']],[-50.0])
  rows=comparison_rows(r['records'],['天津','北京'],2017,2020)
  self.assertEqual(list(rows[0]),['年份','天津','北京'])
  self.assertEqual([row['天津'] for row in rows],[0,20,None,None])
  self.assertEqual([row['北京'] for row in rows],[10,5,None,30])
 def test_annual_problem_position(self):
  rows=[['地区',None,'北京'],['煤',None,40],['油',None,30],['气',None,20],['水泥',None,10],['Total apparent CO2 emissions',None,90]]
  r=process_file(self.streaming_excel(rows,'2022',annual=True),'annual.xlsx')
  self.assertEqual(r['quality']['reasons'][0]['位置示例'],'C6')
  self.assertEqual(r['issues'][0]['source_column'],'C')
  self.assertEqual(r['quality']['rejected'],1)
 def test_unit_zero_and_alias(self):
  records,_,_=clean_records([{'province':'北京市','year':2017,'total_mt':0},{'province':'Beijing','year':2022,'total_mt':1000000}],'tonnes')
  self.assertEqual(records[-1]['total_mt'],1);self.assertIsNone(analyse(records)['features'][0]['growth_pct'])
  self.assertEqual(province_name('Shaanxi'),'陕西');self.assertEqual(province_name('Shanxi'),'山西')
 def test_invalid_and_inconsistent(self):
  records,issues,_=clean_records([{'province':'北京','year':2022,'total_mt':10,'coal_mt':1,'oil_mt':1,'gas_mt':1,'cement_mt':1},{'province':'北京','year':2022.5,'total_mt':2},{'province':'北京','year':2022,'total_mt':'inf'}])
  self.assertEqual(len(records),0);self.assertEqual(len(issues),3)
 def test_partial_coverage(self):
  records,_,_=clean_records([{'province':'北京','year':2021,'total_mt':1},{'province':'北京','year':2022,'total_mt':2},{'province':'天津','year':2022,'total_mt':2}]);self.assertFalse(analyse(records)['annual'][0]['complete'])
 def test_tolerance_in_tonnes_and_mt(self):
  for total,gap,keep in [(100,.5,True),(100,1,True),(100,1.1,False),(2_000_000,2,True),(2_000_000,2.1,False)]:
   for unit,scale in [('tonnes',1),('mt',1_000_000)]:
    with self.subTest(total=total,gap=gap,unit=unit):
     row=dict(province='北京',year=2022,total_mt=total/scale,coal_mt=(total-gap)/scale,oil_mt=0,gas_mt=0,cement_mt=0)
     records,issues,changes=clean_records([row],unit)
     self.assertEqual(bool(records),keep)
     self.assertEqual(len(records)+len(issues),1)
     if keep:
      self.assertEqual(records[0]['total_mt'],total/1_000_000)
      self.assertEqual(changes['converted'],int(unit=='tonnes'))
 def test_roundoff_at_absolute_and_relative_limits(self):
  for total,coal,oil,keep in [
   (540_000,286_000,253_999,True),
   (540_000,286_000,253_998.9999,False),
   (259_000_000,259_000_259,0,True),
   (259_000_000,259_000_259.0001,0,False),
  ]:
   for unit,scale in [('tonnes',1),('mt',1_000_000)]:
    with self.subTest(total=total,unit=unit,keep=keep):
     row=dict(province='北京',year=2022,total_mt=total/scale,coal_mt=coal/scale,oil_mt=oil/scale,gas_mt=0,cement_mt=0)
     records,issues,_=clean_records([row],unit)
     self.assertEqual(bool(records),keep)
     self.assertEqual(bool(issues),not keep)
 def test_overflow_is_not_a_derived_total(self):
  row=dict(province='北京',year=2022,coal_mt=1e308,oil_mt=1e308,gas_mt=0,cement_mt=0)
  records,issues,changes=clean_records([row])
  self.assertFalse(records)
  self.assertEqual(len(issues),1)
  self.assertEqual(changes['derived'],0)
 def test_growth_boundary_and_nonconsecutive_years(self):
  from research import compare,sensitivity
  records,_,_=clean_records([dict(province='北京',year=y,total_mt=v) for y,v in [(2017,100),(2022,110)]])
  a=analyse(records[::-1])
  self.assertEqual(a['years'],[2017,2022])
  self.assertIsNone(a['features'][0]['yoy_pct'])
  self.assertFalse(a['features'][0]['focus'])
  self.assertFalse(compare(records,2017,2022)['focus'])
  self.assertEqual([r['地区数量'] for r in sensitivity(records,2022)],[1,0,0,0])
  self.assertTrue(with_growth_threshold(a,5)['features'][0]['focus'])
  self.assertFalse(a['features'][0]['focus'])
 def test_overflowing_growth_is_missing_and_never_selected(self):
  from research import compare,sensitivity
  raw='province,year,total_mt\n北京,2017,1e-308\n北京,2021,1e-306\n北京,2022,50\n'
  result=process_file(raw.encode(),'data.csv')
  row=result['analysis']['features'][0]
  self.assertIsNone(row['growth_pct'])
  self.assertIsNone(row['yoy_pct'])
  self.assertFalse(row['focus'])
  paired=compare(result['records'],2017,2022)
  self.assertIsNone(paired['regions'][0]['累计增长率'])
  self.assertFalse(paired['focus'])
  self.assertEqual([r['地区数量'] for r in sensitivity(result['records'],2022)],[0,0,0,0])
  package,report=build_exports(result)
  self.assertEqual(json.loads(report)['analysis']['features'][0],row)
  with zipfile.ZipFile(io.BytesIO(package)) as z:
   exported=next(csv.DictReader(io.StringIO(z.read('末年统计.csv').decode('utf-8-sig'))))
   self.assertEqual((exported['growth_pct'],exported['yoy_pct'],exported['focus']),('','','False'))
 def test_export_keeps_selected_threshold_and_excel_dates(self):
  wb=openpyxl.Workbook()
  wb.active.append(['province','year','total_mt','updated','elapsed'])
  for year,value in [(2017,100),(2022,115)]:
   wb.active.append(['北京',year,value,datetime(2023,1,2),timedelta(hours=25)])
  data=io.BytesIO()
  wb.save(data)
  result=process_file(data.getvalue(),'data.xlsx')
  self.assertTrue(result['analysis']['features'][0]['focus'])
  result['analysis']=with_growth_threshold(result['analysis'],20)
  package,report=build_exports(result)
  with zipfile.ZipFile(io.BytesIO(package)) as z:
   self.assertEqual(z.read('完整处理记录.json'),report)
   rows=list(csv.DictReader(io.StringIO(z.read('末年统计.csv').decode('utf-8-sig'))))
   self.assertEqual(rows[0]['focus'],'False')
  saved=json.loads(report)
  self.assertEqual(saved['raw_preview'][1][-2:],['2023-01-02T00:00:00','1 day, 1:00:00'])
  self.assertEqual(saved['analysis']['growth_threshold_pct'],20)
  self.assertFalse(saved['analysis']['features'][0]['focus'])
 def test_bad_input(self):
  with self.assertRaises(ValueError):process_file(b'wrong,header\n1,2','bad.csv')
  with self.assertRaises(ValueError):process_file(b'a'*4000000,'huge.csv')

class InputIntegrityTests(unittest.TestCase):
 def test_csv_fields_do_not_shift_and_positions_use_physical_start_lines(self):
  data=('province,year,total_mt,note\r\n'
        'Beijing,2020,1230,"含逗号,还有\r\n一行备注"\r\n'
        'Beijing,2021,1,234.5,备注\r\n'
        'Beijing,2022,"1,234.5",备注\r\n'
        'Beijing,2023,1,234,\r\n'
        'Tianjin,2020,0\r\n')
  result=process_file(data.encode('utf-8-sig'),'table.csv')
  self.assertEqual(result['summary'],{'input':5,'kept':3,'excluded':2})
  self.assertEqual([r['total_mt'] for r in result['records']],[1230,1234.5,0])
  self.assertEqual([r['source_row'] for r in result['records']],[2,5,7])
  self.assertEqual([r['source_row'] for r in result['issues']],[4,6])
  self.assertTrue(all('双引号' in r['reason'] for r in result['issues']))
  q=result['quality']
  self.assertEqual((q['malformed_csv'],q['missing_total'],q['jumps']),(2,0,[]))
  self.assertIn('有 2 条 CSV',quality_html(result).decode())
  archive,_=build_exports(result)
  with zipfile.ZipFile(io.BytesIO(archive)) as z:
   errors=list(csv.DictReader(io.StringIO(z.read('问题清单.csv').decode('utf-8-sig'))))
   self.assertEqual([r['source_row'] for r in errors],['4','6'])
   self.assertTrue(all(r['province']==r['year']=='' for r in errors))

 def test_csv_extra_fields_before_keys_do_not_affect_region_coverage(self):
  data=b'total_mt,province,year\n1,234,Beijing,2021\n50,Tianjin,2022\n'
  result=process_file(data,'table.csv')
  self.assertEqual(result['quality']['regions'],['天津'])
  self.assertEqual(result['quality']['expected'],1)
  self.assertEqual(result['quality']['malformed_csv'],1)
  self.assertNotIn('total_mt',result['raw_records'][0])

 def test_numbers_require_valid_grouping_and_missing_is_distinct(self):
  header='province,year,total_mt,coal_mt,oil_mt,gas_mt,cement_mt\n'
  inputs=['"1,234.5"','2，345，000','1 200.5','+1.25e2','.75','1.']
  data=header+''.join(f'Beijing,{2000+i},{v}\n' for i,v in enumerate(inputs))
  result=process_file(data.encode(),'numbers.csv')
  self.assertEqual([r['total_mt'] for r in result['records']],[1234.5,2345000,1200.5,125,.75,1])
  for bad in ['"12,34"','"1,23,456"','"1,234，567"','1 2','1_000','1.2.3','1e309','-1','3，4']:
   with self.subTest(bad=bad):
    data=header+f'Beijing,2020,{bad},1,1,1,1\nTianjin,2020,,1,1,1,1\n'
    result=process_file(data.encode(),'numbers.csv')
    self.assertEqual(result['summary']['kept'],1)
    self.assertEqual(result['quality']['missing_total'],1)
    self.assertEqual(result['changes']['derived'],1)
    self.assertIn('total_mt',result['issues'][0]['reason'])
  data=header+'Beijing,20 22,5\nBeijing,"2,022",5\nBeijing,2022,5,3 4\n'
  result=process_file(data.encode(),'numbers.csv')
  self.assertEqual(result['summary']['kept'],0)
  self.assertIn('coal_mt',result['issues'][2]['reason'])

 def test_csv_stream_limits_preview_and_decoding_failures(self):
  rows=['province,year,total_mt,a,b,c,d,e,f']+[f'Beijing,{2000+i},42,1,2,3,4,5,6' for i in range(12)]
  content='\n'.join(rows).encode()
  result=process_file(content,'preview.csv')
  self.assertEqual(result['raw_preview'],[r.split(',')[:8] for r in rows[:9]])
  with patch('pipeline.MAX_ROWS',12):
   self.assertEqual(process_file(content,'preview.csv')['summary']['kept'],12)
   with self.assertRaisesRegex(ValueError,'50,000'):
    process_file(content+b'\nBeijing,2020,0','large.csv')
  with self.assertRaisesRegex(ValueError,'UTF-8'):
   process_file(content+b'\nBeijing,2020,0,'+b'x'*9000+b'\xff','decode.csv')
  with self.assertRaisesRegex(ValueError,'引号'):
   process_file(content+b'\nTianjin,2022,"3,000','bad.csv')

 def annual_excel(self,second,missing_header=False):
  book=openpyxl.Workbook()
  book.active.title='NOTE'
  book.active.append(['Unit: Mt'])
  base=[['Fossil fuel','Raw coal total',20],[None,'Crude oil total',5],
        [None,'Natural gas total',10],['Process','Cement',5]]
  for year,parts in [('2020',base),('2021',second)]:
   sheet=book.create_sheet(year)
   sheet.append([None,'Items',None if missing_header else 'Beijing','Tianjin'])
   for row in parts:sheet.append([*row,1])
   sheet.append(['Total apparent CO2 emissions (mt)',None,40,4])
  data=io.BytesIO()
  book.save(data)
  return data.getvalue()

 def test_annual_parts_follow_labels_not_position(self):
  from attribution import compare
  parts=[['油','CRUDE   OIL TOTAL',5],[None,'Raw coal total',20],['水泥',None,5],['气',None,10]]
  result=process_file(self.annual_excel(parts),'annual.xlsx')
  self.assertEqual(result['summary']['kept'],4)
  row=result['records'][1]
  self.assertEqual([row[k] for k in ['coal_mt','oil_mt','gas_mt','cement_mt']],[20,5,10,5])
  self.assertEqual([p['增加量'] for p in compare(result['records'],2020,2021)['sources']],[0]*4)

 def test_annual_ambiguous_labels_are_rejected_with_location(self):
  rest=[['油',None,5],['气',None,10],['水泥',None,5]]
  for bad,reason in [(['煤','Crude oil total',20],'冲突'),(['油',None,20],'重复'),
                     ([None,'unknown',20],'无法识别'),([None,None,20],'缺失')]:
   with self.subTest(bad=bad),self.assertRaisesRegex(ValueError,f'2021年第2行.*{reason}'):
    process_file(self.annual_excel([bad,*rest]),'annual.xlsx')

 def test_annual_blank_province_with_data_is_reported(self):
  parts=[['煤',None,20],['油',None,5],['气',None,10],['水泥',None,5]]
  result=process_file(self.annual_excel(parts,missing_header=True),'annual.xlsx')
  self.assertEqual(result['summary'],{'input':4,'kept':2,'excluded':2})
  self.assertEqual([r['source_column'] for r in result['issues']],['C','C'])
  self.assertTrue(all('C6' in row['位置示例'] for row in result['quality']['reasons']))

 def test_tabular_year_sheet_with_a_region_named_metadata_column(self):
  book=openpyxl.Workbook()
  book.active.title='2022'
  book.active.append(['province','year','total_mt','北京'])
  book.active.append(['北京',2022,4,'备注'])
  data=io.BytesIO()
  book.save(data)
  result=process_file(data.getvalue(),'table.xlsx')
  self.assertEqual(result['file']['format'],'统一字段Excel')
  self.assertEqual(result['records'][0]['total_mt'],4)

 def test_derived_total_rounding_retains_reported_number_in_both_orders(self):
  header='province,year,total_mt,coal_mt,oil_mt,gas_mt,cement_mt\n'
  a='Beijing,2021,,0.1,0.2,0,0\n'
  b='Beijing,2021,0.3,0.1,0.2,0,0\n'
  for unit in ['mt','tonnes']:
   for data,kept in [(a+b,3),(b+a,2)]:
    with self.subTest(data=data,unit=unit):
     result=process_file((header+data).encode(),'derived.csv',unit)
     self.assertEqual(result['summary'],{'input':2,'kept':1,'excluded':1})
     self.assertEqual(result['quality']['duplicates'],1)
     self.assertEqual(result['changes']['derived_duplicates'],1)
     self.assertEqual(result['changes']['exact_duplicates'],0)
     self.assertIn('舍入差',result['issues'][0]['reason'])
     row=result['records'][0]
     self.assertEqual(row['source_row'],kept)
     self.assertEqual(row['total_mt'],.3 if unit=='mt' else .3/1e6)
     self.assertNotIn('_derived',row)

 def test_derived_total_never_masks_real_disagreements(self):
  base=dict(province='北京',year=2022,coal_mt=.1,oil_mt=.2,gas_mt=0,cement_mt=0)
  for raw in [[base,dict(base,total_mt=.30000001)],
              [base,dict(base,total_mt=.3),dict(base,total_mt=.1+.2)],
              [base,dict(base,total_mt=.3,coal_mt=.10000001)]]:
   with self.subTest(raw=raw):
    records,issues,changes=clean_records(raw)
    self.assertFalse(records)
    self.assertEqual(len(issues),len(raw))
    self.assertEqual(changes['conflicts'],len(raw))
    self.assertEqual(changes['derived_duplicates'],0)

class AttributionTests(unittest.TestCase):
 def test_single_region_trend_preserves_unobserved_years(self):
  from charts import trend
  rows=[dict(province='北京',year=2018,total_mt=0),dict(province='北京',year=2021,total_mt=2),
        dict(province='河北',year=2020,total_mt=3)]
  beijing=trend(rows,'北京').data[0]
  self.assertEqual(list(beijing.x),[2018,2019,2020,2021])
  self.assertEqual(list(beijing.y),[0,None,None,2])
  self.assertFalse(beijing.connectgaps)
  self.assertEqual(list(trend(rows).data[0].y),[0,None,3,2])

 def test_signed_contributions_with_decline_and_missing_endpoint(self):
  from attribution import ABS_SHARE, NET_SHARE, compare, describe
  records,_,_=clean_records([
   dict(province=p,year=y,total_mt=v) for p,y,v in [
    ('北京',2018,10),('北京',2020,16),('天津',2018,20),('天津',2020,10),
    ('河北',2018,90),('河北',2019,0),('福建',2019,50),('陕西',2020,500)]])
  selected=['天津','北京','河北','福建','山西']
  result=compare(records,2018,2020,selected)
  self.assertEqual(result['excluded'],['河北','福建','山西'])
  self.assertEqual((result['coverage'],result['positive'],result['negative'],result['net']),(2,6,-10,-4))
  self.assertEqual([r[NET_SHARE] for r in result['regions']],[-150,250])
  self.assertEqual([r[ABS_SHARE] for r in result['regions']],[37.5,62.5])
  self.assertFalse(result['sources'])
  rows=comparison_rows(records,selected,2018,2020)
  stats=describe(rows,selected)
  self.assertEqual([s['年均值'] for s in stats],[15,13,45,50,None])
  self.assertEqual(stats[2]['最低值'],0)
  self.assertEqual([s['缺测年数'] for s in stats],[1,1,1,2,3])

 def test_contributions_do_not_divide_by_cancellation_or_no_movement(self):
  from attribution import ABS_SHARE, NET_SHARE, compare
  for a,b,c,d,shares in [
    (0,1,1,0,[50,50]),(.1,.2,.3,.2,[50,50]),(2,2,0,0,[None,None])]:
   with self.subTest(endpoints=(a,b,c,d)):
    rows=[dict(province=p,year=y,total_mt=v) for p,y,v in [
     ('北京',2018,a),('北京',2020,b),('天津',2018,c),('天津',2020,d)]]
    result=compare(rows,2018,2020)
    self.assertIsNone(result['denominator'])
    for row,expected in zip(result['regions'],shares):
     self.assertIsNone(row[NET_SHARE])
     if expected is None:self.assertIsNone(row[ABS_SHARE])
     else:self.assertAlmostEqual(row[ABS_SHARE],expected)
     if row['起年总量']==0:self.assertIsNone(row['累计增长率'])

 def test_incomplete_components_do_not_force_partial_attribution(self):
  from attribution import NET_SHARE, compare
  rows=[dict(province='北京',year=y,total_mt=t,coal_mt=c,oil_mt=o,gas_mt=0,cement_mt=0)
        for y,t,c,o in [(2019,10,8,2),(2022,12,6,6)]]
  result=compare(rows,2019,2022)
  self.assertEqual([r[NET_SHARE] for r in result['sources']],[-100,200,0,0])
  self.assertEqual(result['residual'],0)
  rows[1]['total_mt']+=.0000005
  self.assertAlmostEqual(compare(rows,2019,2022)['residual'],.0000005)
  rows[1]['gas_mt']=None
  result=compare(rows,2019,2022)
  self.assertEqual(result['regions'][0][NET_SHARE],100)
  self.assertEqual(result['sources'],[])
  self.assertIsNone(result['residual'])

 def test_same_year_unpaired_and_overflow(self):
  from attribution import NET_SHARE, compare
  from research import sensitivity
  rows=[dict(province='北京',year=2019,total_mt=0),dict(province='天津',year=2022,total_mt=1)]
  self.assertEqual(compare(rows,2019,2019)['coverage'],0)
  self.assertEqual(compare([],2019,2022)['coverage'],0)
  self.assertIsNone(sensitivity(rows,2022)[0]['地区数量'])
  rows=[dict(province=p,year=y,total_mt=v) for p in ['北京','天津'] for y,v in [(2019,0),(2022,1e308)]]
  result=compare(rows,2019,2022)
  self.assertIsNone(result['net'])
  self.assertIsNone(result['regions'][0][NET_SHARE])
  json.dumps(result,allow_nan=False)

 def test_research_workbook_reconciles_to_sample(self):
  from app_assets import sample_bytes
  from attribution import NET_SHARE, compare, describe
  from research_book import research_book
  sample=process_file(sample_bytes(),'sample.xlsx')
  regions=['北京','天津']
  annual=comparison_rows(sample['records'],regions,1997,2022)
  result=compare(sample['records'],1997,2022,regions)
  payload=research_book(annual,describe(annual,regions),result,sample['file']['sha256'])
  book=openpyxl.load_workbook(io.BytesIO(payload))
  self.assertEqual(len(book['可编辑图表']._charts),3)
  self.assertEqual(book['逐年数据'].dimensions,'A1:C27')
  notes=dict(list(book['口径与汇总'].values)[1:])
  self.assertEqual(notes['输入文件 SHA-256'],sample['file']['sha256'])
  self.assertAlmostEqual(notes['净变化'],88.7415957111111)
  for title in ['地区贡献','来源贡献']:
   sheet=book[title]
   headers=list(next(sheet.values))
   self.assertAlmostEqual(sum(r[headers.index(NET_SHARE)] for r in list(sheet.values)[1:]),100)
   self.assertAlmostEqual(sum(r[headers.index('增加量')] for r in list(sheet.values)[1:]),notes['净变化'])
  self.assertFalse(any(c.data_type=='f' for s in book for row in s for c in row))

 def test_research_workbook_keeps_gaps_and_absent_contributions(self):
  from attribution import compare, describe
  from research_book import research_book
  regions=['北京','河北']
  rows=[dict(province='北京',year=2018,total_mt=0),dict(province='河北',year=2020,total_mt=1)]
  annual=comparison_rows(rows,regions,2018,2020)
  payload=research_book(annual,describe(annual,regions),compare(rows,2018,2020),'0'*64)
  book=openpyxl.load_workbook(io.BytesIO(payload))
  self.assertEqual(list(book['逐年数据'].values)[1:],[(2018,0,None),(2019,None,None),(2020,None,1)])
  self.assertNotIn('地区贡献',book.sheetnames)
  self.assertNotIn('来源贡献',book.sheetnames)
  self.assertEqual(book['可编辑图表']._charts[0].display_blanks,'gap')

if __name__=='__main__':unittest.main()
