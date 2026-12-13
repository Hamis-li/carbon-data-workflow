import csv,io,json,sys,unittest,zipfile
from datetime import datetime,timedelta
from pathlib import Path
from unittest.mock import patch
import openpyxl
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from pipeline import process_file,clean_records,analyse,province_name,with_growth_threshold,build_exports
from quality import quality_html
from research import comparison_rows
ROOT=Path(__file__).resolve().parents[1]
class PipelineTests(unittest.TestCase):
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
if __name__=='__main__':unittest.main()
