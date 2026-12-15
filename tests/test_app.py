import json
from pathlib import Path
from unittest.mock import patch
import streamlit as st
from plotly.graph_objects import Figure
from streamlit.testing.v1 import AppTest
ROOT=Path(__file__).resolve().parents[1]
def test_demo_navigation():
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 assert not at.exception
 [b for b in at.button if b.label=='一键体验示例'][0].click().run()
 assert not at.exception
 assert at.session_state['result']['summary']['kept']==780
 for stage in ['03  整理表达','04  结果展示','05  云端与 Docker']:
  at.sidebar.radio[0].set_value(stage).run()
  assert not at.exception,[e.message for e in at.exception]
  if stage.startswith('04'):
   control=next(s for s in at.selectbox if s.label=='五年累计增长超过（%）')
   control.set_value(20).run()
   assert not at.exception
 a=at.session_state['result']['analysis']
 assert a['growth_threshold_pct']==20
 assert sum(row['focus'] for row in a['features'])==4
 at.sidebar.radio[0].set_value('04  结果展示').run()
 assert next(s for s in at.selectbox if s.label=='五年累计增长超过（%）').value==20
 assert not at.exception

def test_gap_workbook_download_and_reupload():
 import io
 import openpyxl
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 with patch.object(st,'download_button',wraps=st.download_button) as buttons:
  with patch('openpyxl.Workbook.save') as save:
   next(b for b in at.button if b.label=='试试缺年数据').click().run()
   assert not at.exception,[e.message for e in at.exception]
   save.assert_not_called()
  download=next(c.args[1] for c in buttons.call_args_list if c.args[0]=='下载缺口补录工作簿')
 quality=at.session_state['result']['quality']
 assert (quality['expected'],quality['absent'],quality['rejected'])==(9,1,1)
 assert at.session_state['result']['summary']['kept']==7
 at.sidebar.radio[0].set_value('01  上传数据').run()
 next(b for b in at.button if b.label=='一键体验示例').click().run()
 assert not at.exception and not any('补录工作簿' in b.label for b in at.download_button)
 # The callback belongs to the earlier result even after a new run.
 wb=openpyxl.load_workbook(io.BytesIO(download()))
 assert wb.active.max_row==10
 wb.active['C2']=10
 wb.active['C3']=13
 buf=io.BytesIO();wb.save(buf)
 at.sidebar.radio[0].set_value('01  上传数据').run()
 at.selectbox[0].set_value('吨二氧化碳').run()
 at.file_uploader[0].upload('fixed.xlsx',buf.getvalue(),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').run()
 next(b for b in at.button if b.label=='开始处理上传数据').click().run()
 assert not at.exception,[e.message for e in at.exception]
 assert at.session_state['result']['summary']['kept']==9
 assert at.session_state['result']['records'][1]['total_mt']==10
 assert not any('补录工作簿' in b.label for b in at.download_button)

def test_partial_data_shortcut_preserves_full_heatmap_scope():
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 data=b'province,year,total_mt\nBeijing,2020,0\nBeijing,2022,8\nHebei,2023,-5\n'
 at.file_uploader[0].upload('incomplete.csv',data,'text/csv').run()
 next(b for b in at.button if b.label=='开始处理上传数据').click().run()
 with patch.object(st,'plotly_chart',wraps=st.plotly_chart) as charts:
  next(b for b in at.button if b.label=='用已保留数据看图').click().run()
  assert not at.exception,[e.message for e in at.exception]
  plot=next(c.args[0].data[0] for c in charts.call_args_list if c.kwargs.get('key')=='04_时序热力图')
 assert list(plot.x)==[2020,2021,2022,2023]
 assert list(plot.y)==['北京','河北']
 assert [list(row) for row in plot.z]==[[0,None,8,None],[None]*4]
 assert any('部分年份或地区' in m.value for m in at.warning)

def test_chart_exports_on_demand():
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 next(b for b in at.button if b.label=='一键体验示例').click().run()
 def render_and_capture(control,value):
  with patch.object(st,'download_button',wraps=st.download_button) as buttons, patch.object(Figure,'to_html',return_value='') as html:
   control.set_value(value).run()
   assert not at.exception,[e.message for e in at.exception]
   html.assert_not_called()
  pages={c.kwargs['file_name']:c.args[1] for c in buttons.call_args_list if c.kwargs.get('mime')=='text/html'}
  assert len(pages)==7 and all(callable(page) for page in pages.values())
  links=[b for b in at.download_button if b.label=='下载此图交互页面']
  assert len(links)==7 and all(b.proto.ignore_rerun and b.proto.deferred_file_id for b in links)
  return pages['02_省级排名.html']
 original=render_and_capture(at.sidebar.radio[0],'04  结果展示')
 updated=render_and_capture(next(s for s in at.selectbox if s.label=='地图和排名年份'),2018)
 for year,download in [(2018,updated),(2022,original)]:
  html=download().decode('utf-8')
  title=f'{year}年排放量前十位'
  assert title in html or json.dumps(title) in html
  assert 'plotly.js v' in html and 'Plotly.newPlot(' in html

def test_upload_quality_and_comparison():
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 def upload(content):
  at.file_uploader[0].upload('table.csv',content,'text/csv').run()
  next(b for b in at.button if b.label=='开始处理上传数据').click().run()
  assert not at.exception,[e.message for e in at.exception]
  assert any(b.label=='下载质量报告 HTML' for b in at.download_button)
 upload(b'province,year,total_mt\nBeijing,2018,1\nTianjin,2020,2\nHebei,2020,3\n')
 assert at.session_state['result']['quality']['expected']==9
 at.sidebar.radio[0].set_value('04  结果展示').run()
 at.toggle[0].set_value(True).run()
 assert not at.exception,[e.message for e in at.exception]
 at.multiselect[0].set_value(['河北','北京']).run()
 at.slider[0].set_range(2019,2020).run()
 assert not at.exception,[e.message for e in at.exception]
 view=next(d.value for d in at.dataframe if list(d.value.columns)==['年份','河北','北京'])
 assert view['年份'].tolist()==[2019,2020] and view['北京'].isna().all()
 assert view['河北'].iloc[-1]==3 and any('下载对比' in b.label for b in at.download_button)
 at.sidebar.radio[0].set_value('01  上传数据').run()
 upload(b'province,year,total_mt\nUnknown,invalid,-1\n')
 assert at.session_state['result']['quality']['expected']==0
 at.sidebar.radio[0].set_value('05  云端与 Docker').run()
 assert not at.exception and any('成果包ZIP' in b.label for b in at.download_button)
 assert not any('全时段分析工作簿' in b.label for b in at.download_button)

def test_full_period_downloads_are_deferred_and_consistent():
 import io
 import zipfile
 import openpyxl
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 next(b for b in at.button if b.label=='一键体验示例').click().run()
 def capture():
  with patch.object(st,'download_button',wraps=st.download_button) as buttons:
   with patch('pipeline.safe_csv') as package, patch('openpyxl.Workbook.save') as save:
    at.sidebar.radio[0].set_value('05  云端与 Docker').run()
    assert not at.exception,[e.message for e in at.exception]
    package.assert_not_called()
    save.assert_not_called()
  exports={c.args[0]:c.args[1] for c in buttons.call_args_list if callable(c.args[1])}
  assert len(exports)==3
  return exports
 first=capture()
 at.sidebar.radio[0].set_value('04  结果展示').run()
 next(s for s in at.selectbox if s.label=='五年累计增长超过（%）').set_value(20).run()
 second=capture()
 for controls,threshold in [(second,20),(first,10)]:
  with patch('zipfile.ZipFile') as writer:
   report=controls['下载完整处理记录JSON']()
   writer.assert_not_called()
  assert json.loads(report)['analysis']['growth_threshold_pct']==threshold
  with zipfile.ZipFile(io.BytesIO(controls['下载本次成果包ZIP']())) as package:
   assert package.read('完整处理记录.json')==report
 book=openpyxl.load_workbook(io.BytesIO(first['下载全时段分析工作簿']()))
 assert book['逐年数据'].max_row==27 and book['逐年数据'].max_column==31
 assert book['地区贡献'].max_row==31 and book['来源贡献'].max_row==5

def test_previous_session_after_upgrade():
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30)
 at.session_state['result']={'summary':{'kept':780}}
 at.session_state['stage']='02  清洗检查'
 at.run()
 assert not at.exception and any('旧版处理流程' in w.value for w in at.warning)
 next(b for b in at.button if b.label=='一键体验示例').click().run()
 assert not at.exception and at.session_state['result']['quality']['expected']==780

def test_changed_or_failed_input_never_exposes_previous_exports():
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 def click(label):
  next(b for b in at.button if b.label==label).click().run()
  assert not at.exception,[e.message for e in at.exception]
 def assert_paused():
  assert at.session_state['result'] is None
  assert at.session_state['paused_result']['run']['id']==prior_id
  assert not any(any(label in b.label for label in ('质量报告','成果包','处理记录','工作簿','清洗结果'))
                 for b in at.download_button)
  assert any('上次成功处理' in e.value for e in at.text)
 click('一键体验示例')
 prior_id=at.session_state['result']['run']['id']
 at.sidebar.radio[0].set_value('01  上传数据').run()
 at.file_uploader[0].upload('invalid.csv',b'unknown,other\n1,2\n','text/csv').run()
 assert_paused()
 click('开始处理上传数据')
 assert at.error and any('表头' in t.value for t in at.text)
 for stage in ['02  清洗检查','04  结果展示','05  云端与 Docker']:
  at.sidebar.radio[0].set_value(stage).run()
  assert_paused()
 click('恢复上次成功结果')
 assert not at.error and at.session_state['result']['run']['id']==prior_id
 assert any('质量报告' in b.label for b in at.download_button)
 at.sidebar.radio[0].set_value('01  上传数据').run()
 at.selectbox[0].set_value('吨二氧化碳').run()
 assert_paused()
 at.file_uploader[0].upload('ok.csv',b'province,year,total_mt\nBeijing,2022,3000000\n','text/csv').run()
 click('开始处理上传数据')
 assert 'paused_result' not in at.session_state
 assert at.session_state['result']['records'][0]['total_mt']==3
 assert any('ok.csv' in e.value for e in at.text)

def test_misaligned_csv_rows_are_explained_in_the_report():
 at=AppTest.from_file(str(ROOT/'app.py'), default_timeout=30).run()
 csv=b'province,year,total_mt\nBeijing,2020,"1,230"\nBeijing,2021,1,234.5\n'
 at.file_uploader[0].upload('comma.csv', csv, 'text/csv').run()
 next(b for b in at.button if b.label=='开始处理上传数据').click().run()
 assert not at.exception,[e.message for e in at.exception]
 result=at.session_state['result']
 assert [row['total_mt'] for row in result['records']]==[1230]
 assert result['quality']['malformed_csv']==1 and not result['quality']['jumps']
 assert any('千分位' in msg.value for msg in at.markdown)

def test_research_book_tracks_selection_and_defers_work():
 import io
 import openpyxl
 at=AppTest.from_file(str(ROOT/'app.py'),default_timeout=30).run()
 next(b for b in at.button if b.label=='一键体验示例').click().run()
 at.sidebar.radio[0].set_value('04  结果展示').run()
 def capture(control):
  with patch.object(st,'download_button',wraps=st.download_button) as buttons:
   with patch('openpyxl.Workbook.save') as save:
    control.run()
    assert not at.exception,[e.message for e in at.exception]
    save.assert_not_called()
  button=next(b for b in at.download_button if b.label=='下载所选地区分析工作簿')
  assert button.proto.ignore_rerun and button.proto.deferred_file_id
  return next(c.args[1] for c in buttons.call_args_list if c.args[0]==button.label)
 original=capture(at.toggle[0].set_value(True))
 at.multiselect[0].set_value(['河北','天津','四川']).run()
 changed=capture(at.slider[0].set_range(2019,2022))
 for download,expected,years in [(changed,('年份','河北','天津','四川'),[2019,2020,2021,2022]),
                                 (original,('年份','北京','天津'),list(range(1997,2023)))]:
  book=openpyxl.load_workbook(io.BytesIO(download()))
  rows=list(book['逐年数据'].values)
  assert rows[0]==expected and [r[0] for r in rows[1:]]==years
 at.slider[0].set_range(2020,2020).run()
 assert not at.exception and any('两个不同的年份' in m.value for m in at.info)
 at.multiselect[0].set_value([]).run()
 assert not at.exception and not any('所选地区' in b.label for b in at.download_button)

if __name__=='__main__':
 test_demo_navigation()
 test_gap_workbook_download_and_reupload()
 test_partial_data_shortcut_preserves_full_heatmap_scope()
 test_chart_exports_on_demand()
 test_upload_quality_and_comparison()
 test_previous_session_after_upgrade()
 test_research_book_tracks_selection_and_defers_work()
 test_full_period_downloads_are_deferred_and_consistent()
 test_changed_or_failed_input_never_exposes_previous_exports()
 test_misaligned_csv_rows_are_explained_in_the_report()
 print('Navigation, deferred charts and research workbooks, diagnostics and comparison passed')
