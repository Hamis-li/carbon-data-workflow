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

if __name__=='__main__':
 test_demo_navigation()
 test_chart_exports_on_demand()
 print('App navigation, growth selection and deferred chart exports passed')
