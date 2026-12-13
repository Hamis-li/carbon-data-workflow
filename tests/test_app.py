from pathlib import Path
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
if __name__=='__main__':
 test_demo_navigation()
 print('App navigation and growth selection passed')
