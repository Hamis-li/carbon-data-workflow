"""Paired-year attribution and explicit controlled quality experiments."""
from __future__ import annotations
import pandas as pd
from pipeline import clean_records, growth_exceeds, safe_csv
from attribution import compare, comparison_rows, describe

def render_comparison(records, regions, years, chart):
    import streamlit as st
    import plotly.graph_objects as go
    from charts import style
    if len(regions)<2 or not st.toggle('多地区趋势对比'):
        return
    selected=st.multiselect('对比地区（最多 6 个）',regions,default=regions[:2],max_selections=6)
    start,end=years[0],years[-1]
    if start!=end:
        start,end=st.slider('对比年份范围',start,end,(start,end))
    if not selected:
        st.info('请至少选择一个地区。')
        return
    rows=comparison_rows(records,selected,start,end)
    st.caption('单位为百万吨二氧化碳。折线在缺测年份断开，下载表格中对应位置留空。')
    fig=go.Figure()
    for region,color in zip(selected,['#925035','#237a74','#4468a0','#b37416','#82568c','#465b36']):
        fig.add_scatter(name=region,x=[r['年份'] for r in rows],y=[r[region] for r in rows],
                        line_color=color,mode='lines+markers',connectgaps=False,
                        hovertemplate='%{x} 年 · %{y:,.2f} 百万吨')
    if any(r[p] is not None for r in rows for p in selected):
        fig=style(fig,f'{start}—{end} 年地区排放量',440)
        fig.update_layout(legend={'y':-.2},margin={'l':52,'r':12,'t':60,'b':100},title_font_size=16)
        fig.update_xaxes(tickformat='d',dtick=1 if end-start<8 else None)
        fig.update_yaxes(title='排放量 / 百万吨',rangemode='tozero',automargin=True)
        chart(fig,'多地区排放对比')
    else:
        st.info('所选年份内没有这些地区的有效记录。')
    st.dataframe(pd.DataFrame(rows),width='stretch',hide_index=True)
    st.download_button('下载对比 CSV（百万吨）',safe_csv(rows),f'地区排放对比_{start}-{end}.csv',
                       'text/csv',on_click='ignore',width='stretch')

    st.markdown('**所选地区统计与贡献**')
    render_study(records, selected, start, end, chart, '所选地区', rows)


def render_study(records, regions, start, end, chart, scope, annual=None):
    import streamlit as st
    import plotly.graph_objects as go
    from charts import style
    from research_book import research_book

    annual = annual if annual is not None else comparison_rows(records, regions, start, end)
    stats = describe(annual, regions)
    result = compare(records, start, end, regions)
    file_hash = st.session_state['result']['file']['sha256']
    st.caption('单位为百万吨二氧化碳。均值和极值只使用有观测的年份。不同地区有效年数可能不同。')
    st.dataframe(pd.DataFrame(stats), width='stretch', hide_index=True)
    st.download_button(f'下载{scope}分析工作簿', lambda: research_book(annual, stats, result, file_hash),
                       file_name=f'{scope}分析_{start}-{end}.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key=f'book-{scope}', on_click='ignore', width='stretch')
    st.caption('Excel 含逐年数据、指标口径和可用的贡献明细。可编辑图表随有效数据生成，趋势图最多展示 6 个地区。网页图表右上角的相机按钮可导出 SVG。')
    if start == end:
        st.info('请选择两个不同的年份来分解变化。')
        return
    if result['excluded']:
        st.info('缺少起年或末年记录，未参与贡献分解的地区包括' + '、'.join(result['excluded']) + '。')
    if not result['regions']:
        st.info('没有同时具备起年和末年记录的地区，无法分解变化。')
        return

    def amount(value):
        if value is None:
            return '超出数值范围'
        if value == 0:
            return '0'
        return f'{value:+.4g}' if abs(value) < .0001 else f'{value:+,.4f}'

    st.markdown(f'**{start}—{end} 年 · {scope}中有 {result["coverage"]} 个地区可配对**')
    st.write(f'增加合计 {amount(result["positive"])}，减少合计 {amount(result["negative"])}，'
             f'净变化 **{amount(result["net"])}** 百万吨。')
    if result['denominator'] is None:
        reason = '净变化超出数值范围' if result['net'] is None else '净变化为零或接近浮点误差'
        st.info(reason + '，净贡献率留空。可查看各地区的增减量及绝对变动占比。')
    st.caption('净贡献率为地区增减量除以配对地区净变化，可为负或大于 100%。净减少时，减少地区的净贡献率为正。'
               '绝对变动占比按增减量的绝对值计算，全部不变时留空。累计增长率以 % 计，起年为零时留空。')
    rows = result['regions'][::-1]
    fig = go.Figure(go.Bar(x=[r['增加量'] for r in rows], y=[r['省份'] for r in rows], orientation='h',
                           marker_color=['#925035' if r['增加量'] >= 0 else '#237a74' for r in rows],
                           hovertemplate='%{y} · %{x:+,.4f} 百万吨<extra></extra>'))
    title = f'{start}—{end} 年地区增减量'
    fig = style(fig, title, max(285, 145 + len(rows) * 24))
    fig.update_layout(margin=dict(l=58, r=16, t=65, b=62), title_font_size=16)
    fig.update_xaxes(title='增减量 / 百万吨', zeroline=True, zerolinecolor='#806d5d')
    fig.update_yaxes(showgrid=False, automargin=True)
    chart(fig, '06_地区增量' if scope == '全部地区' else '所选地区增量')
    st.dataframe(pd.DataFrame(result['regions']), width='stretch', hide_index=True)

    if not result['sources']:
        st.info('有配对地区的起年或末年分项不完整，保留地区贡献，暂不分解四类来源。')
        return
    if result['residual'] is None:
        st.info('分项汇总超出数值范围，请回查原始单位。')
        return
    st.markdown('**同一净变化按来源分解**')
    st.caption('四类来源也使用配对地区的净变化作分母，不能与地区贡献相加。'
               f'净变化减去四项增减量之和为 {result["residual"]:.4g} 百万吨，可能包含清洗允许的平衡差和舍入误差。')
    if scope == '全部地区':
        fig = go.Figure(go.Bar(x=[r['来源'] for r in result['sources']],
                               y=[r['增加量'] for r in result['sources']],
                               marker_color=['#925035' if r['增加量'] >= 0 else '#237a74'
                                             for r in result['sources']]))
        fig = style(fig, f'{start}—{end} 年分项增减量')
        fig.update_layout(title_font_size=16)
        fig.update_yaxes(title='增减量 / 百万吨', zeroline=True, zerolinecolor='#806d5d')
        chart(fig, '07_来源增量')
    st.dataframe(pd.DataFrame(result['sources']), width='stretch', hide_index=True)


def sensitivity(records: list[dict], end: int) -> list[dict]:
    years={r['year'] for r in records};out=[]
    for window in [3,5,10]:
        if end-window not in years:continue
        result=compare(records,end-window,end)
        for threshold in [5,10,15,20]:
            names=sorted(r['省份'] for r in result['regions'] if r['末年总量']>=result['threshold'] and growth_exceeds(r['累计增长率'],threshold))
            out.append({'窗口年数':window,'增长阈值':threshold,'可配对地区数':result['coverage'],
                        '地区数量':len(names) if result['coverage'] else None,
                        '名单':('、'.join(names) or '无') if result['coverage'] else '无配对数据'})
    return out

def quality_experiment(records: list[dict], year: int) -> list[dict]:
    base=[dict(r) for r in records if r['year']==year]
    if not base:return []
    target=max(base,key=lambda r:r['total_mt']);truth=sum(r['total_mt'] for r in base);out=[]
    for scenario in ['原始有效表','重复最大值一行','最大值误乘100万','最大值缺失后填0']:
        rows=[dict(r) for r in base]
        unit='mt'
        if scenario=='重复最大值一行':rows.append(dict(target))
        if scenario=='最大值误乘100万':
            for r in rows:
                if r['province']==target['province']:r['total_mt']*=1e6
        if scenario=='最大值缺失后填0':
            for r in rows:
                if r['province']==target['province']:r['total_mt']=0
        naive=sum(r['total_mt'] for r in rows)
        cleaned,issues,_=clean_records(rows,unit)
        total=sum(r['total_mt'] for r in cleaned)
        out.append({'人工情景':scenario,'直接汇总':naive,'直接偏差百分比':(naive/truth-1)*100 if truth else None,'检查后合计':total,'检查后地区数':len(cleaned),'问题条数':len(issues),'处理后偏差百分比':(total/truth-1)*100 if truth else None})
    return out

def render(records, chart, table):
    import streamlit as st
    years=sorted({r['year'] for r in records})
    if len(years)<2:st.info('增长来源分析至少需要两个年份。');return
    st.subheader('06 全部地区的变化与贡献')
    l,r=st.columns(2)
    start=l.selectbox('增长分析起年',years[:-1],index=years[:-1].index(years[-1]-5) if years[-1]-5 in years[:-1] else 0)
    end=r.selectbox('增长分析末年',[y for y in years if y>start],index=len([y for y in years if y>start])-1)
    regions = list(dict.fromkeys(r['province'] for r in records))
    render_study(records, regions, start, end, chart, '全部地区')
    st.markdown('**窗口和阈值敏感性**')
    windows = sensitivity(records,end)
    if windows:
        table(windows)
    else:
        st.info('缺少所选末年前 3、5 或 10 年的起年记录。')
    st.caption('上四分位数按每个窗口的共同地区计算。3、5、10年累计增长不能理解为同一种年增长率；本表用于检验筛选设定的影响，不是显著性检验。')
    st.markdown('**人工数据质量实验**');table(quality_experiment(records,end))
    st.warning('以上错误是从当前有效数据人工构造的对照实验，不代表原清单存在这些错误。规则可能隔离问题但无法恢复真值；地区减少后的合计不等于原完整口径。无分项时，总量单位错误也可能无法自动识别，需回查来源和单位。')
