# -*- coding: utf-8 -*-
"""录入《555.xls》喀什地区塔县2027年三类资金项目储备清单 中指定的 4 个项目"""
import pandas as pd, re, sqlite3, sys
sys.stdout.reconfigure(encoding='utf-8')
P = r'C:\Users\Admin（无密码）\Desktop\555.xls'
TARGETS = ['喀什地区塔什库尔干县再生水利用项目',
           '喀什地区塔什库尔干县供水管网改建工程项目',
           '塔什库尔干县地热综合发利用项目',
           '塔什库尔干塔吉克自治县土根曼苏小型水源工程']
# 已存在于库中的（人工核对）
EXIST = {'塔什库尔干塔吉克自治县土根曼苏小型水源工程': '新疆塔什库尔干县土根曼苏小型水源工程'}


def s(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ''
    x = str(v).strip()
    return '' if x in ('nan', 'NaT') else x


def date_m(v):
    x = s(v)
    m = re.match(r'(\d{4})-(\d{2})', x)
    return f'{m.group(1)}-{m.group(2)}' if m else ''


df = pd.read_excel(P, sheet_name='总表', header=None)
rows = []
for i in range(len(df)):
    nm = s(df.iat[i, 1])
    if nm in TARGETS:
        rows.append((i, nm, df))
print(f'匹配到 {len(rows)} 条')

con = sqlite3.connect('xinjiang_water_projects.db'); con.row_factory = sqlite3.Row
ins, upd = 0, 0
for idx, nm, d in rows:
    g = lambda c: s(d.iat[idx, c])
    inv = g(10)
    inv27 = g(11)
    note = ('【塔县2027储备清单】'
            + f'序号：{g(0)}'
            + (f'；行业领域：{g(6)}' if g(6) else '')
            + (f'；谋划方向：{g(5)}' if g(5) else '')
            + (f'；所属147重大工程：{g(7)}' if g(7) else '')
            + (f'；2027年计划投资：{inv27}万元' if inv27 else '')
            + (f'；政府/民间投资：{g(9)}' if g(9) else '')
            + (f'；初设深度：{g(23)}' if g(23) else '')
            + (f'；地直监管：{g(27)}' if g(27) else ''))
    target = EXIST.get(nm)
    if target:
        r = con.execute('SELECT row_id,备注 FROM projects WHERE 项目名称=?', (target,)).fetchone()
        if r:
            old = str(r['备注'] or '').strip()
            if old in ('-', '—'):
                old = ''
            new = (old + ' | ' + note) if old else note
            con.execute('UPDATE projects SET 备注=? WHERE row_id=?', (new, r['row_id']))
            upd += 1
            print(f'   更新: {target[:42]:44} {inv}万')
            continue
    rec = {k: '' for k in (
        'id', '地州', '项目类型', '分类号', '项目名称', '建设内容及规模', '总投资_万元',
        '政府投资_万元', '其他投资_万元', '年2026预计完成投资_万元', '年2026政府投资_万元',
        '年2026其他投资_万元', '计划开工时间', '计划竣工时间', '建设地点', '项目法人',
        '项目单位性质', '联系人及联系方式', 'created_at', '资金来源', '设计单位', '招标代理',
        '项目进展情况', '关键关系资源', '关系资源级别', '关系资源备注', '业主决策层联系人',
        '业主决策层职务', '业主参与层联系人', '业主参与层职务', '业主操作层联系人',
        '业主操作层职务', '政府实施单位', '公共资源中心联系人', '主要竞争对手', '评标专家',
        '投标策略要点', '策划责任人', '市场经理', '攻关状态', '下一步行动', '预计招标时间',
        '中标概率(%)', '备注')}
    rec['项目名称'] = nm
    rec['地州'] = '喀什地区'
    rec['建设地点'] = g(3) or '塔什库尔干县'
    rec['项目类型'] = '储备' if g(4) in ('谋划', '储备') else (g(4) or '储备')
    rec['分类号'] = '早期'
    rec['建设内容及规模'] = g(2) or '-'
    rec['总投资_万元'] = inv
    rec['资金来源'] = g(8) or '-'
    rec['计划开工时间'] = date_m(d.iat[idx, 24]) or '-'
    rec['计划竣工时间'] = date_m(d.iat[idx, 25]) or '-'
    rec['项目法人'] = g(26) or '-'
    rec['项目进展情况'] = '谋划（' + (f'初设深度：{g(23)}' if g(23) else '前期谋划') + '）'
    rec['备注'] = note
    for f in ('项目单位性质', '联系人及联系方式', '设计单位', '招标代理'):
        rec[f] = '-'
    try:
        rec['总投资数值'] = float(inv) if inv else None
    except ValueError:
        rec['总投资数值'] = None
    rec['id'] = None
    rec['原始序号'] = None
    rec['当前看板'] = 1
    rec['重点跟踪'] = 0
    rec['数据来源'] = '塔县2027三类资金储备清单(555.xls)'
    rec['数据质量'] = 'ok'
    cols = list(rec.keys())
    con.execute(f'INSERT INTO projects ({",".join(chr(34)+c+chr(34) for c in cols)}) '
                f'VALUES ({",".join("?"*len(cols))})', [rec[c] for c in cols])
    ins += 1
    print(f'   新增: {nm[:42]:44} {inv}万  {rec["项目法人"]}')

con.commit()
print(f'\n新增 {ins} 条，更新 {upd} 条')
print('库内合计', con.execute('SELECT COUNT(*) FROM projects').fetchone()[0],
      '| 当前有效', con.execute('SELECT COUNT(*) FROM projects WHERE 当前看板=1').fetchone()[0])
con.close()
