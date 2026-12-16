# -*- coding: utf-8 -*-
"""录入和田两份表中的水利项目（按水利用途筛选）"""
import json, re, sqlite3, sys, difflib
sys.stdout.reconfigure(encoding='utf-8')
new = json.load(open('_water_new.json', encoding='utf-8'))

# 水利口径筛选（按 1-based 序号，依据 建设内容 判断）
KEEP = [2, 3, 4, 5, 8, 9, 10, 11, 12, 13, 14, 15, 16, 19, 29, 30, 31, 32,
        33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 47, 61, 71]
DROP_NOTE = {
    1: '以工代赈（村容村貌）', 6: '山水林田湖草沙生态修复', 7: '山水林田湖草沙生态修复',
    17: '冷水鱼养殖产业园', 18: '矿泉水厂加工', 20: '乡村振兴综合', 21: '设施农业产业园',
    22: '畜牧业服务网点', 23: '湿地公园保护恢复', 24: '生态治理（防护林）',
    25: '三北工程奖补（红枣基地）', 26: '防沙治沙', 27: '农田整治（土地碎片化）',
    28: '防沙治沙', 43: '高标准农田提升', 44: '高标准农田新建', 45: '设施种植业',
    46: '农村基础设施综合', 48: '农产品质量安全实验室', 49: '美丽乡村',
    50: '农副产品服务中心', 51: '粪污处理', 52: '黑羊保种选育', 53: '农产品加工',
    54: '盐碱地改良', 55: '现代农业产业园', 56: '产业强镇（肉羊）', 57: '村内道路',
    58: '人居环境整治', 59: '农田防护林', 60: '农机服务设施', 62: '病虫害监测',
    63: '黑羊种质资源', 64: '农田数字化监测', 65: '饲草种植', 66: '农技科普实训',
    67: '工程固沙', 68: '沙漠边缘阻击战', 69: '防沙治沙', 70: '沙产业',
}


def norm(x):
    x = re.sub(r'\s+', '', str(x or ''))
    for a, b in [('（', '('), ('）', ')'), ('—', '-'), ('－', '-'), ('·', ''), ('“', ''), ('”', '')]:
        x = x.replace(a, b)
    return x.strip()


con = sqlite3.connect('xinjiang_water_projects.db'); con.row_factory = sqlite3.Row
db = [dict(r) for r in con.execute('SELECT row_id,项目名称,当前看板 FROM projects')]

keep_rows, dropped = [], []
for i, r in enumerate(new, 1):
    if i in KEEP:
        keep_rows.append(r)
    else:
        dropped.append((i, r['项目名称'], DROP_NOTE.get(i, '非水利')))
print(f'候选 {len(new)} 条 → 水利 {len(keep_rows)} 条，排除 {len(dropped)} 条')

# 再查一次是否已在库
final = []
for r in keep_rows:
    n = norm(r['项目名称'])
    dup = None
    for x in db:
        xn = norm(x['项目名称'])
        if n == xn or n in xn or xn in n:
            dup = x; break
    if dup is None:
        for x in db:
            if difflib.SequenceMatcher(None, n, norm(x['项目名称'])).ratio() >= 0.9:
                dup = x; break
    if dup:
        print(f'   [重复跳过] {r["项目名称"][:40]} -> {dup["项目名称"][:38]}')
    else:
        final.append(r)
print(f'最终新增 {len(final)} 条\n')


def inv_of(v):
    v = str(v or '').replace(',', '').strip()
    try:
        return float(v)
    except ValueError:
        return None


ins = 0
for r in final:
    inv = inv_of(r.get('总投资'))
    note = '【和田2027年500万元以上项目表】'
    if r.get('行业领域'):
        note += f"行业领域：{r['行业领域']}；"
    if r.get('2027年预计完成投资'):
        note += f"2027年预计完成投资：{r['2027年预计完成投资']}万元；"
    if r.get('项目单位性质'):
        note += f"单位性质：{r['项目单位性质']}；"
    if r.get('发布招标公告'):
        note += f"发布招标公告：{r['发布招标公告']}；"
    if r.get('完成招标'):
        note += f"完成招标：{r['完成招标']}；"
    note = note.rstrip('；')
    loc = r.get('建设地点') or ''
    if not loc:
        m = re.search(r'(策勒县|于田县|民丰县|皮山县|墨玉县|和田县|和田市|洛浦县|和安县|和康县)', r['项目名称'])
        loc = m.group(1) if m else '策勒县'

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
    rec['项目名称'] = r['项目名称']
    rec['地州'] = '和田地区'
    rec['建设地点'] = loc
    rec['项目类型'] = '储备'
    rec['分类号'] = '早期'
    rec['建设内容及规模'] = r.get('建设内容及规模') or '-'
    rec['总投资_万元'] = str(r.get('总投资') or '')
    rec['资金来源'] = r.get('资金来源') or '-'
    rec['计划开工时间'] = r.get('计划开工时间') or '-'
    rec['计划竣工时间'] = r.get('计划竣工时间') or '-'
    rec['项目法人'] = r.get('项目法人') or '-'
    rec['项目单位性质'] = r.get('项目单位性质') or '-'
    rec['联系人及联系方式'] = r.get('联系人及联系方式') or '-'
    rec['项目进展情况'] = r.get('项目进展情况') or '前期'
    rec['备注'] = note
    for f in ('设计单位', '招标代理'):
        rec[f] = '-'
    rec['总投资数值'] = inv
    rec['id'] = None
    rec['原始序号'] = None
    rec['当前看板'] = 1
    rec['重点跟踪'] = 0
    rec['数据来源'] = r['来源']
    rec['数据质量'] = 'ok' if inv else 'ok(总投资待补)'
    cols = list(rec.keys())
    con.execute(f'INSERT INTO projects ({",".join(chr(34)+c+chr(34) for c in cols)}) '
                f'VALUES ({",".join("?"*len(cols))})', [rec[c] for c in cols])
    ins += 1
con.commit()
print(f'已录入 {ins} 条')
print('库内合计', con.execute('SELECT COUNT(*) FROM projects').fetchone()[0],
      '| 当前有效', con.execute('SELECT COUNT(*) FROM projects WHERE 当前看板=1').fetchone()[0])
con.close()
