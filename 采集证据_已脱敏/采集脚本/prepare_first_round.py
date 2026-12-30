from pathlib import Path
import json,re
from collections import Counter
w=Path('/mnt/agents/output/路线B_补采52工作')
rows=json.loads((w/'补采候选183条.json').read_text(encoding='utf-8'))
byid={f'N{i:03d}':r for i,r in enumerate(rows,1)}
selected_ids='1 6 7 9 17 18 26 27 28 32 33 38 41 43 48 60 61 72 74 80 81 83 87 90 92 93 94 96 98 102 103 105 108 109 111 115 124 130 132 135 139 142 143 145 146 149 150 151 152 157 158 166 168 170 171 172 173 174 180 181'.split()
selected_ids=[f'N{int(x):03d}' for x in selected_ids]
subtypes={
1:'才艺与运动',6:'旅行与城市体验',9:'才艺与运动',7:'才艺与运动',17:'城市与其他生活',18:'城市与其他生活',26:'家庭与情感日常',27:'工作与职业生活',28:'家庭与情感日常',32:'方言与地域文化',33:'家庭与情感日常',38:'乡村与三农',41:'美食与探店',43:'家庭与情感日常',48:'城市与其他生活',60:'才艺与运动',61:'才艺与运动',72:'城市与其他生活',74:'美食与探店',80:'城市与其他生活',81:'乡村与三农',83:'美食与探店',87:'城市与其他生活',90:'方言与地域文化',92:'家庭与情感日常',93:'城市与其他生活',94:'城市与其他生活',96:'方言与地域文化',98:'方言与地域文化',102:'家庭与情感日常',103:'城市与其他生活',105:'乡村与三农',108:'家庭与情感日常',109:'才艺与运动',111:'乡村与三农',115:'旅行与城市体验',124:'才艺与运动',130:'城市与其他生活',132:'城市与其他生活',135:'家庭与情感日常',139:'美食与探店',142:'乡村与三农',143:'才艺与运动',145:'乡村与三农',146:'工作与职业生活',149:'城市与其他生活',150:'才艺与运动',151:'才艺与运动',152:'美食与探店',157:'方言与地域文化',158:'城市与其他生活',166:'方言与地域文化',168:'工作与职业生活',170:'乡村与三农',171:'方言与地域文化',172:'旅行与城市体验',173:'工作与职业生活',174:'乡村与三农',180:'美食与探店',181:'校园青年'}
assert len(selected_ids)==60 and len(subtypes)==60
selected=[]
for n in map(lambda x:int(x[1:]),selected_ids):
    sid=f'N{n:03d}'; r=byid[sid]
    selected.append({'review_id':sid,'aweme_id':str(r['aweme_id']),'text':' '.join(r['desc'].split()),
                     'subtype':subtypes[n],'url':r['source_url'],'published_at':r['published_at'],
                     'collected_at':r['collected_at'],'raw':r})
(w/'第二轮候选60条.json').write_text(json.dumps(selected,ensure_ascii=False,indent=2),encoding='utf-8')
# 第一轮未入选原因：优先使用明确人工类别，无法判断的归入文案无法判断。
def nums(s): return {f'N{int(x):03d}' for x in s.split()}
manual={}
def put(group,reason):
    for x in group: manual[x]=reason
put(nums('3 10 16 19 20 22 23 39 49 66 68 78 82 84 86 106 117 120 125 131 133 144 147 153 156 160 163 165 167 175 176 177 178 182 183'),'游戏或虚拟内容')
put(nums('2 12 35 36 37 44 62 63 71 73 75 76 85 89 107 114 116 118 119 121 123 126 128 129 137 141 148 155 169'),'影视娱乐或混剪')
put(nums('8 13 21 24 29 40 47 51 52 54 57 59 69 70 77 100 107 113 122 127 138 161 179'),'营销推广')
put(nums('5 46 64 65 88 97 140 154 159 164'),'纯新闻资讯')
put(nums('4 30 42 45 55 101'),'非真实生活UGC')
put(nums('11 15 31 34 79 95 104 134 162'),'文案无法判断')
# 自动关键词只用于未被人复核类别覆盖的明显项。
for i,r in enumerate(rows,1):
    sid=f'N{i:03d}'
    if sid in selected_ids or sid in manual: continue
    text=r['desc']
    if re.search(r'游戏|手游|动漫|动画|AI|ai|AIGC|王者|和平精英|三角洲|原神|梦幻西游|无畏契约|部落冲突|后室',text): manual[sid]='游戏或虚拟内容'
    elif re.search(r'好剧|电影|电视剧|综艺|明星|娱乐|观影|经典港片|王牌对王牌',text): manual[sid]='影视娱乐或混剪'
    elif re.search(r'租房|优惠|促销|福利|店庆|周年庆|下载|下单|招生|培训|推荐|好物|品牌|价格|预约|旗舰店|家具|家电|洗发水|精华水|卫衣|包包|羽绒服',text): manual[sid]='营销推广'
    elif re.search(r'通报|新闻|天气|地震|报道|来源：|编辑：|名单',text): manual[sid]='纯新闻资讯'
    else: manual[sid]='文案无法判断'
first=[]
for i,r in enumerate(rows,1):
    sid=f'N{i:03d}'; keep=sid in selected_ids
    first.append({'review_id':sid,'aweme_id':str(r['aweme_id']),'text':' '.join(r['desc'].split()),
                  'first_result':'保留' if keep else '剔除','first_reason':None if keep else manual[sid],
                  'first_subtype':subtypes.get(i),'url':r['source_url'],'published_at':r['published_at'],'collected_at':r['collected_at']})
(w/'第一轮183条复核.json').write_text(json.dumps(first,ensure_ascii=False,indent=2),encoding='utf-8')
print('第一轮',Counter(x['first_result'] for x in first))
print('原因',Counter(x['first_reason'] for x in first if x['first_reason']))
print('第二轮候选',len(selected))
