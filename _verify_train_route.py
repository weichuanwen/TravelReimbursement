# -*- coding: utf-8 -*-
"""离线验证：extract_route 修复后的 16 个典型火车票/机票 OCR 文本样本"""
import os, sys, re
sys.path.insert(0, r'd:\Temp\TravelReimbursement2.0')

SRC = open(r'd:\Temp\TravelReimbursement2.0\TravelReimbursement.py', encoding='utf-8').read()

def json_load_commented(fobj, *a, **k):
    import json
    raw = fobj.read() if hasattr(fobj, 'read') else fobj
    if isinstance(raw, bytes): raw = raw.decode('utf-8')
    return json.loads(raw)

from typing import Tuple, Optional
exec_globals = {'re': re, 'Tuple': Tuple, 'Optional': Optional, 'json_load_commented': json_load_commented}
start = SRC.index("def extract_route(text: str)")
end = SRC.index("def extract_train_flight(text: str)")
code = compile(SRC[start:end], 'extract_route', 'exec')
exec(code, exec_globals)
extract_route = exec_globals['extract_route']

SAMPLES = [
    ("S01_始发站_终到站_标准", 
     "中国铁路电子客票报销凭证\n始发站: 南京南\n终到站: 上海虹桥\n车次: G1234\n二等座\n",
     "南京南", "上海虹桥"),

    ("S02_发站_到站_空格分隔", 
     "发站 北京南\n到站 济南西\nG101 2024-08-01 08:15开\n二等座 ¥184.50\n",
     "北京南", "济南西"),

    ("S03_箭头分隔符", 
     "南京南 → 上海虹桥  G1234  08:15 开  09:45 到",
     "南京南", "上海虹桥"),

    ("S04_开往方向", 
     "北京南 开往 杭州东  G2021  二等座",
     "北京南", "杭州东"),

    ("S05_至", 
     "广州南至深圳北  G6501  10:00开  10:29到",
     "广州南", "深圳北"),

    ("S06_长横_EM DASH", 
     "武汉—长沙南  G501",
     "武汉", "长沙南"),

    ("S07_双横", 
     "成都东——重庆北  G307",
     "成都东", "重庆北"),

    ("S08_同行带车次_带站字", 
     "南京南站 G1234 上海虹桥站  08:15  2车10A号",
     "南京南", "上海虹桥"),

    ("S09_同行带车次时间", 
     "北京南 G101 济南西 08:15开 09:45到 二等座",
     "北京南", "济南西"),

    ("S10_OCR反序_到达标签先出现_老逻辑必反",
     "终到站 上海虹桥站\n车次 G1234\n出发站 南京南站\n二等座  2024-08-01\n",
     "南京南", "上海虹桥"),

    ("S11_OCR反序_完整字段_到达先出现",
     "到达地：上海虹桥\n车次：G1\n出发地：南京南\n票价：¥134.50\n二等座\n",
     "南京南", "上海虹桥"),

    ("S12_两站正常顺序_无标签",
     "南京南站  上海虹桥站  G1234  二等座",
     "南京南", "上海虹桥"),

    ("S13_两站反序_标签提示校正",
     "上海虹桥站 终到\n南京南站 始发\nG1234 08:15开 09:45到\n",
     "南京南", "上海虹桥"),

    ("S14_出发站_到达站_老标签",
     "出发站: 武汉站\n到达站: 长沙南站\n车次 G501\n二等座\n",
     "武汉", "长沙南"),

    ("S15_飞机票_出发地_目的地",
     "航班号: CA1831\n出发地: 北京首都T3\n目的地: 上海虹桥T2\n日期 2024-08-01\n",
     "北京首都T3", "上海虹桥T2"),

    ("S16_飞机票_起飞_降落",
     "起飞: 北京首都T3  08:15\n降落: 广州白云T2  10:45\n航班号 CA1321\n",
     "北京首都T3", "广州白云T2"),
]

def main():
    total = len(SAMPLES)
    ok = 0
    failures = []
    for i, (name, text, exp_dep, exp_arr) in enumerate(SAMPLES, 1):
        dep, arr = extract_route(text)
        hit = (dep == exp_dep) and (arr == exp_arr)
        mark = '✅' if hit else '❌'
        msg = (f"{mark} [{i:02d}/{total}] {name}\n"
               f"    期望: ({exp_dep!r}, {exp_arr!r})\n"
               f"    实际: ({dep!r}, {arr!r})")
        if hit:
            ok += 1
        else:
            failures.append(msg)
        print(msg); print()
    print("=" * 72)
    if ok == total:
        print(f"🎉 全部通过: {ok}/{total}  (extract_route 修复验证成功)")
    else:
        print(f"❌ 未通过 {total-ok}/{total} 项：")
        for m in failures: print(m)

if __name__ == '__main__':
    main()
