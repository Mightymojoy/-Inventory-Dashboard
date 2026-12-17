# -*- coding: utf-8 -*-
"""
ITO 库存看板 · 一键适配新系统数据源
=====================================================================
把新系统「库存查询」导出表，适配成库存看板 build_inventory.py 可直接
消费的「库存-每日.xlsx」格式（18 字段 + 匹配表 sheet），使现役刷新链路
（每日刷新.bat → 刷新库存看板.bat → build_inventory.py → 钉钉 → Vercel）
完全照旧运行，无需改 bat、无需改看板脚本。

适配内容（均为已裁定口径，禁止擅自更改）：
  1. 字段映射：可发库存=可用库存、库存=正品库存、7天=近7天净销量、
     14天=近15天净销量、月=近30天净销量、条形码=主条码、货品编号=货品编码、
     分类=货品分类、生产在途量=生产在途
  2. 行过滤：仅「正品仓」+ 仅「品牌=ITO」+ 剔除测试数据 + 仅在售 6 分类
  3. 四维回填：颜色/尺寸/系列 按「商家编码」从四维映射对照表回填
  4. 复制现役「匹配表（勿删）」sheet（补色码正码）

用法（日常）：
  把新系统导出表命名为「库存-每日-新.xlsx」放到 D:\\E盘文件\\ITO库存看板系统
  python 适配新数据源.py             -> 生成同目录 库存-每日.xlsx
  python 适配新数据源.py --force      -> 覆盖已存在的 库存-每日.xlsx

用法（指定路径 / 隔离演练）：
  python 适配新数据源.py "路径\\xxx.xlsx" --outdir "输出目录"
  python 适配新数据源.py --indir "输入目录" --outdir "输出目录"

  默认输入目录：D:\\E盘文件\\ITO库存看板系统
  默认输入文件：库存-每日-新.xlsx（兼容 可存-每日-新.xlsx、脚本同目录 库存-新.xlsx）
  默认输出：D:\\E盘文件\\ITO库存看板系统\\库存-每日.xlsx
  目标已存在时默认拒绝覆盖，需 --force 显式确认。
=====================================================================
"""
import openpyxl, os, sys, numbers, shutil

HERE = os.path.dirname(os.path.abspath(__file__))
ERP_DIR = HERE  # 自定位：脚本所在目录即工作目录（现役=ITO库存看板系统，演练=演练目录）
ERP_SRC = os.path.join(HERE, 'ERP库存概况-每日.xlsx')  # 匹配表来源随脚本位置，支持隔离演练
MAP_TABLE = os.path.join(HERE, '四维映射对照表.xlsx')  # 四维表随脚本位置
OUT_NAME = '库存-每日.xlsx'
# 新系统导出表默认命名（老大 2026-11-18 定：库存-每日-新），后两个为兼容兜底
SRC_NAMES = ['库存-每日-新.xlsx', '可存-每日-新.xlsx', '库存-新.xlsx']

# 看板 18 字段 -> 新表列（已裁定口径）
FIELD_MAP = {
    '商家编码': '商家编码', '货品名称': '货品名称', '货品简称': '货品简称',
    '货品编号': '货品编码', '分类': '货品分类', '品牌': '品牌', '条形码': '主条码',
    '可发库存': '可用库存', '库存': '正品库存', '采购在途': '采购在途',
    '生产在途量': '生产在途', '调拨在途': '调拨在途',
    '月销量': '近30天净销量', '7天销量': '近7天净销量', '14天销量': '近15天净销量',
    '零售价': '零售价', '颜色': '颜色', '尺寸': '尺码',
}
NUM_FIELDS = {'可发库存', '库存', '采购在途', '生产在途量', '调拨在途',
              '月销量', '7天销量', '14天销量', '零售价'}
ON_SALE = {'旅行箱', '包袋', '旅行生活', '定制包袋', '定制旅行箱', '套装'}
# 四维表列位（1-based）：D系列 / E分类 / F颜色 / G尺寸
FOUR_COL = {'系列': 4, '分类': 5, '颜色': 6, '尺寸': 7}


def blank(v):
    return v is None or (isinstance(v, str) and v.strip() == '')


def is_test(name, code):
    s = (str(name or '') + ' ' + str(code or '')).lower()
    return any(k in s for k in ['test', 'cs001', 'cs002', '测试', 'test123'])


def num(v):
    return v if isinstance(v, numbers.Number) else 0


def parse_args():
    src = None
    outdir = ERP_DIR
    indir = ERP_DIR
    force = False
    args = sys.argv[1:]
    i = 0
    while i < len(args):
        a = args[i]
        if a == '--outdir' and i + 1 < len(args):
            outdir = args[i + 1]; i += 2; continue
        if a == '--indir' and i + 1 < len(args):
            indir = args[i + 1]; i += 2; continue
        if a == '--force':
            force = True; i += 1; continue
        if a.startswith('--'):
            print('[错误] 未知参数:', a); sys.exit(2)
        if src is None:
            src = a; i += 1; continue
        i += 1
    if not src:
        # 默认从 --indir（缺省为现役目录）按优先级找新系统导出表，找不到再退回脚本同目录旧习惯
        for d in (indir, HERE):
            for n in SRC_NAMES:
                cand = os.path.join(d, n)
                if os.path.exists(cand):
                    src = cand
                    break
            if src:
                break
        if not src:
            sys.exit('[错误] 未找到新系统导出表。请放到 %s\\库存-每日-新.xlsx，或显式传路径。' % ERP_DIR)
    return src, outdir, force


def main():
    src, outdir, force = parse_args()
    if not os.path.exists(src):
        sys.exit('[错误] 找不到新系统数据源: %s' % src)
    if not os.path.exists(MAP_TABLE):
        sys.exit('[错误] 找不到四维映射表: %s' % MAP_TABLE)
    if not os.path.exists(ERP_SRC):
        sys.exit('[错误] 找不到现役匹配表来源: %s' % ERP_SRC)
    os.makedirs(outdir, exist_ok=True)
    out_path = os.path.join(outdir, OUT_NAME)
    if os.path.exists(out_path) and not force:
        sys.exit('[错误] 目标已存在: %s\n如需覆盖请加 --force' % out_path)

    print('=' * 64)
    print('ITO 库存看板 · 一键适配新数据源')
    print('=' * 64)
    print('输入 :', src)
    print('输出 :', out_path)
    print()

    # --- 1. 读新表 ---
    wb = openpyxl.load_workbook(src, data_only=True)
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
    h = rows[0]
    ix = {v: i for i, v in enumerate(h) if v}
    missing = [(k, v) for k, v in FIELD_MAP.items() if v not in ix]
    if missing:
        sys.exit('[错误] 新表缺少以下映射列，请确认导出模板是否一致:\n  %s' % missing)
    print('[1/4] 字段映射列校验通过（18/18）')

    # --- 2. 读四维映射表 ---
    mw = openpyxl.load_workbook(MAP_TABLE, data_only=True)['四维映射对照表']
    four = {}
    for r in range(2, mw.max_row + 1):
        key = mw.cell(r, 1).value
        if key is None or blank(key):
            continue
        four[str(key).strip()] = {
            '系列': mw.cell(r, FOUR_COL['系列']).value,
            '分类': mw.cell(r, FOUR_COL['分类']).value,
            '颜色': mw.cell(r, FOUR_COL['颜色']).value,
            '尺寸': mw.cell(r, FOUR_COL['尺寸']).value,
        }
    print('[2/4] 四维映射表载入 %d 个商家编码' % len(four))

    # --- 3. 生成数据源 sheet ---
    out = openpyxl.Workbook()
    dws = out.active
    dws.title = 'ERP库存数据源'
    out_cols = list(FIELD_MAP.keys())
    dws.append(out_cols)
    kept = 0
    fill = {'颜色': 0, '尺寸': 0, '系列': 0}
    skipped = {'非正品仓': 0, '非ITO': 0, '测试数据': 0, '非在售分类': 0, '空编码': 0}

    for r in rows[1:]:
        if not r or blank(r[ix['货品编码']]):
            skipped['空编码'] += 1; continue
        if is_test(r[ix['货品名称']], r[ix['货品编码']]):
            skipped['测试数据'] += 1; continue
        wh = str(r[ix['仓库']]) if '仓库' in ix else ''
        if '正品仓' not in wh:
            skipped['非正品仓'] += 1; continue
        if str(r[ix['品牌']]).strip() != 'ITO':
            skipped['非ITO'] += 1; continue
        cat = str(r[ix['货品分类']]).strip() if not blank(r[ix['货品分类']]) else ''
        if cat not in ON_SALE:
            skipped['非在售分类'] += 1; continue

        row = []
        for c in out_cols:
            v = r[ix[FIELD_MAP[c]]]
            row.append(num(v) if c in NUM_FIELDS else (v if not blank(v) else ''))
        # 四维回填：颜色/尺寸
        code = str(r[ix['商家编码']]).strip()
        fv = four.get(code)
        if fv:
            for dim, col_name in (('颜色', '颜色'), ('尺寸', '尺寸')):
                val = fv[dim]
                if val and str(val).strip() not in ('默认规格', '无', '-', '/', '待定', '标准'):
                    pos = out_cols.index(col_name)
                    row[pos] = val
                    fill[dim] += 1
            if fv['系列']:
                fill['系列'] += 1
        dws.append(row)
        kept += 1
    print('[3/4] 数据行 %d（跳过: %s）' % (kept, skipped))
    print('       四维回填: 颜色 %d / 尺寸 %d / 系列 %d' % (fill['颜色'], fill['尺寸'], fill['系列']))

    # --- 4. 复制匹配表 ---
    erb = openpyxl.load_workbook(ERP_SRC, data_only=True)
    mrows = list(erb['匹配表（勿删）'].iter_rows(values_only=True))
    nws = out.create_sheet('匹配表（勿删）')
    for rr in mrows:
        nws.append(rr)
    print('[4/4] 匹配表复制 %d 行' % len(mrows))
    # 颜色护栏（2026-12-17）：匹配表复制自现役旧表，其中 TRUNK 2605 系颜色整列错位
    # （烟白被标炭黑、炭黑被标棕褐）。复用 build_inventory 同一判定，按货品名称纠正后写入新表，
    # 避免「旧表错色 → 适配复制 → 看板按颜色查不到 SKU」每天复发。
    try:
        from build_inventory import build_color_vocab, reconcile_color
        _vocab = build_color_vocab(r[9] for r in mrows[1:] if len(r) > 9)
        _fixed = 0
        for ri in range(2, nws.max_row + 1):
            _nm = nws.cell(ri, 16).value or ''
            _c = nws.cell(ri, 10).value or ''
            _new, _note = reconcile_color(str(_nm), str(_c), _vocab)
            if _note:
                nws.cell(ri, 10).value = _new
                if nws.cell(ri, 18).value is not None:
                    nws.cell(ri, 18).value = _new
                _fixed += 1
                print('[warn] 颜色护栏 · 第%d行 %s：%s' % (ri, nws.cell(ri, 6).value, _note))
        if _fixed:
            print('       匹配表颜色已纠正 %d 行（以货品名称为准）' % _fixed)
    except Exception as e:
        print('[warn] 匹配表颜色护栏跳过:', e)

    out.save(out_path)
    print()
    print('[完成] 已生成:', out_path)
    print('        可直接运行：python build_inventory.py  或双击「每日刷新.bat」')


if __name__ == '__main__':
    main()
