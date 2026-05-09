"""针对最小返修版的定向修补脚本——只修用户指出的硬伤，不做任何扩展"""
import sys
sys.stdout.reconfigure(encoding='utf-8')

import docx
from docx.shared import Pt, RGBColor
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import copy

RED = RGBColor(0xFF, 0x00, 0x00)

def clear_para(para):
    """清空段落所有内容（文本+方程）"""
    for child in list(para._element):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag != 'pPr':  # 保留段落格式
            para._element.remove(child)

def replace_para(para, text, mark_red=True):
    """清空段落后写入新文本"""
    clear_para(para)
    run = para.add_run(text)
    if mark_red:
        run.font.color.rgb = RED
    return run

def find_para(paras, fragment, start=0):
    for i in range(start, len(paras)):
        if fragment in paras[i].text:
            return i
    return None

# ============================================================
print("Loading 最小返修版.docx ...")
doc = docx.Document(r'D:\投稿\复杂电磁环境下基于UMAP+HDBSCAN优化的雷达信号分选方法_最小返修版.docx')
paras = doc.paragraphs

# ============================================================
# 修正1：删除1.1节误插的公式(1)(2)——段落21和23
# ============================================================
print("[1] 删除1.1节误插公式...")
p21 = paras[21]
if 'p_{j|i}' in p21.text or 'exp' in p21.text:
    clear_para(p21)
    # 恢复原始内容：（1）信号参数交叠严重
    replace_para(p21, "（1）信号参数交叠严重", mark_red=False)
    print("  段落21已恢复")

p23 = paras[23]
if 'p_ij' in p23.text or 'p_{i|j}' in p23.text:
    clear_para(p23)
    # 恢复原始内容
    replace_para(p23,
        "不同体制雷达（常规脉冲雷达、脉冲多普勒雷达、相控阵雷达等）的脉冲描述字参数分布区间高度重叠。"
        "例如，相控阵雷达的宽脉冲与常规雷达的窄脉冲的脉冲宽度范围交叉，"
        "导致特征空间中不同辐射源信号簇边界模糊，难以精准区分。",
        mark_red=False)
    print("  段落23已恢复")

paras = doc.paragraphs

# ============================================================
# 修正2：修复表2（消融表）——改为三行版本
# 找到Table 2（第3张表，索引2）
# ============================================================
print("[2] 修复表2消融表...")
if len(doc.tables) >= 3:
    tbl2 = doc.tables[2]

    # 删除所有行
    for _ in range(len(tbl2.rows)):
        tbl2._tbl.remove(tbl2.rows[-1]._tr)

    # 重新添加表头和三行数据
    headers = ['方法', '输入表示', '聚类流程', 'Accuracy/%', 'ARI']
    data = [
        ['HDBSCAN', '原始特征', '基础HDBSCAN', '55.08', '0.463 3'],
        ['PCA+优化HDBSCAN', 'PCA低维表示', '优化HDBSCAN', '64.17', '0.315 8'],
        ['UMAP+优化HDBSCAN', 'UMAP低维嵌入', '优化HDBSCAN', '83.08', '0.632 1'],
    ]

    for r_idx, row_data in enumerate([headers] + data):
        tr = parse_xml(f'<w:tr {nsdecls("w")}></w:tr>')
        tbl2._tbl.append(tr)
        for c_idx, cell_text in enumerate(row_data):
            tc = parse_xml(
                f'<w:tc {nsdecls("w")}>'
                f'<w:tcPr><w:tcW w:w="{1800}" w:type="dxa"/></w:tcPr>'
                f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
                f'<w:r><w:rPr>'
                f'{"<w:b/>" if r_idx == 0 else ""}'
                f'<w:sz w:val="20"/></w:rPr>'
                f'<w:t xml:space="preserve">{cell_text}</w:t></w:r></w:p></w:tc>'
            )
            tr.append(tc)

    print("  表2已改为三行版本")

# ============================================================
# 修正3：删除旧消融表（Table 3）
# ============================================================
print("[3] 删除旧消融表...")
if len(doc.tables) >= 4:
    old_tbl = doc.tables[3]
    # 检查是否是旧消融表
    first_cell = old_tbl.rows[0].cells[0].text.strip()
    if '对比模型' in first_cell:
        old_tbl._tbl.getparent().remove(old_tbl._tbl)
        print("  旧消融表已删除")
    else:
        print(f"  跳过：Table 3 first cell = '{first_cell}'")

# ============================================================
# 修正4：从表4中删除UMAP+OPTICS行
# ============================================================
print("[4] 删除表4中UMAP+OPTICS行...")
# 重新定位表4（删除旧表后索引可能变化）
target_tbl = None
for tbl in doc.tables:
    for row in tbl.rows:
        for cell in row.cells:
            if 'UMAP+OPTICS' in cell.text:
                target_tbl = tbl
                break

if target_tbl:
    # 找到包含UMAP+OPTICS的行并删除
    rows_to_delete = []
    for row in target_tbl.rows:
        for cell in row.cells:
            if 'UMAP+OPTICS' in cell.text:
                rows_to_delete.append(row)
                break

    for row in rows_to_delete:
        target_tbl._tbl.remove(row._tr)
    print(f"  已删除 {len(rows_to_delete)} 行UMAP+OPTICS")
else:
    print("  未找到UMAP+OPTICS行")

# ============================================================
# 修正5：删除表4相关UMAP+OPTICS表注
# ============================================================
print("[5] 删除UMAP+OPTICS表注...")
for i, p in enumerate(paras):
    if 'UMAP+OPTICS数据来自补充实验' in p.text:
        clear_para(p)
        print(f"  段落{i}已清空")

paras = doc.paragraphs

# ============================================================
# 修正6：修正2.3.2高风险表述——段落74
# ============================================================
print("[6] 修正2.3.2高风险表述...")
idx74 = find_para(paras, '预设的期望雷达数量')
if idx74:
    replace_para(paras[idx74],
        "式中，S 为参数寻优的目标函数，C 为当前参数组合下的聚类结果集合，n_c 为聚类生成的簇数量，"
        "V 为基于密度的聚类有效性指标，用于量化簇内的紧致性与簇间的分离度，"
        "λ_n、λ_s 为权重系数。目标函数中包含簇数退化约束项，用于抑制全噪声、单簇或过度碎裂等退化聚类结果，"
        "不使用真实类别标签参与调参。",
        mark_red=True)
    print(f"  段落{idx74}已修正")

paras = doc.paragraphs

# ============================================================
# 修正7：修正2.3.4 LOF——段落88
# ============================================================
print("[7] 修正2.3.4 LOF表述...")
idx88 = find_para(paras, '基于局部异常因子（LOF）剔除背景噪声')
if idx88:
    replace_para(paras[idx88],
        "步骤1 降维后输入准备。将UMAP生成的低维嵌入特征作为优化HDBSCAN的输入，并进行必要的尺度归一化和异常点标记；",
        mark_red=True)
    print(f"  段落{idx88}已修正")

paras = doc.paragraphs

# ============================================================
# 修正8：删除结论中"参数敏感性分析表明"——段落174
# ============================================================
print("[8] 修正结论...")
idx174 = find_para(paras, '参数敏感性分析表明')
if idx174:
    old_text = paras[idx174].text
    # 删除"参数敏感性分析表明算法在合理参数范围内具有较好的鲁棒性。"
    new_text = old_text.replace(
        "参数敏感性分析表明算法在合理参数范围内具有较好的鲁棒性。",
        "关键参数设置说明表明，各对比实验采用统一参数口径。"
    )
    replace_para(paras[idx174], new_text, mark_red=True)
    print(f"  段落{idx174}已修正")
else:
    # 检查结论段落
    idx_conclusion = find_para(paras, '4结 论')
    if idx_conclusion:
        # 检查结论下一段
        for i in range(idx_conclusion, min(idx_conclusion + 3, len(paras))):
            if '参数敏感性' in paras[i].text:
                old_text = paras[i].text
                new_text = old_text.replace(
                    "参数敏感性分析表明算法在合理参数范围内具有较好的鲁棒性。",
                    "关键参数设置说明表明，各对比实验采用统一参数口径。"
                )
                replace_para(paras[i], new_text, mark_red=True)
                print(f"  段落{i}已修正")
                break

paras = doc.paragraphs

# ============================================================
# 修正9：修正3.3过强表述
# ============================================================
print("[9] 修正3.3过强表述...")
for i, p in enumerate(paras):
    t = p.text
    if '精准保留' in t:
        replace_para(p, t.replace('精准保留', '较好保持'), mark_red=True)
        print(f"  段落{i}: 精准保留→较好保持")
    elif '精准回收' in t:
        replace_para(p, t.replace('精准回收', '有效召回'), mark_red=True)
        print(f"  段落{i}: 精准回收→有效召回")
    elif '充分验证了其复杂环境适应性和鲁棒性' in t:
        replace_para(p, t.replace('充分验证了其复杂环境适应性和鲁棒性',
            '验证了在本文仿真复杂度范围内的适应性'), mark_red=True)
        print(f"  段落{i}: 弱化鲁棒性表述")

paras = doc.paragraphs

# ============================================================
# 修正10：修正3.3中OPTICS相关文字
# ============================================================
print("[10] 修正3.3 OPTICS文字...")
idx_optics = find_para(paras, '为进一步补充同类无监督密度聚类方法对比')
if idx_optics:
    # 删除OPTICS相关句子，恢复原3.3开头
    old_text = paras[idx_optics].text
    new_text = old_text.replace(
        "为进一步补充同类无监督密度聚类方法对比，本文增加UMAP+OPTICS方法。"
        "OPTICS同属密度聚类方法，能够处理不同密度簇结构，适合作为无监督分选场景下的补充对比。"
        "各场景下的对比结果如表4所示。",
        "各场景下的对比结果如表4所示。"
    )
    replace_para(paras[idx_optics], new_text, mark_red=True)
    print(f"  段落{idx_optics}已修正")

# ============================================================
# 修正11：更新表2的表题文字（确保与新内容匹配）
# ============================================================
print("[11] 检查表题...")
for i, p in enumerate(paras):
    t = p.text.strip()
    if '表3 消融实验结果' in t:
        # 确认表题正确
        print(f"  段落{i}: {t}")
    if '表4 多场景对比实验结果' in t:
        print(f"  段落{i}: {t}")

# ============================================================
# 保存
# ============================================================
output = r'D:\投稿\复杂电磁环境下基于UMAP+HDBSCAN优化的雷达信号分选方法_最小返修版.docx'
doc.save(output)
print(f"\n已保存: {output}")

# 验证
doc2 = docx.Document(output)
print(f"\n=== 验证 ===")
print(f"表格数量: {len(doc2.tables)}")
for i, tbl in enumerate(doc2.tables):
    first_row = [c.text.strip()[:15] for c in tbl.rows[0].cells]
    print(f"  Table {i}: {first_row}")
    # 检查是否有OPTICS、—、84.75、83.03
    for row in tbl.rows:
        for cell in row.cells:
            ct = cell.text.strip()
            if 'OPTICS' in ct or ct == '—' or '84.75' in ct or '83.03' in ct:
                print(f"    *** PROBLEM: '{ct}' ***")

# 检查1.1节是否还有公式
for i in range(18, 28):
    t = doc2.paragraphs[i].text.strip()
    if 'p_{j|i}' in t or 'p_ij' in t:
        print(f"  *** 段落{i}仍有公式: {t[:60]} ***")

# 检查结论
for i, p in enumerate(doc2.paragraphs):
    if '参数敏感性分析表明' in p.text:
        print(f"  *** 段落{i}仍有'参数敏感性分析表明' ***")

print("\n完成!")
