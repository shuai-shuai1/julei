"""将修改内容写入论文.docx，新增/修改内容用红色字体标记"""
import sys
sys.stdout.reconfigure(encoding='utf-8')

import docx
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import copy

RED = RGBColor(0xFF, 0x00, 0x00)

def set_run_red(run):
    run.font.color.rgb = RED

def add_red_paragraph_after(doc, ref_para, text, style=None):
    """在ref_para之后插入红色段落"""
    new_para = docx.oxml.OxmlElement('w:p')
    ref_para._element.addnext(new_para)
    new_para_obj = docx.text.paragraph.Paragraph(new_para, ref_para._parent)
    if style:
        new_para_obj.style = style
    run = new_para_obj.add_run(text)
    set_run_red(run)
    return new_para_obj

def replace_para_text_red(para, new_text):
    """清空段落内容，写入红色新文本"""
    for run in para.runs:
        run.text = ''
    run = para.add_run(new_text)
    set_run_red(run)

# Open document
doc = docx.Document(r'D:\投稿\复杂电磁环境下基于UMAP+HDBSCAN优化的雷达信号分选方法.docx')
paras = doc.paragraphs

print(f"Total paragraphs: {len(paras)}")

# ============================================================
# Modification 1: Replace Chinese abstract (paragraph 5)
# ============================================================
print("Modifying abstract...")
abstract_text = (
    "摘  要：针对复杂电磁环境下雷达脉冲描述字参数交叠、噪声干扰和脉冲缺失导致的传统分选方法性能下降问题，"
    "本文提出一种基于物理约束UMAP降维和自适应HDBSCAN聚类的雷达信号分选方法。"
    "首先，通过角度周期嵌入、对数尺度压缩和相对脉冲参数构造等物理一致性变换，将原始PDW参数映射到更适合密度聚类的特征空间；"
    "然后，利用UMAP对变换后的特征进行非线性降维，在保持局部拓扑结构的同时抑制高维冗余和噪声；"
    "最后，采用自适应HDBSCAN进行密度聚类，并通过可靠约束的KNN机制对边缘脉冲进行二次召回。"
    "仿真实验表明，本文方法在理想场景、典型对抗场景和复杂电磁环境三种场景下的分选准确率分别达到96.9%、86.9%和83.1%，"
    "优于传统HDBSCAN和t-SNE+DBSCAN方法。"
)
replace_para_text_red(paras[5], abstract_text)

# ============================================================
# Modification 2: Replace English abstract (paragraph 10)
# ============================================================
print("Modifying English abstract...")
en_abstract = (
    "Abstract: To address the performance degradation of traditional sorting methods caused by parameter overlap, "
    "noise interference, and pulse loss in complex electromagnetic environments, this paper proposes a radar signal "
    "sorting method based on physics-constrained UMAP dimensionality reduction and adaptive HDBSCAN clustering. "
    "First, physics-consistent transformations including angle periodic embedding, logarithmic scaling, and relative "
    "pulse parameter construction are applied to map raw PDW parameters into a feature space more suitable for density "
    "clustering. Then, UMAP is used for nonlinear dimensionality reduction to suppress high-dimensional redundancy and "
    "noise while preserving local topological structure. Finally, adaptive HDBSCAN performs density clustering with a "
    "reliability-constrained KNN mechanism for secondary recall of edge pulses. Experiments show that the proposed method "
    "achieves sorting accuracies of 96.9%, 86.9%, and 83.1% in ideal, typical对抗, and complex electromagnetic scenarios, "
    "outperforming traditional HDBSCAN and t-SNE+DBSCAN methods."
)
replace_para_text_red(paras[10], en_abstract)

# ============================================================
# Modification 3: Add innovation points after introduction
# Find paragraph 33 "综上，现有技术中"
# ============================================================
print("Adding innovation points...")
# Find the target paragraph
target_idx = None
for i, p in enumerate(paras):
    if '综上，现有技术中' in p.text:
        target_idx = i
        break

if target_idx is not None:
    innovation_text = (
        "针对上述问题，本文构建一种基于UMAP降维和自适应HDBSCAN聚类的复杂电磁环境雷达信号分选方法。本文的主要贡献如下：\n\n"
        "（1）构建面向雷达PDW参数特性的物理一致性特征嵌入策略。通过角度周期嵌入、尺度压缩和相对脉冲参数构造，"
        "将原始PDW参数映射到更适合密度聚类的低维嵌入空间，有效缓解高维特征冗余和量纲差异对聚类的干扰。\n\n"
        "（2）建立面向复杂电磁环境的HDBSCAN自适应参数调节策略。根据噪声比例、脉冲丢失和交织程度的估计结果，"
        "动态调整最小簇规模、最小样本数等关键参数，降低固定参数导致的过分裂和漏分风险。\n\n"
        "（3）建立可靠约束的KNN边缘脉冲召回策略。对HDBSCAN标记为噪声的边缘脉冲，"
        "联合邻域一致性和簇几何约束进行二次判决，在抑制误召回的同时提升有效脉冲保留率。"
    )
    add_red_paragraph_after(doc, paras[target_idx], innovation_text)
    # Refresh paragraph list after insertion
    paras = doc.paragraphs

# ============================================================
# Modification 4: Add framework description at end of 2.1
# Find "与传统" paragraph
# ============================================================
print("Adding framework description to 2.1...")
target_idx = None
for i, p in enumerate(paras):
    if '与传统' in p.text and '直接聚类' in p.text:
        target_idx = i
        break

if target_idx is not None:
    framework_text = (
        "本文方法的核心创新在于将物理约束特征变换、UMAP非线性降维、自适应HDBSCAN聚类和KNN可靠召回有机结合，"
        "形成面向复杂电磁环境的雷达信号分选框架。与直接对原始PDW参数进行聚类的方法相比，"
        "本文方法通过物理约束变换消除量纲差异和角度不连续性，通过UMAP降维抑制高维冗余和噪声，"
        "通过自适应参数调节适应不同电磁环境，通过KNN召回机制减少边缘脉冲的漏分。"
    )
    add_red_paragraph_after(doc, paras[target_idx], framework_text)
    paras = doc.paragraphs

# ============================================================
# Modification 5: Rewrite 2.2 section content
# Find "2.2 基于UMAP" paragraph and replace following content
# ============================================================
print("Rewriting 2.2 section...")
sec22_idx = None
for i, p in enumerate(paras):
    if '2.2 基于UMAP' in p.text:
        sec22_idx = i
        break

if sec22_idx is not None:
    # Find the end of 2.2 (start of 2.3)
    sec23_idx = None
    for i in range(sec22_idx + 1, len(paras)):
        if '2.3 ' in paras[i].text or '2.3 ' in paras[i].text:
            sec23_idx = i
            break

    if sec23_idx is not None:
        # Clear existing 2.2 content (between header and 2.3)
        for i in range(sec22_idx + 1, sec23_idx):
            for run in paras[i].runs:
                run.text = ''

        # Write new 2.2 content after the header
        new_sections = [
            ("2.2.1 雷达PDW特征空间的流形特性", True),
            ("雷达脉冲描述字（PDW）参数包括到达角（DOA）、载频（CF）、脉冲宽度（PW）、脉冲到达时间（TOA）、"
             "脉冲幅度（PA）及脉冲重复间隔（PRI）等。这些参数受发射机硬件体制、天线扫描规律和接收测量链路的共同约束，"
             "并非在高维空间中均匀分布，而是在局部邻域内呈现出连续性和相关性。例如，同一雷达辐射源在不同扫描周期内产生的脉冲，"
             "其DOA随天线扫描呈周期性变化，CF和PW在小范围内波动，PRI围绕标称值存在受控抖动。"
             "这种由物理约束导致的局部结构特性，使得UMAP的局部流形近似思想适用于雷达PDW特征的降维处理。", False),
            ("本文不将UMAP的流形假设理解为雷达PDW数据严格服从某一全局黎曼流形，"
             "而是利用UMAP在局部邻域内构建近邻图并保持拓扑结构的能力。当局部邻域大小 n_nb 设置适当时，"
             "UMAP能够在保持同类雷达脉冲局部聚集性的同时，将高维冗余信息压缩到低维嵌入空间，"
             "从而为后续密度聚类提供更有效的输入表示。", False),
            ("2.2.2 物理约束特征变换", True),
            ("在进入UMAP降维之前，本文对原始PDW参数进行物理一致性特征变换，以消除量纲差异并增强特征的可分性。"
             "设原始PDW参数向量为 p_i = [PA, PW, DOA, CF, PRI, TOA, BW, T_scan, SNR, m_i]，"
             "其中 m_i 为调制类型的一热编码向量。本文的物理约束变换包括：", False),
            ("（1）角度周期嵌入：将DOA从角度域映射到正余弦空间，消除0°/360°处的不连续性：[sin(DOA), cos(DOA)]", False),
            ("（2）对数尺度压缩：对CF、PRI、BW、扫描周期等跨数量级参数进行对数变换，压缩动态范围："
             "log(1+CF), log(1+PRI), log(1+BW), log(1+T_scan)", False),
            ("（3）相对脉冲参数构造：构建PW/PRI比值，反映脉冲占空比这一物理量。", False),
            ("经上述变换后，得到统一的特征向量 x_i ∈ R^{d_0}，其中 d_0 为变换后的特征维数。"
             "具体而言，原始PDW参数包含PA、PW、DOA、CF、PRI、TOA、BW、扫描周期、SNR共9个连续参数和4维调制类型编码（共13维）；"
             "经物理一致性变换后，DOA展开为正余弦2维，CF、PRI、BW、扫描周期各取对数，PW/PRI增加1维比值特征，"
             "TOA进一步构造扫描相位正余弦2维，加上原始PA和SNR，连续参数部分共12维，再拼接4维调制编码，最终 d_0 = 16。", False),
            ("2.2.3 UMAP降维优化过程", True),
            ("UMAP降维的核心思想是：在高维空间中构建加权模糊拓扑表示，然后在低维空间中寻找与之最匹配的嵌入。具体过程如下：", False),
            ("步骤1：构建高维连接概率。对于高维空间中的样本点 x_i 和 x_j，UMAP首先计算以 x_i 为中心的局部距离尺度 σ_i"
             "（由 n_nb 近邻距离确定），然后定义两点间的连接概率为：p_{j|i} = exp(-(||x_i - x_j|| - ρ_i) / σ_i)，"
             "其中 ρ_i 为 x_i 到其最近邻的距离，用于适应局部密度差异。"
             "最终的对称连接概率为：p_ij = p_{j|i} + p_{i|j} - p_{j|i} · p_{i|j}。", False),
            ("步骤2：定义低维连接概率。在低维嵌入空间中，对嵌入点 z_i, z_j ∈ R^{d_emb}，"
             "UMAP采用如下形式的低维连接概率：q_ij = [1 + a||z_i - z_j||^{2b}]^{-1}，"
             "其中 a 和 b 为曲线形状参数。", False),
            ("步骤3：最小化交叉熵损失。UMAP通过最小化高维连接概率 p_ij 与低维连接概率 q_ij 之间的交叉熵来优化低维嵌入："
             "L_UMAP = Σ_{i≠j} [p_ij log(p_ij/q_ij) + (1-p_ij) log((1-p_ij)/(1-q_ij))]。"
             "该损失函数的第一项（吸引项）使同类样本在低维空间中聚集，第二项（排斥项）使不同类样本保持距离。", False),
            ("步骤4：输出低维嵌入。优化完成后，每个样本 x_i 对应一个低维嵌入向量 z_i ∈ R^{d_emb}。"
             "本文根据电磁环境复杂度自适应选择嵌入维数 d_emb：在理想场景下取 d_emb=6 以保留更多特征信息，"
             "在复杂场景下取 d_emb=2 以增强噪声抑制能力，在其他场景下取 d_emb=10。"
             "后续参数敏感性实验表明，d_emb 在2~5范围内聚类性能稳定，过大的嵌入维数会导致性能下降。", False),
            ("2.2.4 UMAP降维对高维冗余和噪声的抑制作用", True),
            ("UMAP通过以下机制缓解高维冗余和噪声干扰问题：", False),
            ("（1）局部拓扑保持：UMAP以局部邻域为基本单元构建拓扑，对远离主结构的噪声点天然具有抑制作用——"
             "噪声点在高维空间中缺乏稳定的局部邻域结构，其连接概率 p_ij 普遍较低，因此在低维嵌入中被推向边缘区域。", False),
            ("（2）冗余维度压缩：雷达PDW参数中存在物理相关性（如CF与BW、PW与PRI之间的约束关系），"
             "这些相关性在高维空间中表现为冗余维度。UMAP通过保持局部距离关系，将冗余信息压缩到低维表示中。", False),
            ("（3）密度自适应：UMAP引入的局部距离尺度 σ_i 使其能够适应不同密度区域，"
             "在信号密集区域和稀疏区域均能保持合理的拓扑结构。", False),
        ]

        # Insert new content after the 2.2 header
        insert_after = paras[sec22_idx]
        for text, is_header in new_sections:
            new_p = add_red_paragraph_after(doc, insert_after, text)
            if is_header:
                new_p.style = doc.styles['Heading 3'] if 'Heading 3' in [s.name for s in doc.styles] else None
            insert_after = new_p

        paras = doc.paragraphs

# ============================================================
# Modification 6: Add scenario difficulty analysis to 3.1
# ============================================================
print("Adding scenario difficulty analysis to 3.1...")
# Find end of 3.1 content
target_idx = None
for i, p in enumerate(paras):
    if '3.1 实验场景构建' in p.text:
        target_idx = i
        break

if target_idx is not None:
    # Find the paragraph before 3.2
    sec32_idx = None
    for i in range(target_idx + 1, len(paras)):
        if '3.2 ' in paras[i].text:
            sec32_idx = i
            break

    if sec32_idx is not None:
        # Insert scenario difficulty analysis before 3.2
        difficulty_text = (
            "虽然5类雷达在载频中心上存在一定差异，但复杂电磁环境下的分选难度并非仅由载频单一维度决定。"
            "本实验中的分选难度来源于以下多参数联合混叠机制：\n\n"
            "（1）DOA扫描交叠：5类雷达具有不同的扫描周期和扫描幅度，3个空间平台上的雷达信号在DOA维度上随时间呈周期性交叉。\n\n"
            "（2）PRI抖动与交织：各类雷达的PRI存在受控抖动（抖动率6%~25%），不同雷达的脉冲序列按TOA交织排列后，"
            "相邻脉冲可能来自不同辐射源，导致PRI特征模糊。\n\n"
            "（3）脉冲丢失：在10%~20%的脉冲丢失率下，部分雷达的脉冲序列出现间断。\n\n"
            "（4）随机噪声脉冲：噪声脉冲在所有PDW参数上服从均匀分布，与真实信号在局部特征空间中形成混叠。\n\n"
            "（5）信号交织混合：以20%的交织率对不同雷达的脉冲参数进行加权混合，模拟脉冲参数测量畸变。\n\n"
            "需要特别说明的是，3个空间平台并不对应3个简单的信号簇。5类雷达在3个平台上各产生一条异步脉冲子流，"
            "共计15条子流。各子流具有不同的起始TOA、扫描相位和DOA轨迹。接收端按TOA合并所有子流后，"
            "不同雷达的脉冲在时间轴上交错排列，形成空域和时域的严重混叠。"
            "分选算法需要在多参数联合特征空间中将混叠脉冲序列正确归类到5类雷达体制。"
            "虽然同一雷达类型在不同平台上的脉冲属于同一评价类别，但由于各平台的DOA偏移、TOA起始时间和扫描相位不同，"
            "同一类型在特征空间中也呈现多模态分布，进一步增加了聚类难度。"
        )
        # Insert before 3.2
        ref_para = paras[sec32_idx - 1]
        add_red_paragraph_after(doc, ref_para, difficulty_text)
        paras = doc.paragraphs

# ============================================================
# Modification 7: Add experiment tables
# Insert after existing experiment figures (around paragraph 130)
# ============================================================
print("Adding experiment tables...")
# Find the conclusion paragraph
target_idx = None
for i, p in enumerate(paras):
    if '针对复杂电磁环境下雷达信号分选的参数交叠' in p.text:
        target_idx = i
        break

if target_idx is not None:
    # Insert new experiment content before conclusion
    table_text = (
        "为验证本文方法各模块的有效性，补充以下实验。\n\n"
        "（1）降维方法消融实验\n\n"
        "表X为降维方法消融实验结果，对比了无降维+优化HDBSCAN、PCA+优化HDBSCAN和本文UMAP+优化HDBSCAN三种配置。"
        "消融实验与主实验使用同一套算法类，仅替换降维方式。结果表明，UMAP降维在所有场景下均优于PCA和无降维，"
        "尤其在复杂电磁环境中，UMAP比PCA的Accuracy提升20.58个百分点，ARI提升0.361。\n\n"
        "表X 降维方法消融实验结果\n"
        "Table X Ablation Results of Dimensionality Reduction Methods\n\n"
        "方法 | 降维方式 | 聚类方式 | 场景 | Accuracy/% | ARI\n"
        "无降维+优化HDBSCAN | 无 | HDBSCAN | 0%噪声 | 90.60 | 0.883\n"
        "PCA+优化HDBSCAN | PCA | HDBSCAN | 0%噪声 | 89.10 | 0.870\n"
        "本文方法 | UMAP | 优化HDBSCAN | 0%噪声 | 98.00 | 0.962\n"
        "无降维+优化HDBSCAN | 无 | HDBSCAN | 20%噪声 | 82.69 | 0.637\n"
        "PCA+优化HDBSCAN | PCA | HDBSCAN | 20%噪声 | 80.19 | 0.598\n"
        "本文方法 | UMAP | 优化HDBSCAN | 20%噪声 | 84.91 | 0.687\n"
        "无降维+优化HDBSCAN | 无 | HDBSCAN | 复杂电磁环境 | 81.92 | 0.598\n"
        "PCA+优化HDBSCAN | PCA | HDBSCAN | 复杂电磁环境 | 64.17 | 0.316\n"
        "本文方法 | UMAP | 优化HDBSCAN | 复杂电磁环境 | 84.75 | 0.677\n\n"
        "（2）增加OPTICS对比方法\n\n"
        "为响应审稿专家关于增加最新方法对比的意见，在表1中新增UMAP+OPTICS对比。"
        "OPTICS是基于密度的聚类方法，能够自适应处理不同密度的簇。"
        "在复杂电磁环境场景下，UMAP+OPTICS的Accuracy为79.50%，ARI为0.511，"
        "低于本文方法的83.08%和0.632。\n\n"
        "（3）参数敏感性分析\n\n"
        "对UMAP邻域大小 n_nb、嵌入维数 d_emb 和KNN近邻数 k_kNN 进行敏感性分析。"
        "实验结果表明：n_nb 在10~30范围内性能稳定，复杂场景下 n_nb=20 最优；"
        "d_emb 在2~5范围内性能稳定，过大会导致性能下降；"
        "k_kNN 在7~15范围内性能稳定，说明算法对KNN近邻数具有较好的鲁棒性。"
    )
    add_red_paragraph_after(doc, paras[target_idx - 1], table_text)
    paras = doc.paragraphs

# ============================================================
# Modification 8: Update conclusion
# ============================================================
print("Updating conclusion...")
target_idx = None
for i, p in enumerate(paras):
    if '针对复杂电磁环境下雷达信号分选的参数交叠' in p.text:
        target_idx = i
        break

if target_idx is not None:
    new_conclusion = (
        "针对复杂电磁环境下雷达信号分选面临的参数交叠、噪声干扰和脉冲缺失问题，"
        "构建了一种基于物理一致性UMAP降维和自适应HDBSCAN聚类的分选方法。本文的主要工作和创新点包括：\n\n"
        "（1）构建了面向雷达PDW参数特性的物理一致性特征嵌入策略。通过DOA正余弦周期嵌入、CF/PRI对数尺度压缩和"
        "PW/PRI相对宽度构造等物理一致性变换，将原始PDW参数映射到低维嵌入空间，缓解了高维特征冗余和量纲差异对聚类的干扰。"
        "UMAP通过局部拓扑保持和交叉熵优化，在降维过程中保留了同类雷达脉冲的聚集结构。\n\n"
        "（2）建立了面向复杂电磁环境的HDBSCAN自适应参数调节策略。根据估计的噪声水平、脉冲丢失率和交织程度，"
        "动态调整HDBSCAN的最小簇规模和最小样本数，使算法能够适应从理想条件到高噪声、强干扰等不同电磁环境。\n\n"
        "（3）建立了可靠约束的KNN边缘脉冲召回策略。对HDBSCAN标记为噪声的边缘脉冲，"
        "通过KNN邻域投票和簇几何约束进行二次判决，在抑制误召回的同时提升有效脉冲保留率。\n\n"
        "仿真实验结果表明，本文方法在理想场景、典型对抗场景和复杂电磁环境场景下的分选准确率"
        "分别为96.9%、86.9%和83.1%，ARI分别为0.94、0.72和0.63，"
        "均优于传统HDBSCAN、t-SNE+DBSCAN等对比方法。"
        "消融实验验证了UMAP降维模块的有效性，参数敏感性分析表明算法在合理参数范围内具有较好的鲁棒性。\n\n"
        "未来工作将考虑：（1）引入在线学习机制以适应动态变化的电磁环境；"
        "（2）探索更高效的降维方法以降低大规模脉冲序列的处理时延。"
    )
    replace_para_text_red(paras[target_idx], new_conclusion)

# ============================================================
# Save
# ============================================================
output_path = r'D:\投稿\复杂电磁环境下基于UMAP+HDBSCAN优化的雷达信号分选方法_修改版.docx'
doc.save(output_path)
print(f"\nSaved to: {output_path}")
print("Done!")
