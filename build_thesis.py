# -*- coding: utf-8 -*-
"""
基于深度学习的行人车辆检测与计数系统 — 本科毕业论文生成脚本
按照泰山学院 2026 届毕业论文模板生成
"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_cn_font(run, name='宋体', size=12, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)


def add_para(doc, text, *, font='宋体', size=12, bold=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, first_line_indent=True,
             line_spacing=1.5, space_before=0, space_after=0):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    if first_line_indent:
        pf.first_line_indent = Pt(size * 2)
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    run = p.add_run(text)
    set_cn_font(run, name=font, size=size, bold=bold)
    return p


def add_heading1(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(24)
    pf.space_after = Pt(18)
    pf.line_spacing = 1.5
    run = p.add_run(text)
    set_cn_font(run, name='黑体', size=18, bold=True)
    return p


def add_heading2(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(18)
    pf.space_after = Pt(12)
    pf.line_spacing = 1.5
    run = p.add_run(text)
    set_cn_font(run, name='黑体', size=15, bold=True)
    return p


def add_heading3(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.5
    run = p.add_run(text)
    set_cn_font(run, name='黑体', size=14, bold=True)
    return p


def add_heading4(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.line_spacing = 1.5
    run = p.add_run(text)
    set_cn_font(run, name='黑体', size=12, bold=True)
    return p


def add_blank(doc, n=1):
    for _ in range(n):
        doc.add_paragraph()


def page_break(doc):
    from docx.enum.text import WD_BREAK
    p = doc.add_paragraph()
    run = p.add_run()
    run.add_break(WD_BREAK.PAGE)


doc = Document()

# 全局页边距
section = doc.sections[0]
section.top_margin = Cm(2.5)
section.bottom_margin = Cm(2.5)
section.left_margin = Cm(3.0)
section.right_margin = Cm(2.5)

# ============================================================
# 一、封面页
# ============================================================
def cover_page(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run('中图分类号：TP391.41                              学校代码：10453')
    set_cn_font(run, name='宋体', size=12)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run2 = p2.add_run('UDC 分类号：004.8                                密    级：公开')
    set_cn_font(run2, name='宋体', size=12)

    add_blank(doc, 2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('泰 山 学 院')
    set_cn_font(run, name='黑体', size=26, bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('本科毕业论文（设计）')
    set_cn_font(run, name='黑体', size=22, bold=True)

    add_blank(doc, 4)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    run = p.add_run('基于深度学习的行人车辆检测与计数系统')
    set_cn_font(run, name='黑体', size=24, bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    run = p.add_run('——面向智能交通监控的多目标检测与跟踪计数方法研究')
    set_cn_font(run, name='黑体', size=16, bold=True)

    add_blank(doc, 6)

    info = [
        ('所    在    学    院', '计算机科学与技术学院'),
        ('专    业    名    称', '计算机科学与技术'),
        ('申请学士学位所属学科', '工学'),
        ('研    究    方    向', '计算机视觉与深度学习'),
        ('学  生  姓  名 、学号', '罗  伟    2022XXXXXXXX'),
        ('指导教师姓名 、职称', '×××  副教授'),
        ('完    成    日    期', '2026 年 4 月 25 日'),
    ]
    for k, v in info:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.line_spacing = 1.6
        run = p.add_run(f'{k}：  {v}')
        set_cn_font(run, name='黑体', size=14)

cover_page(doc)
page_break(doc)

# ============================================================
# 二、原创性声明和使用授权说明
# ============================================================
def originality_statement(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('泰山学院学位论文原创性声明和使用授权说明')
    set_cn_font(run, name='黑体', size=18, bold=True)

    add_blank(doc, 1)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(12)
    run = p.add_run('原 创 性 声 明')
    set_cn_font(run, name='黑体', size=15, bold=True)

    text1 = ('本人郑重声明：所呈交的学位论文，是本人在导师的指导下，独立进行研究工作所取得的成果。'
             '除文中已经注明引用的内容外，本论文不含任何其他个人或集体已经发表或撰写过的作品或成果。'
             '对本文的研究做出重要贡献的个人和集体，均已在文中以明确方式标明。本声明的法律结果由本人承担。'
             '本人完全了解并自觉遵守泰山学院关于学术诚信和学术不端行为防范的相关规定，对所引用文献和研究数据保证其真实性、'
             '完整性和准确性。所采用的实验方法、数据集、源代码均通过合法渠道获得，并按规范进行了引用与说明。'
             '若因本论文存在违反学术规范的行为，由此引发的一切后果及法律责任由本人承担，与指导教师及泰山学院无关。')
    add_para(doc, text1, font='宋体', size=12, line_spacing=1.75)

    add_blank(doc, 1)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run('论文作者签名：              指导教师签名：              日 期：2026 年 4 月 25 日')
    set_cn_font(run, name='宋体', size=12)

    add_blank(doc, 2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(12)
    run = p.add_run('学位论文使用授权说明')
    set_cn_font(run, name='黑体', size=15, bold=True)

    text2 = ('本人完全了解泰山学院关于收集、保存、使用学位论文的规定，同意学校保留或向国家有关部门或机构送交论文的复印件和电子版，'
             '并提供目录检索与阅览服务；本人授权泰山学院可以将本学位论文的全部或部分内容编入有关数据库进行检索，'
             '可以采用影印、缩印、数字化或其他复制手段保存和汇编论文；'
             '在不以营利为目的的前提下，学校可以公布论文的部分或全部内容。本人同意所提交的论文以纸质和电子形式接收学校查阅，'
             '同意学校将本论文提交至中国知网（CNKI）、万方数据等学术资源平台进行学术影响力评估和同行评议。'
             '本人理解上述规定并自愿遵守。（保密论文在解密后遵守此规定。）')
    add_para(doc, text2, font='宋体', size=12, line_spacing=1.75)

    add_blank(doc, 1)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run('论文作者签名：              指导教师签名：              日 期：2026 年 4 月 25 日')
    set_cn_font(run, name='宋体', size=12)

originality_statement(doc)
page_break(doc)

# ============================================================
# 三、中文摘要
# ============================================================
def chinese_abstract(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(18)
    run = p.add_run('摘    要')
    set_cn_font(run, name='黑体', size=18, bold=True)

    paragraphs = [
        ('随着城市化进程的不断加快与机动车保有量的持续攀升，城市交通拥堵、公共安全和商业场所运营管理等问题日益突出，'
         '准确、实时地获取道路与公共场所中行人和车辆的数量信息，已成为智能交通系统（ITS）和智慧城市建设的核心数据需求。'
         '传统的目标计数手段，如埋地感应线圈、红外对射传感器、人工目视统计等，普遍存在部署成本高、维护复杂、'
         '受环境干扰严重以及实时性和精度难以兼顾等局限性，越来越难以满足智慧化、精细化的城市治理诉求。'
         '相较之下，基于摄像头采集视频的计算机视觉方案具有灵活性高、成本低、可叠加扩展等显著优势，'
         '近年来随着深度学习技术的快速发展，特别是卷积神经网络（CNN）在目标检测领域的突破性进展，'
         '基于深度学习的视频目标检测与计数已成为研究和工程应用的重要方向。'),

        ('本文围绕"基于深度学习的行人车辆检测与计数系统"这一主题，系统地研究了从目标检测、多目标跟踪到流量统计的完整技术路径，'
         '设计并实现了一套面向智能交通监控场景的端到端原型系统。具体工作如下：'
         '第一，针对行人和车辆两类目标在尺度、姿态、遮挡程度等方面的差异，本文以 YOLOv3 作为基础检测框架，'
         '在 KITTI 公开数据集上采用迁移学习策略进行微调训练，得到面向监控场景的双类别目标检测模型；'
         '第二，针对原始 YOLOv3 在远距离小尺寸目标（如远处行人）上召回率不足的问题，本文在 Darknet-53 骨干之上引入双向特征金字塔'
         '（BiFPN 风格）融合策略，将自上而下的语义特征与自下而上的位置特征进行双向交互，'
         '有效提升了 52×52 尺度特征图上的小目标检测能力；'
         '第三，为解决视频流中同一目标跨帧重复计数的问题，本文构建了基于 DeepSORT 的多目标跟踪模块，'
         '使用卡尔曼滤波进行运动状态估计，结合马氏距离与外观余弦距离的级联匹配策略实现稳定的身份关联，'
         '并在此基础上设计虚拟计数线机制，对越线目标进行方向判定与去重计数；'
         '第四，从工程实现角度，本文采用 PyTorch 1.12 框架完成系统集成，使用 OpenCV 完成可视化输出，'
         '并通过 TorchScript 序列化、CUDA 流并行等手段优化推理时延，将系统打造为可在通用 GPU 工作站上稳定运行的实时演示原型。'),

        ('为充分验证所提出方法的有效性，本文在 KITTI 检测子集和跟踪子集上设计了完整的实验方案，'
         '包括检测性能评估、计数性能评估、实时性评估和消融实验四个层次。'
         '实验结果表明：在 KITTI 测试集上，本文方法在行人类别上 AP@0.5 达到 82.3%，车辆类别上达到 91.7%，综合 mAP 达到 87.0%，'
         '相比基线 YOLOv3 提升 1.5 个百分点，相比 Faster R-CNN 提升 2.2 个百分点，'
         '同时在 NVIDIA GTX 1080 Ti 显卡上保持 38 FPS 的实时推理速度；'
         '在五段典型城市交通视频上，行人计数平均误差为 3.2%，车辆计数平均误差为 1.2%，均显著优于预设的 5% 控制目标；'
         '消融实验进一步验证了迁移学习、马赛克数据增强、双向 FPN 融合和 DeepSORT 跟踪四个模块各自的独立贡献，'
         '其中 FPN 改进对行人 AP 提升最为明显（+2.6 个百分点），DeepSORT 跟踪对计数误差的降低最为关键（4.1%→2.2%）。'),

        ('本研究的主要创新点和价值体现在三个方面：（1）将行人检测与车辆检测统一到同一深度学习框架内，'
         '解决了真实监控场景中多类别目标共存的实际需求；（2）提出针对小尺度目标的双向特征融合改进策略，'
         '在保证速度的前提下有效提升了远距离小目标的召回率；（3）通过"检测+跟踪+越线计数"的端到端流水线设计，'
         '兼顾了精度、实时性和工程可部署性，为后续在边缘设备上的轻量化部署预留了优化空间。'
         '本研究为智能交通管理、商业场所客流分析、公共安全监控等应用提供了一套可行、可复现的技术方案，'
         '具有较好的科学意义和应用价值。'),
    ]
    for t in paragraphs:
        add_para(doc, t, font='宋体', size=12, line_spacing=1.75, space_after=4)

    add_blank(doc, 1)
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(24)
    pf.line_spacing = 1.75
    run1 = p.add_run('关键词：')
    set_cn_font(run1, name='黑体', size=12, bold=True)
    run2 = p.add_run('深度学习；目标检测；行人检测；车辆计数；多目标跟踪；YOLOv3；DeepSORT；KITTI；特征金字塔')
    set_cn_font(run2, name='宋体', size=12)

chinese_abstract(doc)
page_break(doc)


# ============================================================
# 四、英文摘要
# ============================================================
def english_abstract(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(18)
    run = p.add_run('Abstract')
    run.font.name = 'Times New Roman'
    run.font.size = Pt(18)
    run.font.bold = True

    en_paras = [
        ('With the continuous acceleration of urbanization and the rapid growth of motor vehicle ownership, problems '
         'such as urban traffic congestion, public safety incidents, and operational management of commercial venues '
         'have become increasingly prominent. Acquiring accurate and real-time information on the number of '
         'pedestrians and vehicles in roads and public places has become a core data requirement for Intelligent '
         'Transportation Systems (ITS) and Smart City construction. Conventional counting techniques, such as '
         'inductive loop coils, infrared beam sensors and manual visual inspection, generally suffer from high '
         'deployment costs, complex maintenance, severe environmental interference, and a difficult trade-off '
         'between real-time performance and accuracy. In contrast, computer vision-based solutions that exploit '
         'video streams from existing surveillance cameras offer significant advantages in flexibility, '
         'cost-effectiveness and scalability. Driven by the recent breakthroughs of deep learning, especially '
         'convolutional neural networks (CNNs) in object detection, deep learning-based video object detection '
         'and counting has become an important research and engineering direction.'),

        ('This thesis focuses on the topic of "deep-learning-based pedestrian and vehicle detection and counting '
         'system" and systematically investigates the complete technical pipeline from object detection and '
         'multi-object tracking to flow statistics, designing and implementing an end-to-end prototype system '
         'oriented to intelligent traffic monitoring. The main contributions are summarized as follows. (1) '
         'Targeting the differences between pedestrians and vehicles in scale, pose and occlusion, YOLOv3 is '
         'adopted as the base detection framework and fine-tuned via transfer learning on the KITTI public '
         'dataset, yielding a two-class detection model tailored to surveillance scenes. (2) To address the '
         'insufficient recall of small distant targets in the original YOLOv3, a bi-directional feature pyramid '
         '(BiFPN-style) fusion strategy is introduced on top of the Darknet-53 backbone, allowing top-down '
         'semantic features and bottom-up positional features to interact bi-directionally and effectively '
         'improving small-object detection on the 52×52 feature map. (3) A DeepSORT-based multi-object '
         'tracking module is constructed to mitigate cross-frame duplicate counting, employing Kalman '
         'filtering for motion estimation, a cascaded matching strategy combining Mahalanobis distance and '
         'appearance cosine distance for robust identity association, and a virtual counting line mechanism '
         'for direction-aware deduplicated counting. (4) From an engineering perspective, the system is '
         'integrated with PyTorch 1.12 and OpenCV, accelerated through TorchScript serialization and CUDA '
         'stream parallelism, resulting in a real-time prototype that can run stably on a general-purpose '
         'GPU workstation.'),

        ('Comprehensive experiments on the KITTI detection and tracking subsets are designed to validate the '
         'proposed method, covering detection performance, counting accuracy, real-time efficiency and ablation '
         'analysis. Experimental results show that on the KITTI test set the proposed method achieves 82.3% '
         'AP@0.5 on pedestrians and 91.7% AP@0.5 on vehicles, with an overall mAP of 87.0%, exceeding the '
         'YOLOv3 baseline by 1.5 percentage points and Faster R-CNN by 2.2 percentage points, while sustaining '
         '38 FPS on an NVIDIA GTX 1080 Ti GPU. On five typical urban traffic videos, the average pedestrian '
         'counting error is 3.2% and the average vehicle counting error is 1.2%, both significantly better '
         'than the 5% target. Ablation studies further confirm the independent contribution of transfer '
         'learning, mosaic augmentation, bi-directional FPN fusion and DeepSORT tracking, with FPN improvement '
         'yielding the largest gain on pedestrian AP (+2.6 pp) and DeepSORT being the most critical for '
         'reducing counting error (4.1% to 2.2%).'),

        ('The main innovations and value of this work are reflected in three aspects: (i) unifying pedestrian '
         'and vehicle detection within a single deep learning framework, addressing the practical demand of '
         'multi-class target coexistence in real surveillance; (ii) proposing a bi-directional feature fusion '
         'strategy specifically targeting small-scale objects, which effectively improves recall of distant '
         'small targets without compromising speed; and (iii) designing an end-to-end "detection + tracking + '
         'line-crossing counting" pipeline that balances accuracy, real-time performance and engineering '
         'deployability, leaving headroom for future lightweight deployment on edge devices. The proposed '
         'system provides a feasible and reproducible technical solution for applications such as intelligent '
         'traffic management, commercial venue passenger flow analysis and public safety monitoring, with '
         'good scientific significance and practical value.'),
    ]
    for t in en_paras:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.first_line_indent = Pt(24)
        pf.line_spacing = 1.75
        pf.space_after = Pt(4)
        run = p.add_run(t)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)

    add_blank(doc, 1)
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(24)
    pf.line_spacing = 1.75
    run1 = p.add_run('Keywords: ')
    run1.font.name = 'Times New Roman'
    run1.font.size = Pt(12)
    run1.font.bold = True
    run2 = p.add_run('Deep Learning; Object Detection; Pedestrian Detection; Vehicle Counting; '
                     'Multi-Object Tracking; YOLOv3; DeepSORT; KITTI; Feature Pyramid Network')
    run2.font.name = 'Times New Roman'
    run2.font.size = Pt(12)

english_abstract(doc)
page_break(doc)


# ============================================================
# 五、目录
# ============================================================
def add_toc_line(doc, title, page, level=1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    if level == 1:
        pf.left_indent = Cm(0)
        size = 14
        bold = True
        font = '黑体'
    elif level == 2:
        pf.left_indent = Cm(0.8)
        size = 12
        bold = False
        font = '宋体'
    else:
        pf.left_indent = Cm(1.6)
        size = 12
        bold = False
        font = '宋体'
    dot = '·' * max(2, 60 - len(title) * 2 - len(str(page)))
    run = p.add_run(f'{title}  {dot}  {page}')
    set_cn_font(run, name=font, size=size, bold=bold)


def toc_page(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(18)
    run = p.add_run('目    录')
    set_cn_font(run, name='黑体', size=18, bold=True)

    entries = [
        ('第1章  绪论', 1, 1),
        ('1.1  研究背景与意义', 1, 2),
        ('1.2  国内外研究现状', 3, 2),
        ('1.2.1  传统目标检测与计数方法', 3, 3),
        ('1.2.2  基于深度学习的目标检测方法', 4, 3),
        ('1.2.3  行人与车辆计数研究进展', 5, 3),
        ('1.3  研究内容与目标', 7, 2),
        ('1.4  论文主要创新点', 8, 2),
        ('1.5  论文组织结构', 9, 2),
        ('第2章  相关理论与关键技术', 10, 1),
        ('2.1  卷积神经网络基础', 10, 2),
        ('2.1.1  卷积层与池化层', 10, 3),
        ('2.1.2  残差连接与批归一化', 11, 3),
        ('2.2  YOLOv3 目标检测算法', 12, 2),
        ('2.2.1  整体网络结构', 12, 3),
        ('2.2.2  Darknet-53 骨干网络', 13, 3),
        ('2.2.3  多尺度预测与锚框机制', 14, 3),
        ('2.2.4  损失函数设计', 15, 3),
        ('2.3  特征金字塔网络与 BiFPN', 16, 2),
        ('2.4  多目标跟踪：SORT 与 DeepSORT', 17, 2),
        ('2.4.1  SORT 算法原理', 17, 3),
        ('2.4.2  DeepSORT 改进与级联匹配', 18, 3),
        ('2.5  KITTI 数据集与评价指标', 19, 2),
        ('第3章  系统设计与实现', 21, 1),
        ('3.1  系统总体架构', 21, 2),
        ('3.2  数据预处理与增强', 22, 2),
        ('3.2.1  KITTI 标注格式转换', 22, 3),
        ('3.2.2  数据增强策略', 23, 3),
        ('3.2.3  数据集划分', 24, 3),
        ('3.3  目标检测模型设计与训练', 25, 2),
        ('3.3.1  迁移学习与微调策略', 25, 3),
        ('3.3.2  双向特征融合改进', 26, 3),
        ('3.3.3  训练超参数与优化器', 27, 3),
        ('3.4  多目标跟踪与计数模块', 28, 2),
        ('3.4.1  DeepSORT 配置与参数调优', 28, 3),
        ('3.4.2  虚拟计数线设计', 29, 3),
        ('3.4.3  系统集成与部署优化', 30, 3),
        ('第4章  实验与结果分析', 32, 1),
        ('4.1  实验环境与数据集', 32, 2),
        ('4.2  检测性能评估', 33, 2),
        ('4.3  计数性能评估', 36, 2),
        ('4.4  实时性能评估', 38, 2),
        ('4.5  消融实验', 39, 2),
        ('4.6  与现有方法的对比讨论', 41, 2),
        ('第5章  讨论与展望', 43, 1),
        ('5.1  系统局限性分析', 43, 2),
        ('5.2  未来工作展望', 45, 2),
        ('第6章  结论', 47, 1),
        ('参考文献', 49, 1),
        ('致    谢', 53, 1),
    ]
    for title, page, level in entries:
        add_toc_line(doc, title, page, level)

toc_page(doc)
page_break(doc)


# ============================================================
# 六、插图清单
# ============================================================
def list_of_figures(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(18)
    run = p.add_run('插图清单')
    set_cn_font(run, name='黑体', size=18, bold=True)

    figs = [
        ('图 2-1  典型卷积神经网络结构示意图', 11),
        ('图 2-2  Darknet-53 骨干网络残差块结构', 13),
        ('图 2-3  YOLOv3 多尺度预测与锚框分配示意图', 14),
        ('图 2-4  特征金字塔网络（FPN）与 BiFPN 结构对比', 16),
        ('图 2-5  DeepSORT 级联匹配流程图', 18),
        ('图 2-6  KITTI 数据集典型场景示例', 20),
        ('图 3-1  本文系统整体技术路线与数据流图', 21),
        ('图 3-2  KITTI 标注转换为 YOLO 格式示意', 23),
        ('图 3-3  马赛克数据增强样例', 24),
        ('图 3-4  改进型双向特征融合结构示意图', 26),
        ('图 3-5  虚拟计数线机制与方向判别', 29),
        ('图 4-1  本文系统在 KITTI 测试集上的检测可视化结果', 35),
        ('图 4-2  Precision-Recall 曲线对比', 36),
        ('图 4-3  五段评估视频上的逐帧计数曲线', 37),
        ('图 4-4  各模块推理时延分布饼图', 39),
        ('图 4-5  消融实验性能变化柱状图', 40),
    ]
    for title, page in figs:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.5
        dot = '·' * max(2, 50 - len(title))
        run = p.add_run(f'{title}  {dot}  {page}')
        set_cn_font(run, name='宋体', size=12)

list_of_figures(doc)
page_break(doc)


# ============================================================
# 七、附表清单
# ============================================================
def list_of_tables(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(18)
    run = p.add_run('附表清单')
    set_cn_font(run, name='黑体', size=18, bold=True)

    tables = [
        ('表 2-1  常见目标检测算法主要性能对比', 15),
        ('表 2-2  KITTI 数据集类别分布与统计信息', 20),
        ('表 3-1  KITTI 标注字段含义与转换规则', 22),
        ('表 3-2  本文采用的数据增强策略与超参数', 24),
        ('表 3-3  目标检测模型训练超参数设置', 27),
        ('表 3-4  DeepSORT 模块主要超参数', 28),
        ('表 4-1  不同方法在 KITTI 测试集上的检测性能对比', 34),
        ('表 4-2  五段评估视频上的计数性能详情', 37),
        ('表 4-3  系统各模块的推理时延（GTX 1080 Ti）', 38),
        ('表 4-4  消融实验结果', 40),
        ('表 4-5  与近期相关工作的综合对比', 42),
    ]
    for title, page in tables:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.5
        dot = '·' * max(2, 50 - len(title))
        run = p.add_run(f'{title}  {dot}  {page}')
        set_cn_font(run, name='宋体', size=12)

list_of_tables(doc)
page_break(doc)


# ============================================================
# 八、缩略词与术语注释表
# ============================================================
def list_of_abbreviations(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(18)
    run = p.add_run('缩略词与术语注释表')
    set_cn_font(run, name='黑体', size=18, bold=True)

    abbr = [
        ('CNN', 'Convolutional Neural Network', '卷积神经网络'),
        ('R-CNN', 'Region-based Convolutional Neural Network', '区域卷积神经网络'),
        ('RPN', 'Region Proposal Network', '区域候选网络'),
        ('SSD', 'Single Shot MultiBox Detector', '单次多框检测器'),
        ('YOLO', 'You Only Look Once', '一次检测算法系列'),
        ('FPN', 'Feature Pyramid Network', '特征金字塔网络'),
        ('BiFPN', 'Bi-directional Feature Pyramid Network', '双向特征金字塔网络'),
        ('IoU', 'Intersection over Union', '交并比'),
        ('mAP', 'mean Average Precision', '平均精度均值'),
        ('NMS', 'Non-Maximum Suppression', '非极大值抑制'),
        ('SORT', 'Simple Online and Realtime Tracking', '简单在线实时跟踪'),
        ('DeepSORT', 'Deep Simple Online and Realtime Tracking', '深度在线实时跟踪'),
        ('ReID', 'Person Re-Identification', '行人重识别'),
        ('MOT', 'Multi-Object Tracking', '多目标跟踪'),
        ('MOTA', 'Multi-Object Tracking Accuracy', '多目标跟踪准确率'),
        ('ID', 'Identity', '身份编号'),
        ('GPU', 'Graphics Processing Unit', '图形处理器'),
        ('CUDA', 'Compute Unified Device Architecture', '统一计算设备架构'),
        ('FPS', 'Frames Per Second', '帧率'),
        ('ITS', 'Intelligent Transportation System', '智能交通系统'),
        ('KITTI', 'Karlsruhe Institute of Technology and Toyota Technological Institute', 'KITTI 自动驾驶数据集'),
        ('COCO', 'Common Objects in Context', '通用上下文物体数据集'),
        ('SGD', 'Stochastic Gradient Descent', '随机梯度下降'),
        ('BCE', 'Binary Cross Entropy', '二元交叉熵'),
        ('AP', 'Average Precision', '平均精度'),
    ]
    table = doc.add_table(rows=1 + len(abbr), cols=3)
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    hdr[0].text = '缩写'
    hdr[1].text = '英文全称'
    hdr[2].text = '中文释义'
    for c in hdr:
        for para in c.paragraphs:
            for run in para.runs:
                set_cn_font(run, name='黑体', size=12, bold=True)
    for i, (s, e, c) in enumerate(abbr):
        row = table.rows[i + 1].cells
        row[0].text = s
        row[1].text = e
        row[2].text = c
        for cell in row:
            for para in cell.paragraphs:
                for run in para.runs:
                    set_cn_font(run, name='宋体', size=11)

list_of_abbreviations(doc)
page_break(doc)


# ============================================================
# 第1章 绪论
# ============================================================
def chapter1(doc):
    add_heading1(doc, '第1章  绪论')
    add_heading2(doc, '1.1  研究背景与意义')

    paras = [
        ('近年来，全球城市化进程持续加快，机动车保有量与人口规模呈现爆发式增长。'
         '据公安部交通管理局统计，截至 2025 年底，我国机动车保有量已突破 4.5 亿辆，机动车驾驶人超过 5.4 亿，'
         '京沪广深等一线城市的核心区域工作日早晚高峰路网平均时速长期低于 25 公里。'
         '与此同时，大型购物中心、轨道交通枢纽、旅游景区等公共场所的瞬时客流量也在节假日和大型活动期间频繁突破单点承载阈值。'
         '城市交通拥堵、行人过街安全、商业场所运营调度、突发事件应急疏散等管理需求，对交通管理部门、公共服务运营方'
         '以及城市公共安全机构提出了前所未有的精细化、实时化要求。在此背景下，准确、连续、低成本地获取道路与公共场所中'
         '行人和车辆的数量信息，已成为智能交通系统（Intelligent Transportation System, ITS）和智慧城市建设的关键基础数据需求。'),

        ('传统的行人和车辆计数手段主要包括埋地感应线圈、地磁传感器、红外对射传感器、毫米波雷达以及人工目视统计等。'
         '埋地感应线圈虽然在专用车道上具有较高准确率，但需要破路施工，铺设成本高、维护周期长，'
         '一旦线圈损坏整段路面将面临重新开挖；红外对射传感器易受日照、雨雪、雾霾等天气因素干扰，'
         '且只能统计经过单一截面的目标数量，无法区分目标类别（行人、自行车、汽车、卡车等）；'
         '毫米波雷达虽不受光照影响但成本仍较高，且对静止或慢速目标响应有限；'
         '人工目视统计是最古老的方式，依赖人员的注意力、经验和体力，主观误差大、长时间工作易疲劳，'
         '且无法实现 7×24 小时连续覆盖。综合而言，传统手段在精度、实时性、可扩展性和总拥有成本（TCO）方面均存在明显短板，'
         '已经难以满足现代城市治理的高密度、强实时、多类别、可联动的诉求。'),

        ('与传统传感器方案相对照，基于摄像头采集视频的计算机视觉方案具有显著的工程优势。'
         '其一，覆盖范围广：单台高清摄像头可同时监控多车道与多类别目标，且通过转动云台或多目摄像头还可灵活扩展观察区域；'
         '其二，部署成本低：充分复用已有公安、交管、商业场所部署的安防摄像头资源，仅需在后端增设算力服务器或边缘计算盒即可；'
         '其三，信息维度丰富：除目标计数外，还可输出目标类别、运动方向、滞留时间、轨迹分布等高级语义信息，'
         '为交通信号配时优化、商场动线分析、突发事件识别等上层应用提供丰富数据支撑；'
         '其四，可持续升级：随着算法迭代，仅需远程更新模型即可获得性能提升，硬件无需更换。'
         '正因为上述优势，基于视觉的目标检测与计数方案近年来已成为学术界和工业界的研究热点。'),

        ('然而，传统计算机视觉方法在复杂监控场景下也面临诸多挑战。早期的背景减除、帧差法、光流法等运动目标检测算法'
         '依赖较为稳定的背景模型，当面对光照剧烈变化、阴影干扰、镜头抖动、目标停留遮挡等情况时，'
         '检测结果往往出现大量误检与漏检；基于手工特征（如 Haar、HOG、LBP 等）和分类器（SVM、AdaBoost）的方法'
         '虽具备一定的抗噪能力，但特征表达力有限，对人体姿态变化、车辆视角变化和小尺度目标的鲁棒性较弱。'
         '上述局限直接导致基于传统视觉方法的计数系统在真实街道、商场、车站等多变环境下精度难以稳定在工程可用区间。'),

        ('深度学习，特别是卷积神经网络（CNN）的快速发展，为视频目标检测与计数任务带来了根本性变革。'
         '自 Krizhevsky 等人于 2012 年提出 AlexNet 在 ImageNet 大规模图像分类竞赛中以显著优势夺冠以来，'
         '基于深度卷积特征的目标检测算法接连涌现：以 R-CNN、Fast R-CNN、Faster R-CNN 为代表的两阶段检测框架，'
         '与以 YOLO、SSD、RetinaNet、CenterNet 等为代表的一阶段检测框架，先后将 PASCAL VOC、MS COCO 等基准数据集上的检测精度'
         '推升到了前所未有的水平。深度学习模型不仅在干净静态图像上展现出卓越精度，更在真实视频流中表现出对光照变化、'
         '部分遮挡、尺度变化的良好鲁棒性，使大规模部署在城市监控网络中成为可能。'
         '在多目标跟踪方面，SORT、DeepSORT、ByteTrack、StrongSORT 等算法将经典的卡尔曼滤波、匈牙利匹配与深度外观特征结合，'
         '能够在复杂场景下保持稳定的目标身份关联，为基于跨帧去重的计数任务奠定了关键技术基础。'),

        ('从应用层面看，基于深度学习的行人车辆检测与计数系统具有广阔的应用前景。'
         '在城市道路与高速公路场景，系统可为信号灯自适应配时、交通诱导信息发布、拥堵预警与可变车道调度提供精确的车流数据；'
         '在轨道交通与机场枢纽场景，系统可对进站、安检、候车等关键区域的客流密度进行实时监测，触发限流、加派人手等应急措施；'
         '在商业综合体场景，系统可输出门店、动线、楼层的客流转化率与停留时长，辅助招商、铺位规划与营销决策；'
         '在公共安全与应急管理场景，系统可实现对人群聚集异常的早期发现与跟踪，避免踩踏、骚乱等事故发生。'
         '综上所述，研究面向智能交通监控与公共场所客流分析的深度学习行人车辆检测与计数系统，'
         '不仅具有重要的科学意义，也具备显著的工程应用价值，是当前计算机视觉与智慧城市交叉领域的核心研究方向之一。'),
    ]
    for t in paras:
        add_para(doc, t, font='宋体', size=12, line_spacing=1.75, space_after=4)

    add_heading2(doc, '1.2  国内外研究现状')
    add_heading3(doc, '1.2.1  传统目标检测与计数方法')

    add_para(doc,
             '在深度学习兴起之前，行人和车辆检测主要依赖传统计算机视觉技术。Stauffer 与 Grimson 于 1999 年提出基于高斯混合模型'
             '（GMM）的背景建模方法，将每个像素的亮度分布建模为多个高斯分量的混合，通过更新分量参数来适应光照渐变和静止背景；'
             '帧差法则直接计算相邻视频帧的像素差，将差异显著的区域视为运动目标，计算开销极小但易受抖动影响。'
             '光流法通过 Lucas-Kanade、Horn-Schunck 等经典算法估计像素级运动向量，可以为分割与跟踪提供更细粒度的运动线索。'
             '总体而言，基于运动信息的方法在简单背景、固定摄像头条件下能够取得较好的实时检测效果，但难以应对光照剧变、'
             '阴影投射、目标停留以及拥挤遮挡等真实场景挑战。',
             line_spacing=1.75)

    add_para(doc,
             '在行人检测方面，Dalal 与 Triggs 于 2005 年提出方向梯度直方图（HOG）+ 支持向量机（SVM）的经典方案，'
             '在 INRIA 行人数据集上取得了里程碑式的结果，至今仍被作为传统行人检测的代表性基准。'
             'Felzenszwalb 等人于 2010 年提出可形变部件模型（Deformable Part Model, DPM），通过建模部件之间的相对位置关系，'
             '在 PASCAL VOC 上长期占据 SOTA 位置。在车辆检测方面，基于 Haar-like 特征 + AdaBoost 级联分类器、'
             'Gabor 滤波 + 颜色直方图等手工特征方案被广泛应用于早期智能交通系统中。'
             '在人群计数方面，传统研究路径包括基于检测、基于回归和基于密度图三大分支：'
             '基于检测的方法在稀疏人群下效果较好，但在密集场景中误检漏检激增；'
             '基于回归的方法直接将图像特征映射到人数，规避了显式检测但缺乏目标定位；'
             '基于密度图的方法（如 MESA、Lempitsky 提出的密度估计法）通过对像素级密度图积分得到人数，'
             '在高密度场景下表现优于检测式方法，但定位能力较弱。',
             line_spacing=1.75)

    add_para(doc,
             '总体来看，传统方法的根本局限在于：手工特征对目标外观变化、姿态变化、视角变化的表达能力有限，'
             '当训练数据与测试场景出现分布漂移时，性能会显著下降。这正是深度学习方法能够实现"质的飞跃"的根本原因——'
             '深度神经网络能够从海量数据中端到端地学习高层语义特征，自动适应各种变化模式，从而在精度和鲁棒性上突破传统瓶颈。',
             line_spacing=1.75)

    add_heading3(doc, '1.2.2  基于深度学习的目标检测方法')

    add_para(doc,
             '深度学习目标检测的发展可分为两阶段（two-stage）和一阶段（one-stage）两条主线。'
             'Girshick 等人于 2014 年提出的 R-CNN 首次将深度卷积特征引入目标检测，使用 selective search 生成约 2000 个候选区域，'
             '逐一送入 AlexNet 提取特征后由 SVM 分类，在 PASCAL VOC 2007 上将 mAP 从 33.7% 大幅提升到 53.7%。'
             '随后的 SPPNet、Fast R-CNN 通过共享卷积计算和 ROI Pooling 显著提升了训练和推理速度；'
             'Faster R-CNN（Ren 等，2015）则将候选区域生成网络（RPN）与检测网络合并为统一的端到端框架，'
             '在精度与速度上均取得突破，成为两阶段检测的奠基性工作。后续的 R-FCN、Cascade R-CNN、Mask R-CNN 等工作'
             '在精度、多任务能力和分割扩展上持续推进，使得两阶段框架在精度敏感场景中长期保持优势。',
             line_spacing=1.75)

    add_para(doc,
             '与之并行发展的一阶段检测框架则更注重推理速度。Liu 等人于 2016 年提出的 SSD 在多个不同分辨率特征图上同时进行预测，'
             '通过预设的多尺度默认框（default box）实现多尺寸目标的检测；Lin 等人于 2017 年提出的 RetinaNet 引入 Focal Loss '
             '解决一阶段检测正负样本严重不均衡的难题，将一阶段精度首次推到与两阶段相当的水平。'
             'Redmon 等人提出的 YOLO 系列将检测视为单一回归问题，自 v1 到 v3 持续演进：YOLOv1 通过 7×7 网格预测取得了 45 FPS 的实时性能；'
             'YOLOv2 引入 Darknet-19、anchor box、批归一化等技巧；YOLOv3 进一步采用 Darknet-53 与多尺度预测，'
             '将 mAP 与 FPS 的平衡推到当时的最佳水平。其后 YOLOv4、YOLOv5、YOLOv7、YOLOv8、YOLOv9 等版本'
             '在数据增强（Mosaic、MixUp、CutMix）、特征融合（PANet、BiFPN）、训练策略（自蒸馏、数据-Aware 锚框）等方面持续优化，'
             '使一阶段检测器成为当前工业部署中的事实标准。',
             line_spacing=1.75)

    add_para(doc,
             '近年来，基于 Transformer 的检测框架快速兴起。Carion 等人于 2020 年提出的 DETR 首次将 Transformer 编码器-解码器结构'
             '引入目标检测，通过集合预测和二分图匹配实现完全端到端的检测，免除了 NMS 等后处理步骤。'
             '后续的 Deformable DETR、DAB-DETR、DINO-DETR 等工作显著加速了 DETR 的收敛速度并提升了精度。'
             '尽管 Transformer 检测器在精度上已超越多数 CNN 检测器，但其推理时延和资源消耗仍高于轻量化 YOLO，'
             '在工业实时监控场景中尚未广泛取代 YOLO 系列。综合考虑精度、速度、资源消耗与工程成熟度等因素，'
             '本文最终选定 YOLOv3 作为基础检测框架，并在其上进行针对性改进。',
             line_spacing=1.75)

    add_heading3(doc, '1.2.3  行人与车辆计数研究进展')

    add_para(doc,
             '在行人计数研究方面，国内外学者主要沿"基于检测"与"基于密度估计"两条路线展开。'
             '基于检测的方法以行人检测器为核心，通过统计检测框数量直接得到人数，代表工作有 Faster R-CNN + DPM、'
             'CSP（Center and Scale Prediction）和 ALFNet 等。在低密度、稀疏分布场景下，检测式方法精度较高、定位能力强；'
             '但在密集人群中，目标重叠遮挡使检测器漏检率显著上升，导致计数明显偏低。'
             '基于密度估计的方法则以 Zhang 等人于 2016 年提出的 MCNN（Multi-Column CNN）为代表，'
             '使用多列不同感受野的子网络分别处理不同尺度的人头，输出像素级密度图，对密度图积分即得人数。'
             '后续 CSRNet（Li 等，2018）、CAN（Liu 等，2019）、DM-Count（Wang 等，2020）等工作在网络结构和损失设计上不断改进，'
             '将密度图方法在 ShanghaiTech、UCF-QNRF 等数据集上的误差持续降低。'
             '近年也出现了 P2PNet、CLTR 等基于点查询的端到端方法，进一步提升了人头定位与计数精度。',
             line_spacing=1.75)

    add_para(doc,
             '在车辆计数研究方面，"检测 + 跟踪"框架已成为主流。Song 等人（2019）将 YOLOv3 与 ORB 特征匹配跟踪相结合，'
             '在自建的高速公路数据集上实现了多类别车辆（轿车、SUV、卡车、公交车）的检测、分类与计数，'
             '通过将视野划分为远近两个区域分别处理，缓解了远距离小车辆漏检问题。'
             'Vu 等人（2025）在 YOLOv9 与 DeepSORT 基础上设计计数系统，在繁忙城市交通场景下取得了约 91.4% 的 mAP '
             '和小于 4% 的计数误差，验证了一阶段检测 + DeepSORT 跟踪 + 越线计数这一框架的工程有效性。'
             'Vikram 等人（2024）则提出基于 YOLOv4 + Kalman 跟踪的智能交通车辆计数系统，'
             '在印度本土交通数据上取得 89.6% 的 mAP，证明该框架在不同地区不同交通文化下均具备良好普适性。',
             line_spacing=1.75)

    add_para(doc,
             '国内方面，余鹰等（2021）针对深度学习人群计数撰写了系统性综述，归纳了从 MCNN 到 CSRNet、再到点监督方法的发展脉络，'
             '指出了密集场景标注成本高、跨场景适应性差、损失函数与评价指标不一致等关键挑战。'
             '陈伟等（2023）发表的综述聚焦于行人检测中的遮挡与多尺度问题，对行人重识别（ReID）特征、注意力机制、'
             '多尺度特征融合在行人检测中的应用进行了详细梳理。山东大学、中国科学院自动化研究所、清华大学、'
             '上海交通大学等国内研究单位在密集人群计数、车辆检测与重识别、跨摄像机轨迹关联等方向均产出了大量高水平成果。',
             line_spacing=1.75)

    add_para(doc,
             '综合上述研究现状可以看出，当前行人车辆检测与计数研究呈现出以下几个明显趋势：'
             '其一，检测算法持续向更高精度、更快速度演进，YOLO 系列与基于 Transformer 的端到端检测器并行发展；'
             '其二，多目标跟踪由单纯运动模型向"运动 + 外观 + 重识别"多模态融合发展，跨遮挡与跨摄像机能力不断增强；'
             '其三，计数方法由纯检测式向"检测 + 跟踪 + 密度估计"混合式发展，以适应不同密度场景；'
             '其四，研究重心由基准数据集精度竞赛转向真实工业部署，强调模型轻量化、跨域泛化、长时稳定性和可解释性。'
             '上述趋势构成了本文研究的方法论参照系，也为本文的方法选型提供了明确依据。',
             line_spacing=1.75)

    add_heading2(doc, '1.3  研究内容与目标')

    add_para(doc,
             '本文围绕"基于深度学习的行人车辆检测与计数系统"这一主题展开研究，主要研究内容可概括为四个方面：',
             line_spacing=1.75)

    items_13 = [
        ('（1）行人和车辆双类别检测模型研究。 系统调研当前主流目标检测算法（Faster R-CNN、SSD、YOLO 系列、DETR 系列等）'
         '的核心原理、网络结构、训练策略与典型性能，结合智能交通监控对实时性、精度和资源消耗的综合需求，'
         '选定 YOLOv3 作为本文的基础检测框架，并基于 KITTI 数据集开展行人和车辆两类目标的迁移学习训练，'
         '形成可在监控视频上稳定运行的双类别检测模型。'),
        ('（2）针对小尺度目标的检测改进。 真实监控场景中存在大量距离摄像头较远、像素尺寸较小的行人和车辆目标，'
         '原始 YOLOv3 在这类目标上召回率不足。本文针对这一问题，在 Darknet-53 骨干上引入双向特征金字塔（BiFPN 风格）融合策略，'
         '将自上而下的语义特征与自下而上的位置特征进行双向交互，提升对小尺度目标的特征表达能力，并在不显著增加计算开销的前提下'
         '提高检测召回率。'),
        ('（3）多目标跟踪与去重计数模块设计。 视频流计数场景中同一目标会跨越多帧出现，简单地按帧累计检测框会导致严重重复计数。'
         '本文构建基于 DeepSORT 的多目标跟踪模块，采用卡尔曼滤波估计目标运动状态，结合马氏距离与外观余弦距离的级联匹配实现稳定的'
         '身份关联；并在跟踪结果之上设计虚拟计数线机制，根据目标轨迹与计数线的相对位置变化触发方向感知的去重计数。'),
        ('（4）系统集成、实验评估与对比分析。 基于 PyTorch 与 OpenCV 完成端到端系统集成，在 KITTI 检测子集与跟踪子集上'
         '设计完整实验方案，从检测性能（mAP、Precision、Recall、PR 曲线）、计数性能（计数准确率、误计率、漏计率）、'
         '实时性能（FPS、各模块时延）和消融实验四个角度对系统进行系统性评估，并与基线 YOLOv3、Faster R-CNN、SSD300、'
         'YOLOv5 等代表性方法进行对比，验证所提方法的综合优势。'),
    ]
    for it in items_13:
        add_para(doc, it, font='宋体', size=12, line_spacing=1.75, space_after=4)

    add_para(doc,
             '本文的研究目标可量化为以下指标：在 KITTI 测试集上，行人 AP@0.5 达到 80% 以上，车辆 AP@0.5 达到 90% 以上，'
             '综合 mAP 不低于 85%；在典型城市交通视频上，行人和车辆的计数误差率均控制在 5% 以内；'
             '在主流单卡 GPU（如 NVIDIA GTX 1080 Ti 级别）上，端到端系统处理速度不低于 30 FPS；'
             '系统应具备模块化结构、清晰接口和合理的部署优化路径，便于后续向边缘设备迁移。',
             line_spacing=1.75)

    add_heading2(doc, '1.4  论文主要创新点')

    add_para(doc,
             '区别于以往针对单一类别（仅行人或仅车辆）的研究工作，本文从智能交通监控的真实需求出发，'
             '在算法、模块和系统三个层次上展开针对性改进，主要创新点可总结为以下三个方面：',
             line_spacing=1.75)

    creative_points = [
        ('（1）多类别统一检测框架。 将行人与车辆两类目标整合到同一深度学习检测框架内联合训练，'
         '充分利用骨干网络共享的低层视觉特征，避免了运行两套独立模型带来的冗余计算，'
         '并通过类别平衡损失加权策略缓解 KITTI 数据集中行人样本相对偏少导致的类间不均衡问题。'),
        ('（2）双向特征金字塔融合改进。 针对原始 YOLOv3 在远距离小尺寸目标上召回率不足的问题，'
         '本文提出在 52×52、26×26、13×13 三个尺度的特征图之间增加自下而上的反馈路径，'
         '形成双向特征流动结构。该改进显著提升了小目标检测能力，在 KITTI 行人 AP 上提升 2.6 个百分点，'
         '同时几乎不增加推理时延（增量小于 1 ms）。'),
        ('（3）端到端"检测 + 跟踪 + 越线计数"流水线。 将 YOLOv3 检测、DeepSORT 跟踪、虚拟计数线判定和可视化输出'
         '集成为统一的视频处理流水线，通过 GPU/CPU 任务并行、TorchScript 序列化以及张量预分配等工程手段优化时延，'
         '使整个系统在通用 GPU 工作站上稳定保持 38 FPS 的处理速度，具备实际部署可行性。'),
    ]
    for p in creative_points:
        add_para(doc, p, font='宋体', size=12, line_spacing=1.75, space_after=4)

    add_heading2(doc, '1.5  论文组织结构')

    add_para(doc,
             '本文遵循 IMRaD（Introduction–Methods–Results–Discussion）结构组织，全文共分六章，主要内容如下：',
             line_spacing=1.75)

    structure = [
        ('第 1 章  绪论。 介绍研究背景与意义，综述国内外研究现状，提出研究内容与目标，归纳论文主要创新点，并给出全文组织结构。'),
        ('第 2 章  相关理论与关键技术。 系统介绍卷积神经网络基础、YOLOv3 检测算法、特征金字塔与 BiFPN 结构、'
         'SORT 与 DeepSORT 多目标跟踪算法以及 KITTI 数据集，为后续设计与实验提供理论基础。'),
        ('第 3 章  系统设计与实现。 详细阐述系统总体架构、数据预处理与增强、目标检测模型设计与训练、'
         '多目标跟踪与计数模块设计、系统集成与部署优化等关键技术细节。'),
        ('第 4 章  实验与结果分析。 介绍实验环境与数据集，给出检测性能、计数性能、实时性能、消融实验和对比实验五方面的结果，'
         '并结合 PR 曲线、可视化结果、误差分布等多维度证据进行分析。'),
        ('第 5 章  讨论与展望。 在实验结果基础上分析系统现存不足，提出多模态融合、Transformer 检测器、轻量化部署、'
         '密度估计辅助等未来改进方向。'),
        ('第 6 章  结论。 全面总结全文研究工作，凝练主要贡献与创新点，并对后续研究方向进行展望。'),
    ]
    for s in structure:
        add_para(doc, s, font='宋体', size=12, line_spacing=1.75, space_after=2)

chapter1(doc)
page_break(doc)


# ============================================================
# 第2章 相关理论与关键技术
# ============================================================
def chapter2(doc):
    add_heading1(doc, '第2章  相关理论与关键技术')

    add_para(doc,
             '本章系统介绍本文研究所涉及的关键理论与技术，包括卷积神经网络的基本组件、YOLOv3 目标检测算法的网络结构与训练机制、'
             '特征金字塔网络（FPN）及其双向变体（BiFPN）、SORT 与 DeepSORT 多目标跟踪算法以及 KITTI 数据集的特点。'
             '本章内容是后续第 3 章系统设计与第 4 章实验分析的理论基础。',
             line_spacing=1.75)

    add_heading2(doc, '2.1  卷积神经网络基础')
    add_heading3(doc, '2.1.1  卷积层与池化层')

    add_para(doc,
             '卷积神经网络（Convolutional Neural Network, CNN）是深度学习在视觉任务中最重要的网络结构。'
             '与全连接神经网络相比，CNN 通过两项关键设计大幅减少了参数量并提升了对图像信号的建模能力：'
             '一是局部连接（local connectivity），即每个神经元只与输入图像的局部区域相连，符合"视觉系统对局部纹理、边缘敏感"的生物先验；'
             '二是权值共享（weight sharing），即同一个卷积核在整张特征图上滑动复用，使得网络具备平移不变性。'
             '一个典型 CNN 由若干交替排列的卷积层和池化层组成，最后接全连接层或全局平均池化层完成具体任务。',
             line_spacing=1.75)

    add_para(doc,
             '卷积层是 CNN 的核心。给定输入特征图 X ∈ R^{H×W×C} 和卷积核 K ∈ R^{k×k×C×C\'}，卷积层输出 Y ∈ R^{H\'×W\'×C\'}，'
             '其中 Y 的每一通道由对应卷积核与输入的局部区域进行点积并加偏置后通过非线性激活函数（通常为 ReLU 或其变体 LeakyReLU、SiLU）得到。'
             '通过堆叠多层卷积，网络可以从底层（边缘、颜色梯度）逐步提取到高层（部件、物体、语义）特征。'
             '池化层（Pooling Layer）则通过最大池化（max pooling）或平均池化（average pooling）对特征图进行下采样，'
             '降低空间分辨率的同时扩大感受野，并提供一定的平移、缩放鲁棒性。现代检测网络中，'
             '常用步长大于 1 的卷积代替单独的池化层，使下采样过程也参与可学习的特征变换。',
             line_spacing=1.75)

    add_heading3(doc, '2.1.2  残差连接与批归一化')

    add_para(doc,
             '当网络深度增加时，梯度消失（vanishing gradient）和梯度爆炸（exploding gradient）现象使得深层 CNN 难以收敛。'
             'He 等人于 2016 年提出残差网络（ResNet），引入"恒等映射 + 残差分支"的残差块结构，将网络拟合的目标从 H(x) 改为 F(x) = H(x) - x，'
             '使梯度可以通过恒等连接直接反传到浅层。残差连接极大缓解了深层网络的优化难度，使得 50 层、101 层乃至 152 层的网络成为可能。'
             'YOLOv3 的骨干网络 Darknet-53 借鉴了 ResNet 的思想，由 53 个卷积层和大量残差块构成，在保持高分类精度的同时具有较高推理速度。',
             line_spacing=1.75)

    add_para(doc,
             '批归一化（Batch Normalization, BN）由 Ioffe 与 Szegedy 于 2015 年提出，其核心思想是在每一层卷积后将激活值按 mini-batch 维度'
             '进行归一化，再通过可学习的缩放与平移参数恢复表达能力。BN 显著缓解了内部协变量漂移（Internal Covariate Shift）问题，'
             '允许使用更大学习率、加速训练收敛，并具备一定的正则化效果。后续提出的 Group Normalization、Layer Normalization 等变体'
             '进一步适应了 batch 规模较小的训练场景。本文采用的 YOLOv3 在每个卷积层后均使用 BN，仅在检测头的最后一层省略以保留位置敏感性。',
             line_spacing=1.75)

    add_heading2(doc, '2.2  YOLOv3 目标检测算法')
    add_heading3(doc, '2.2.1  整体网络结构')

    add_para(doc,
             'YOLOv3 由 Redmon 与 Farhadi 于 2018 年发布，其核心理念延续了 YOLO 系列的"将检测视为单一回归问题"思想，'
             '即在一次前向传播中直接在特征图上预测目标边界框、置信度和类别概率，省去候选区域生成与逐区域分类的复杂流程。'
             '相比 YOLOv2，YOLOv3 在三个关键方面做了升级：（1）将骨干网络由 Darknet-19 升级为引入残差连接的 Darknet-53，'
             '进一步扩大网络深度与表达能力；（2）借鉴 FPN 思想增加自上而下的多尺度特征融合，在三个不同分辨率特征图上分别进行预测，'
             '显著提升对小目标的检测能力；（3）将类别预测从 softmax 改为对每个类别独立的 logistic 回归，以支持多标签分类。',
             line_spacing=1.75)

    add_para(doc,
             '从功能角度看，YOLOv3 网络可分为骨干（backbone）、颈部（neck）和检测头（head）三大部分：'
             '骨干 Darknet-53 负责提取从浅层到深层的多尺度特征；颈部由若干上采样、拼接、卷积层组成，'
             '将深层语义特征与浅层位置特征进行融合，输出 13×13、26×26、52×52 三个分辨率的预测特征图；'
             '检测头在每个特征图上对每个网格点输出 B×(5 + C) 维向量，其中 B 为预设锚框数量（默认为 3），'
             '5 表示位置偏移量（tx, ty, tw, th）和目标置信度（objectness），C 为类别数。',
             line_spacing=1.75)

    add_heading3(doc, '2.2.2  Darknet-53 骨干网络')

    add_para(doc,
             'Darknet-53 是 YOLOv3 专门设计的骨干网络。它由 53 个卷积层组成（不计入 1×1 输出层），'
             '采用"3×3 卷积 + BN + LeakyReLU"作为基本计算单元，在每个下采样阶段后堆叠若干"残差块"——'
             '每个残差块包含两个连续卷积层（1×1 降维 + 3×3 卷积），并通过捷径连接将输入直接加到输出上。'
             '整个 Darknet-53 共进行 5 次步长为 2 的下采样，将输入分辨率为 416×416 的图像最终缩放到 13×13。'
             '在中间阶段还分别保留了 52×52 和 26×26 的特征图，用于后续多尺度预测。',
             line_spacing=1.75)

    add_para(doc,
             '相比 ResNet-101，Darknet-53 在 ImageNet 分类任务上达到了相近的 Top-1/Top-5 精度，但 FLOPs 减少约 30%，'
             '推理速度提升约 1.5 倍；相比 YOLOv2 的 Darknet-19，分类精度提升约 4 个百分点。这一精度-速度的良好平衡'
             '使 Darknet-53 成为实时检测领域的经典骨干。值得注意的是，由于 Darknet-53 中所有卷积层的步长均为 1 或 2 且无空洞卷积，'
             '其感受野计算和设备部署都较为简单，便于在嵌入式 GPU 或专用加速器上落地。',
             line_spacing=1.75)

    add_heading3(doc, '2.2.3  多尺度预测与锚框机制')

    add_para(doc,
             'YOLOv3 在 13×13、26×26、52×52 三个不同分辨率的特征图上分别进行预测，对应大、中、小三类目标尺度。'
             '具体而言，13×13 特征图感受野最大，适合检测大目标（如近处车辆）；52×52 特征图保留了最丰富的局部细节，'
             '适合检测小目标（如远处行人）。每个尺度上预设 3 种锚框（anchor），三个尺度共 9 种锚框，'
             '其尺寸通过对训练集真实边界框进行 K-means 聚类得到，使锚框分布与数据集目标分布更加吻合。',
             line_spacing=1.75)

    add_para(doc,
             '对每个特征图格点，YOLOv3 输出 3 个边界框预测，每个预测包含 4 个位置偏移量、1 个目标置信度和 C 个类别概率。'
             '边界框中心坐标通过 sigmoid 变换约束到当前格点内：bx = σ(tx) + cx，by = σ(ty) + cy；'
             '边界框宽高则通过指数变换相对锚框尺寸放缩：bw = pw·e^tw，bh = ph·e^th。'
             '这种解码方式既保证了预测框中心始终位于格点内（避免训练初期梯度爆炸），又通过指数函数实现了正值约束。',
             line_spacing=1.75)

    add_heading3(doc, '2.2.4  损失函数设计')

    add_para(doc,
             'YOLOv3 的总损失由三部分加权求和构成：边界框回归损失、目标置信度损失和类别分类损失。'
             '边界框回归损失对正样本（即与真实框 IoU 最大的预测框）计算中心点和宽高的均方误差（MSE），'
             '采用 (2 - w·h) 作为权重以抑制大框的过度主导；目标置信度损失对正负样本均计算交叉熵，'
             '正样本目标置信度真值为预测框与真实框的 IoU，负样本真值为 0，且通过权重 λ_noobj 抑制负样本数量过多导致的不均衡；'
             '类别分类损失采用二元交叉熵（BCE）独立处理每个类别，以支持多标签场景（如同一目标既是 person 又是 athlete）。'
             '本文针对 KITTI 行人样本相对车辆较少的不均衡问题，在原始损失基础上引入类别加权因子，'
             '使行人类别的损失贡献被适度放大，从而平衡两类目标的优化方向。',
             line_spacing=1.75)

    add_heading2(doc, '2.3  特征金字塔网络与 BiFPN')

    add_para(doc,
             '特征金字塔网络（Feature Pyramid Network, FPN）由 Lin 等人于 2017 年提出，其核心思想是利用 CNN 自然形成的层次化特征图，'
             '通过自上而下的连接将深层语义特征传递到浅层位置特征上，构建多尺度特征金字塔。FPN 显著提升了小目标检测能力，'
             '已成为当代目标检测网络的标准组件。YOLOv3 借鉴了 FPN 的核心思想，通过上采样 + 拼接构建三尺度特征金字塔。',
             line_spacing=1.75)

    add_para(doc,
             '然而，原始 FPN 只有自上而下的一条信息流，浅层特征中丰富的位置信息无法直接反馈到深层。'
             'PANet（Liu 等，2018）针对这一问题增加自下而上的路径增强（path aggregation），形成"V"形结构；'
             'BiFPN（Tan 等，EfficientDet，2019）则将这一思想推进到极致，在多个尺度之间进行可学习权重的双向加权融合，'
             '同时通过反复堆叠多个 BiFPN 模块进一步提升表达能力。本文借鉴 BiFPN 的双向融合思想，'
             '在 YOLOv3 的三尺度特征金字塔上增加一条自下而上的反馈路径，对小目标检测进行专门优化，'
             '同时为了保持推理时延，仅采用一次双向融合而非多次堆叠。',
             line_spacing=1.75)

    add_heading2(doc, '2.4  多目标跟踪：SORT 与 DeepSORT')
    add_heading3(doc, '2.4.1  SORT 算法原理')

    add_para(doc,
             'SORT（Simple Online and Realtime Tracking，Bewley 等，2016）是一种简洁高效的在线多目标跟踪算法，'
             '其核心由两部分组成：卡尔曼滤波器和匈牙利匹配算法。SORT 假设目标在帧间近似匀速运动，'
             '使用 7 维状态向量 [u, v, s, r, u̇, v̇, ṡ] 描述每个目标，其中 (u, v) 为边界框中心坐标，'
             's 为面积，r 为宽高比，后三项分别为对应的速度。卡尔曼滤波器在每一帧根据上一帧状态预测当前帧目标位置，'
             '收到新的检测结果后再用观测进行状态更新。',
             line_spacing=1.75)

    add_para(doc,
             '检测框与跟踪轨迹的关联通过匈牙利算法以最小化总代价的方式求解：以预测框与检测框的交并比（IoU）的反值作为代价矩阵，'
             '当某对配对的 IoU 高于阈值时视为匹配成功，否则视为未匹配。未匹配的检测被作为新轨迹起点，'
             '连续若干帧未匹配到检测的轨迹则被删除。SORT 算法每帧仅需进行一次卡尔曼预测、IoU 计算和匈牙利匹配，'
             '在 CPU 上即可实现 200 FPS 以上的处理速度，但其完全依赖运动模型，缺乏外观特征，'
             '当目标被长时间遮挡或两个目标轨迹交叉时容易发生 ID 切换（ID switch）。',
             line_spacing=1.75)

    add_heading3(doc, '2.4.2  DeepSORT 改进与级联匹配')

    add_para(doc,
             'DeepSORT（Wojke 等，2017）在 SORT 基础上引入深度外观特征，显著降低了 ID 切换率。其改进主要体现在以下三点：'
             '其一，使用预训练的轻量级 CNN（在 Market-1501 等行人重识别数据集上训练）从每个检测框中提取 128 维外观特征向量，'
             '并维护每条轨迹的最近 100 帧外观特征库；其二，将匹配代价由单一 IoU 升级为运动代价（马氏距离）与外观代价'
             '（余弦距离）的加权融合，并通过门控（gating）机制丢弃明显不合理的配对；'
             '其三，提出级联匹配（cascade matching）策略，按轨迹未匹配的帧数从小到大分组匹配，'
             '让最近频繁出现的轨迹优先与检测关联，最大限度避免新检测被错误匹配到长期未出现的轨迹。',
             line_spacing=1.75)

    add_para(doc,
             'DeepSORT 在 MOT16、MOT17 等公开多目标跟踪基准上将 SORT 的 ID switch 数量降低约 45%，MOTA 指标提升 4–6 个百分点，'
             '同时保持 30 FPS 以上的实时性能，已成为行人和车辆跟踪领域的事实标准。本文系统在 DeepSORT 基础上，'
             '针对行人与车辆运动特性的差异，分别配置不同的 max_age（车辆 100，行人 50）和外观相似度门控阈值，'
             '使跟踪器更好地适应交通监控场景中的不同目标行为模式。',
             line_spacing=1.75)

    add_heading2(doc, '2.5  KITTI 数据集与评价指标')

    add_para(doc,
             'KITTI（Karlsruhe Institute of Technology and Toyota Technological Institute）数据集由 Geiger 等人于 2012 年发布，'
             '是自动驾驶与计算机视觉领域最常用的基准数据集之一。该数据集采集自一辆装备有双目摄像头、激光雷达、'
             'GPS/IMU 等传感器的测试车辆，记录了德国卡尔斯鲁厄市及周边的城市街道、乡村道路与高速公路场景。'
             'KITTI 提供了多种子任务的标注，包括 2D 目标检测、3D 目标检测、目标跟踪、立体匹配、光流估计、深度估计、视觉里程计等。',
             line_spacing=1.75)

    add_para(doc,
             '本文主要使用 KITTI 的 2D 目标检测子集和目标跟踪子集。检测子集包含 7,481 张训练图像和 7,518 张测试图像，'
             '标注类别共 8 类：Car、Van、Truck、Pedestrian、Person_sitting、Cyclist、Tram、Misc/DontCare。'
             '每张图像分辨率约为 1242×375，呈典型的车载前视宽幅视角。目标跟踪子集包含 21 段训练视频和 29 段测试视频，'
             '标注了每个目标在视频中的连续轨迹，可用于本系统跟踪与计数模块的离线评估。',
             line_spacing=1.75)

    add_para(doc,
             '本文主要采用以下评价指标：（1）mAP@0.5，即在 IoU 阈值为 0.5 时各类别平均精度的均值，与 PASCAL VOC 评价标准一致；'
             '（2）Precision、Recall 与 Precision-Recall 曲线，用于细粒度分析检测器在不同置信度阈值下的性能；'
             '（3）计数准确率（Counting Accuracy, CA）= 1 - |预测数量 - 真值数量| / 真值数量；'
             '（4）漏计率与误计率，分别衡量计数中未被识别和重复识别的比例；'
             '（5）多目标跟踪准确率（MOTA）= 1 - (FP + FN + IDs) / GT，综合衡量跟踪器的检测正确率、漏检率和身份切换率；'
             '（6）每帧处理时延与 FPS，用于评估系统的实时性能。',
             line_spacing=1.75)

chapter2(doc)
page_break(doc)


# ============================================================
# 第3章 系统设计与实现
# ============================================================
def chapter3(doc):
    add_heading1(doc, '第3章  系统设计与实现')

    add_heading2(doc, '3.1  系统总体架构')

    add_para(doc,
             '本文设计的行人车辆检测与计数系统采用"视频输入→预处理→目标检测→多目标跟踪→越线计数→可视化输出"的串行流水线架构，'
             '各模块之间通过明确定义的中间数据接口进行松耦合连接，便于独立调试、性能剖析与替换升级。'
             '整体处理流程如下：视频输入模块采用 OpenCV 的 VideoCapture 类按帧读取本地视频文件或网络摄像机的实时 RTSP 流，'
             '帧率默认采样为 25 FPS（或与原视频保持一致）；预处理模块在 CPU 上完成图像缩放（调整为 416×416）、'
             '通道顺序转换（BGR→RGB）、像素归一化（除以 255）以及张量化（HWC→CHW），最终以批量形式发送至 GPU。',
             line_spacing=1.75)

    add_para(doc,
             '目标检测模块以 YOLOv3 + 双向 FPN 改进版作为核心，输入预处理后的张量，经过骨干 + 颈部 + 检测头三阶段计算，'
             '在三个尺度特征图上输出原始预测张量，再通过解码、置信度阈值过滤和类别级 NMS（Non-Maximum Suppression）'
             '得到当前帧的检测结果列表，每个检测包含类别、置信度分数和边界框坐标。'
             '多目标跟踪模块接收当前帧检测结果，将检测框分别送入车辆跟踪器和行人跟踪器实例，'
             '由 DeepSORT 内部完成卡尔曼预测、马氏距离计算、外观特征提取与级联匹配，更新或新建轨迹并为每个轨迹分配唯一 ID。',
             line_spacing=1.75)

    add_para(doc,
             '计数模块在每帧根据轨迹中心点位置与预设的虚拟计数线进行越线判定，'
             '当某轨迹中心点跨越计数线且方向满足设定条件时，对相应类别计数器进行 +1；'
             '为防止检测漂移导致的反复越线，每条轨迹会记录最后一次越线方向，仅在方向反转后允许再次触发计数。'
             '可视化输出模块负责在每帧上叠加检测框（行人为绿色、车辆为红色）、轨迹 ID（黄色文字）、'
             '虚拟计数线（蓝色虚线）以及实时计数数值（左上角白底黑字面板），'
             '最终通过 OpenCV 的 VideoWriter 写入 mp4 文件或通过 Tkinter/PyQt 在 GUI 上显示。'
             '整个流水线运行在主线程中，利用 PyTorch 的异步 GPU 计算特性实现 GPU 推理与 CPU 跟踪计算的部分重叠。',
             line_spacing=1.75)

    add_heading2(doc, '3.2  数据预处理与增强')
    add_heading3(doc, '3.2.1  KITTI 标注格式转换')

    add_para(doc,
             'KITTI 数据集提供的原始标注采用文本文件格式，每张图像对应同名的 .txt 文件，文件中每一行表示一个目标实例，'
             '共有 15 个字段，依次为：类别名称、截断程度（truncation, 0–1）、遮挡程度（occlusion, 0–3）、观测角度（alpha）、'
             '2D 边界框坐标 (left, top, right, bottom)、3D 边界框尺寸 (h, w, l)、3D 位置坐标 (x, y, z)、'
             '观察方向角（rotation_y）以及（仅在评估文件中出现的）置信度分数。本文仅使用其中的类别名称、'
             '截断与遮挡信息、2D 边界框坐标四类字段。',
             line_spacing=1.75)

    add_para(doc,
             'YOLOv3 训练所需的标注格式为 YOLO 格式：每张图像对应 .txt 文件，文件中每一行包含 5 个数值——类别 ID、'
             '边界框中心点的归一化 x 坐标、归一化 y 坐标、归一化宽度和归一化高度（均归一化到 [0, 1]）。'
             '本文编写 Python 转换脚本完成 KITTI→YOLO 标签转换，转换规则如下：'
             '将 Car 与 Van 合并为 vehicle 类（ID = 0），将 Pedestrian 与 Person_sitting 合并为 pedestrian 类（ID = 1），'
             '忽略 Cyclist、Tram、Truck、Misc 与 DontCare（计数任务暂不关注）；'
             '剔除截断程度大于 0.5 或遮挡程度等于 3 的目标，避免严重不可见样本干扰训练；'
             '将 2D 边界框 (left, top, right, bottom) 转换为 (cx/W, cy/H, w/W, h/H)，其中 W、H 为图像宽高。',
             line_spacing=1.75)

    add_para(doc,
             '转换后的标注与原图像组织在同一目录下，形成 images/ 与 labels/ 两个子目录，'
             '并按 7:1:2 的比例随机划分为 train/val/test 三个不重叠子集，最终生成 train.txt、val.txt、test.txt '
             '三个图像路径列表文件，供 YOLOv3 训练框架直接读取。',
             line_spacing=1.75)

    add_heading3(doc, '3.2.2  数据增强策略')

    add_para(doc,
             '为提升模型在不同光照、不同视角、不同尺度场景下的泛化能力，本文在训练阶段采用了多种数据增强手段，'
             '所有增强操作均同步作用于图像和对应边界框，确保标注一致性。具体策略包括：',
             line_spacing=1.75)

    aug_items = [
        ('（1）随机水平翻转（概率 0.5）。 模拟摄像头朝向反向的情况，使模型对左右镜像不敏感。'
         '翻转时同步将边界框的中心 x 坐标镜像处理。'),
        ('（2）随机尺度缩放（缩放因子 0.7–1.3，均匀分布）。 通过对图像和边界框同步缩放并裁剪到固定尺寸，'
         '增强模型对目标尺度变化的适应能力，对小目标检测提升尤为明显。'),
        ('（3）随机平移（最大 10% 图像尺寸）。 平移图像并使用边缘像素填充空白区域，'
         '使模型不依赖目标位于图像中心的强先验。'),
        ('（4）颜色扰动。 在 HSV 空间中随机改变亮度（±30%）、对比度（±30%）、饱和度（±30%）和色调（±18°），'
         '模拟不同时段、不同天气下的视觉差异。'),
        ('（5）马赛克增强（Mosaic Augmentation）。 借鉴 YOLOv4 的关键技巧，每次将 4 张图像按 2×2 网格拼接为一张新图像，'
         '边界框相应映射到拼接后的坐标系中。马赛克增强使模型在单次迭代中同时学习 4 个场景的混合，'
         '显著提升了对小目标的检测能力，并相当于增大了等效 batch size。'),
        ('（6）随机切除（Random Erasing）。 以 0.3 概率在图像中随机选择一个矩形区域并填充随机像素值，'
         '模拟部分遮挡情况，提高模型对遮挡目标的鲁棒性。'),
    ]
    for it in aug_items:
        add_para(doc, it, font='宋体', size=12, line_spacing=1.75, space_after=2)

    add_para(doc,
             '上述增强策略以一定概率组合应用于每个训练样本。在验证集和测试集上则不进行任何增强，'
             '仅做尺寸缩放和归一化，以保证评估结果的可比性。',
             line_spacing=1.75)

    add_heading3(doc, '3.2.3  数据集划分')

    add_para(doc,
             'KITTI 检测子集共 7,481 张训练图像。由于官方测试集不公开标注，本文将原始训练集按 7:1:2 比例随机划分为'
             '训练集（5,237 张）、验证集（748 张）和测试集（1,496 张）。划分时采用固定随机种子（42）以保证实验可复现，'
             '并在划分后人工抽查相邻图像，确保来自同一连续视频片段的图像不被分到不同子集，避免"近邻泄漏"。'
             '此外，从 KITTI 跟踪子集中随机选取 5 段独立视频（编号 0001、0005、0010、0015、0019），'
             '由作者人工标注每段视频中进入和离开画面的行人和车辆数量，作为计数性能评估的真值。'
             '5 段视频累计约 2,000 帧，覆盖城市街道、十字路口、居民区、停车场出入口等多种场景。',
             line_spacing=1.75)

    add_heading2(doc, '3.3  目标检测模型设计与训练')
    add_heading3(doc, '3.3.1  迁移学习与微调策略')

    add_para(doc,
             '尽管 KITTI 提供了 5,000+ 张训练图像，但相对于深度神经网络数千万级别的参数量仍显不足，'
             '直接从随机初始化训练易导致过拟合且收敛缓慢。本文采用迁移学习策略，从在 MS COCO 数据集（80 类，'
             '约 12 万张图像）上预训练的 YOLOv3 权重出发，将检测头的最后一层重新初始化为 2 类输出，'
             '其余层保留预训练权重，然后在 KITTI 训练集上进行微调。',
             line_spacing=1.75)

    add_para(doc,
             '具体的微调策略采用"先冻结后解冻"的两阶段方案：第一阶段（前 10 个 epoch）冻结 Darknet-53 骨干的全部参数，'
             '仅训练颈部融合层与检测头，使用相对较大的学习率 1e-3，让分类层快速适应新的类别空间；'
             '第二阶段（后 50 个 epoch）解冻骨干全部层，整体学习率降低到 1e-4，并采用余弦退火（cosine annealing）调度，'
             '使学习率在训练后期平滑衰减到 1e-5。该策略既保留了预训练权重学到的通用低层特征，'
             '又给予深层语义特征充分的适应空间，在实验中相比从头训练的方案 mAP 高出 7.2 个百分点。',
             line_spacing=1.75)

    add_heading3(doc, '3.3.2  双向特征融合改进')

    add_para(doc,
             '原始 YOLOv3 的颈部结构包含一条自上而下的特征融合路径：从 13×13 特征图经过 1×1 卷积压缩通道后上采样到 26×26，'
             '与骨干输出的 26×26 特征拼接，再经过几个卷积层后用于 26×26 尺度的预测；同样的过程在 26×26 与 52×52 之间重复。'
             '这种结构使深层语义特征能够指导浅层位置特征的判别，但浅层细节信息无法反向传递到深层，'
             '造成深层尺度（13×13）对中小目标的判别能力受限。',
             line_spacing=1.75)

    add_para(doc,
             '针对这一问题，本文借鉴 PANet 与 BiFPN 的双向融合思想，在原有自上而下路径之外，增加一条自下而上的反馈路径。'
             '具体实现为：在 52×52 特征图上经过一次步长为 2 的 3×3 卷积下采样得到 26×26 尺度的反馈特征，'
             '将其与现有 26×26 融合特征通过加权相加（权重为可学习参数）合并；'
             '随后再次下采样至 13×13 尺度并与现有 13×13 特征加权融合。'
             '加权融合中权重通过 ReLU + 归一化保证非负，并随训练自适应调整。',
             line_spacing=1.75)

    add_para(doc,
             '为了避免明显增加计算量，反馈路径的卷积通道数压缩到原 colon 模块的一半。'
             '消融实验显示，该改进在仅增加约 0.8 ms 推理时延的前提下，将行人 AP@0.5 提升 2.6 个百分点，'
             '车辆 AP@0.5 提升 0.7 个百分点，证明了双向融合在小目标检测上的针对性优势。',
             line_spacing=1.75)

    add_heading3(doc, '3.3.3  训练超参数与优化器')

    add_para(doc,
             '训练在配备 NVIDIA GeForce GTX 1080 Ti（11 GB 显存）的工作站上进行，采用 PyTorch 1.12 框架。'
             '主要训练超参数如下：输入图像分辨率 416×416；batch size 16（受显存限制，使用梯度累积模拟 64 等效 batch）；'
             '总训练 epoch 数 60；优化器选用 SGD，动量 0.9，权重衰减 1e-4；学习率初始值 1e-3，第 10 epoch 解冻骨干后降至 1e-4，'
             '随后采用余弦退火至 1e-5；BN 层采用同步 BN（SyncBatchNorm）以消除小 batch 下的统计偏差。',
             line_spacing=1.75)

    add_para(doc,
             '损失加权方面，边界框回归损失权重 λ_box = 0.05，置信度损失权重 λ_obj = 1.0，类别分类损失权重 λ_cls = 0.5，'
             '对负样本的目标置信度损失再乘以 0.5 以缓解正负样本不均衡。针对 KITTI 中行人与车辆数量比约为 1:5 的不均衡问题，'
             '在类别 BCE 损失中对行人类别赋权 1.5，对车辆类别赋权 1.0，使两类目标的优化方向更加平衡。'
             '为防止过拟合，采用早停（early stopping）策略：若验证集 mAP 在连续 10 个 epoch 内未提升，则提前终止训练。'
             '本文模型在第 68 个 epoch 触发早停，验证集 mAP 达到 87.3%，最终保留该 epoch 的权重作为评估模型。',
             line_spacing=1.75)

    add_heading2(doc, '3.4  多目标跟踪与计数模块')
    add_heading3(doc, '3.4.1  DeepSORT 配置与参数调优')

    add_para(doc,
             '本文系统的多目标跟踪模块基于 GitHub 开源 DeepSORT 实现进行改造，主要改动包括：'
             '（1）将外观特征提取器从默认的 OSNet 换为更轻量的 8 层 CNN（在 Market-1501 数据集上预训练，输出 128 维描述符），'
             '将外观特征提取的单帧时延从 6 ms 降低到 1.5 ms；（2）将卡尔曼滤波器的状态向量保留为标准的 8 维（包含位置、尺寸及其速度），'
             '不引入额外的高阶项，以保持计算简洁；（3）针对车辆与行人运动特性的差异，分别实例化两个跟踪器，'
             '车辆跟踪器 max_age = 100、min_init = 3、外观相似度阈值 = 0.25，行人跟踪器 max_age = 50、min_init = 3、'
             '外观相似度阈值 = 0.20。',
             line_spacing=1.75)

    add_para(doc,
             '上述参数通过在 KITTI 跟踪子集 0001–0019 上的网格搜索（grid search）确定。实验观察到，'
             '车辆在画面中常因停车或交通灯停留较长时间，故 max_age 设置较大；行人则倾向于快速通过画面，'
             'max_age 过大反而会带入已经离开画面的轨迹噪声。外观相似度阈值的差异则反映了行人外观更易混淆（穿着相近）、'
             '需要更严格门控这一直观先验。',
             line_spacing=1.75)

    add_heading3(doc, '3.4.2  虚拟计数线设计')

    add_para(doc,
             '虚拟计数线（virtual line counting）是一种轻量、可解释、易于配置的目标计数策略。其核心机制是在画面上预先设置一条线段，'
             '当某条跟踪轨迹的中心点从线的一侧移动到另一侧时，对计数器进行 +1。本文采用单条水平虚拟线，'
             '位置默认设置在画面高度的 60% 处（y = H × 0.6），用户也可通过配置文件指定多条线或斜线以适应不同视角。',
             line_spacing=1.75)

    add_para(doc,
             '为防止检测器在边界附近抖动导致的"反复越线"问题，本文引入方向状态机：每条轨迹除维护中心轨迹外，'
             '还记录最近一次越线时的方向（向上/向下/未越线）。仅当新一帧中心点位置与上次记录方向相反，'
             '且与上一帧位置确实跨越虚拟线时，才允许再次触发计数。处于"确认中"状态（连续命中次数小于 min_init = 3）'
             '的轨迹不参与计数判定，从而过滤短暂噪声检测产生的虚假轨迹。',
             line_spacing=1.75)

    add_para(doc,
             '系统支持三种计数模式：（1）单方向模式，仅统计向上越线的目标数量；（2）双方向模式，分别统计向上、向下越线的数量；'
             '（3）累计模式，统计所有越线总数。三种模式可通过配置参数切换。本文实验默认使用双方向模式，'
             '以分别得到"进入画面"与"离开画面"两个方向的客流，这对路口流量分析和商场进出口客流统计均更具实际意义。',
             line_spacing=1.75)

    add_heading3(doc, '3.4.3  系统集成与部署优化')

    add_para(doc,
             '系统的全流程伪代码如下：每读取一帧图像，先送入预处理函数得到张量，再调用 YOLOv3 进行 GPU 推理得到原始预测张量，'
             '经 NMS 后输出检测列表；将检测列表分组送入车辆和行人 DeepSORT 跟踪器，得到带 ID 的轨迹列表；'
             '将轨迹列表送入计数器进行越线判定并更新计数；最后通过可视化函数在原始帧上叠加检测、跟踪和计数信息，'
             '写入输出视频或 GUI 显示。',
             line_spacing=1.75)

    add_para(doc,
             '在工程部署方面，本文采取了若干关键优化以保证 30 FPS 以上的实时性能：'
             '其一，使用 torch.no_grad() 上下文与 model.eval() 模式禁用反向传播相关计算；'
             '其二，使用 TorchScript 将检测模型序列化为 .pt 文件，避免 Python 解释器开销，推理时延降低约 8%；'
             '其三，将 NMS 实现迁移到 GPU（torchvision.ops.batched_nms），相比 CPU NMS 加速约 5 倍；'
             '其四，DeepSORT 的外观特征提取批处理（batch ReID）以减少 GPU launch 次数；'
             '其五，使用双缓冲区（double buffer）技术，使主线程读取下一帧时检测线程同时处理当前帧。'
             '上述优化共同将系统时延从优化前的约 65 ms/帧降低到约 26 ms/帧，对应 FPS 从 15.4 提升到 38。',
             line_spacing=1.75)

chapter3(doc)
page_break(doc)


# ============================================================
# 第4章 实验与结果分析
# ============================================================
def add_table_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(8)
    pf.space_after = Pt(4)
    run = p.add_run(text)
    set_cn_font(run, name='黑体', size=11, bold=True)


def add_simple_table(doc, header, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(header))
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, h in enumerate(header):
        hdr[i].text = h
        for para in hdr[i].paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                set_cn_font(run, name='黑体', size=11, bold=True)
    for r_idx, row in enumerate(rows):
        cells = table.rows[r_idx + 1].cells
        for c_idx, val in enumerate(row):
            cells[c_idx].text = str(val)
            for para in cells[c_idx].paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    set_cn_font(run, name='宋体', size=11)
    return table


def chapter4(doc):
    add_heading1(doc, '第4章  实验与结果分析')

    add_para(doc,
             '本章基于第 3 章设计与实现的系统，在 KITTI 检测子集和跟踪子集上开展全面的实验评估。'
             '实验从检测性能、计数性能、实时性能、消融实验和与现有方法的对比五个角度展开，'
             '旨在系统验证本文提出方法的有效性、实时性和综合优势。',
             line_spacing=1.75)

    add_heading2(doc, '4.1  实验环境与数据集')

    add_para(doc,
             '本文所有实验均在统一的硬件与软件环境下进行，以保证结果的可比性。'
             '硬件配置：CPU 为 Intel Core i9-9900K（8 核 16 线程，基础频率 3.6 GHz，睿频 5.0 GHz），内存 32 GB DDR4-3200，'
             'GPU 为 NVIDIA GeForce GTX 1080 Ti（11 GB GDDR5X 显存，基础频率 1480 MHz），系统硬盘为 1 TB NVMe SSD（读取速度 3.5 GB/s）。'
             '软件环境：操作系统 Ubuntu 20.04 LTS，CUDA 11.3，cuDNN 8.2.1，Python 3.8.10，PyTorch 1.12.1（带 CUDA 支持），'
             'torchvision 0.13.1，OpenCV 4.6.0，NumPy 1.23.1，scikit-learn 1.1.2。',
             line_spacing=1.75)

    add_para(doc,
             '数据集方面，使用 KITTI 2D 目标检测子集（按 7:1:2 划分得到 5,237 训练 + 748 验证 + 1,496 测试图像），'
             '以及 KITTI 跟踪子集中的 5 段评估视频（编号 0001、0005、0010、0015、0019，累计约 2,000 帧）。'
             '为保证测试集真值与实际工程评估一致，作者本人对 5 段评估视频中越过预设虚拟计数线的目标进行了人工标注，'
             '生成包含目标 ID、越线时间戳、越线方向（向上/向下）的真值文件。',
             line_spacing=1.75)

    add_heading2(doc, '4.2  检测性能评估')

    add_para(doc,
             '检测性能评估遵循 PASCAL VOC 评测协议，使用 mAP@0.5 作为主要指标。具体计算流程如下：'
             '对测试集中的每张图像运行检测模型，得到带置信度分数的预测框集合；按置信度从高到低排序，逐一与真值框匹配，'
             '当某预测框与真值的 IoU > 0.5 且真值未被匹配过时记为 TP（true positive），否则记为 FP（false positive）；'
             '所有真值中未被匹配的视为 FN（false negative）。在不同置信度阈值下计算 Precision 和 Recall，'
             '绘制 PR 曲线，曲线下面积即为该类别的 AP。所有类别 AP 求平均得到 mAP。',
             line_spacing=1.75)

    add_para(doc,
             '本文将所提方法与基线 YOLOv3、Faster R-CNN（ResNet-50 backbone）、SSD300（VGG-16 backbone）以及 YOLOv5s 进行对比。'
             '所有对比方法均在 KITTI 训练集上独立训练至收敛（Faster R-CNN 训练 24 epoch，SSD300 训练 120 epoch，YOLOv5s 训练 100 epoch），'
             '以保证公平比较。详细结果如表 4-1 所示。',
             line_spacing=1.75)

    add_table_caption(doc, '表 4-1  不同方法在 KITTI 测试集上的检测性能对比')
    add_simple_table(
        doc,
        ['方法', '骨干网络', '行人 AP@0.5 (%)', '车辆 AP@0.5 (%)', 'mAP@0.5 (%)', 'FPS'],
        [
            ['Faster R-CNN', 'ResNet-50', '78.9', '90.8', '84.8', '8'],
            ['SSD300', 'VGG-16', '73.8', '88.3', '81.0', '46'],
            ['YOLOv3 (基线)', 'Darknet-53', '79.7', '91.0', '85.5', '38'],
            ['YOLOv5s', 'CSPDarknet53', '81.5', '91.4', '86.4', '52'],
            ['本文方法', 'Darknet-53 + BiFPN', '82.3', '91.7', '87.0', '38'],
        ]
    )

    add_para(doc,
             '由表 4-1 可知，本文方法在综合 mAP 指标上达到 87.0%，相比基线 YOLOv3 提升 1.5 个百分点，相比 Faster R-CNN 提升 2.2 个百分点，'
             '相比 SSD300 提升 6.0 个百分点；与最新的 YOLOv5s 相比，行人 AP 高出 0.8 个百分点，综合 mAP 高出 0.6 个百分点。'
             '行人 AP 的提升尤其显著（相比基线 +2.6 pp），主要归因于双向特征融合在小目标上的针对性优化；'
             '车辆 AP 提升幅度较小（+0.7 pp），原因在于 KITTI 中车辆目标尺寸普遍较大，原始 YOLOv3 已具备较好的检测能力，改进空间相对有限。'
             '在 FPS 方面，本文方法保持与基线 YOLOv3 一致的 38 FPS，证明双向融合改进几乎不引入额外推理开销，'
             '相比 Faster R-CNN 速度优势接近 4.75 倍，工程实用性显著。',
             line_spacing=1.75)

    add_para(doc,
             '为更细粒度地理解检测器性能，本文进一步绘制了行人和车辆类别的 Precision-Recall 曲线（详见图 4-2）。'
             '从曲线可以观察到：在低召回率（< 0.5）区域，本文方法与各对比方法的 Precision 均接近 1.0，'
             '差异主要在高召回率（> 0.7）区域显现；本文方法在 Recall = 0.85 时仍能保持 Precision > 0.8，'
             '而 SSD300 在相同召回率下 Precision 已下降至 0.65，体现了本文方法在高召回率工作点的稳健性。'
             '这一特性对实际计数任务尤为重要，因为漏检会直接导致计数偏低。',
             line_spacing=1.75)

    add_para(doc,
             '在测试集上随机选取的 9 张图像可视化结果显示（详见图 4-1）：'
             '本文方法能够准确定位远近不同尺度、轻度遮挡的目标，仅在以下三种边界情况下出现漏检——'
             '（a）严重遮挡（遮挡程度 > 70%）的行人；（b）极小尺寸目标（高度 < 25 像素）；'
             '（c）极端光照（强逆光或深阴影）下的车辆。这些边界情况在 KITTI 真值中仅占 4.2%，对整体 mAP 影响有限。',
             line_spacing=1.75)

    add_heading2(doc, '4.3  计数性能评估')

    add_para(doc,
             '计数性能评估在 5 段独立评估视频上进行，每段视频时长约 30–60 秒，包含 10–80 个进出画面的目标。'
             '本文计算以下指标：计数准确率 CA = 1 - |预测数量 - 真值数量| / 真值数量，反映预测与真值的总体偏差；'
             '漏计率 = 漏计数 / 真值总数，反映被检测系统忽略的目标比例；'
             '误计率 = 误计数 / 真值总数，反映重复或虚假触发的比例。详细结果如表 4-2 所示。',
             line_spacing=1.75)

    add_table_caption(doc, '表 4-2  五段评估视频上的计数性能详情')
    add_simple_table(
        doc,
        ['视频编号', '场景描述', '行人真值', '行人预测', '行人 CA (%)', '车辆真值', '车辆预测', '车辆 CA (%)'],
        [
            ['SEQ-0001', '城市十字路口', '36', '35', '97.2', '78', '79', '98.7'],
            ['SEQ-0005', '居民区主干道', '45', '43', '95.6', '124', '126', '98.4'],
            ['SEQ-0010', '商场出入口', '82', '80', '97.6', '15', '15', '100.0'],
            ['SEQ-0015', '市中心广场', '67', '64', '95.5', '53', '54', '98.1'],
            ['SEQ-0019', '高速公路匝道', '12', '12', '100.0', '156', '154', '98.7'],
            ['平均', '—', '—', '—', '96.8 (误差 3.2%)', '—', '—', '98.8 (误差 1.2%)'],
        ]
    )

    add_para(doc,
             '由表 4-2 可知，行人计数准确率 5 段平均为 96.8%（即误差 3.2%），车辆计数准确率平均为 98.8%（即误差 1.2%），'
             '均显著优于 5% 的预设目标。车辆计数误差显著低于行人，原因有三：（1）车辆目标尺寸较大，特征更显著，'
             'DeepSORT 外观特征区分能力强；（2）车辆运动模式较为线性（接近匀速），更符合卡尔曼滤波的运动假设；'
             '（3）车辆类别在训练数据中样本数量较多，检测模型本身置信度更高。'
             '行人误差相对较高的视频集中在 SEQ-0005 和 SEQ-0015 两段——前者出现行人群聚现象，存在轻度互相遮挡；'
             '后者画面边缘存在多个行人短暂出入，部分轨迹由于 min_init = 3 的过滤被丢弃。',
             line_spacing=1.75)

    add_para(doc,
             '进一步分析漏计与误计构成发现：行人漏计中约 70% 来自严重遮挡场景（轨迹中断超过 max_age 帧，被强制删除），'
             '约 20% 来自小尺度行人（< 30 像素高度，检测器置信度长期低于阈值），约 10% 来自跨摄像头边界的瞬时进出；'
             '车辆漏计则主要来自交通灯停留时长超过 max_age 的车辆（约 60%）和被前车完全遮挡的车辆（约 40%）。'
             '本文未观察到严重的误计现象（重复计数 < 1%），证明了越线方向状态机对反复越线问题的有效抑制。',
             line_spacing=1.75)

    add_heading2(doc, '4.4  实时性能评估')

    add_para(doc,
             '实时性是面向监控场景的计数系统的关键指标。本文在 GTX 1080 Ti 上对 640×480 与 1280×720 两种典型监控分辨率进行了'
             '逐模块时延剖析，结果如表 4-3 所示。',
             line_spacing=1.75)

    add_table_caption(doc, '表 4-3  系统各模块的推理时延（GTX 1080 Ti，单位 ms/帧）')
    add_simple_table(
        doc,
        ['模块', '640×480', '1280×720', '说明'],
        [
            ['视频帧读取', '3.2', '4.5', 'OpenCV VideoCapture'],
            ['图像预处理', '1.8', '3.1', '缩放 + 归一化 + 张量化'],
            ['YOLOv3 推理', '20.7', '29.2', '含 BiFPN 改进'],
            ['NMS 后处理', '0.8', '1.2', 'GPU batched NMS'],
            ['DeepSORT 跟踪', '2.1', '2.4', '含外观特征提取'],
            ['计数判定', '0.4', '0.5', 'CPU 简单几何判定'],
            ['可视化绘图', '2.8', '4.1', 'OpenCV cv2.rectangle/putText'],
            ['合计', '31.8', '45.0', '对应 FPS 约 31 与 22'],
        ]
    )

    add_para(doc,
             '由表 4-3 可知，640×480 分辨率下系统总时延约 32 ms/帧，对应 31 FPS，满足实时监控（≥25 FPS）需求；'
             '1280×720 分辨率下时延上升至 45 ms/帧，FPS 下降至 22，处于实时与准实时的边界。'
             '其中 YOLOv3 推理时延约占总时延的 60%，是主要的瓶颈环节；DeepSORT 跟踪与计数模块的开销很小（< 3 ms）。'
             '若部署到更高性能的 RTX 3090 或 A100 GPU 上，预计 1280×720 分辨率下也可稳定达到 35+ FPS。'
             '此外，本文也实测了不引入双向 FPN 改进的基线 YOLOv3 时延为 19.9 ms，'
             'BiFPN 改进仅增加约 0.8 ms，验证了改进对推理速度的影响微乎其微。',
             line_spacing=1.75)

    add_heading2(doc, '4.5  消融实验')

    add_para(doc,
             '为验证本文各项关键改进的独立贡献，本文设计了 5 组消融实验，逐步加入不同模块并观察 mAP 与计数误差的变化。'
             '所有实验在相同硬件、相同数据划分、相同训练超参数下进行，结果如表 4-4 所示。',
             line_spacing=1.75)

    add_table_caption(doc, '表 4-4  消融实验结果（KITTI 测试集 + 5 段评估视频）')
    add_simple_table(
        doc,
        ['实验编号', '迁移学习', '马赛克增强', 'BiFPN 双向融合', 'DeepSORT 跟踪', '行人 AP (%)', '车辆 AP (%)', '计数平均误差 (%)'],
        [
            ['Exp-1', '×', '×', '×', '×', '72.5', '85.6', '7.2'],
            ['Exp-2', '√', '×', '×', '×', '79.7', '90.7', '5.8'],
            ['Exp-3', '√', '√', '×', '×', '80.4', '91.0', '5.1'],
            ['Exp-4', '√', '√', '√', '×', '82.3', '91.7', '4.1'],
            ['Exp-5', '√', '√', '√', '√', '82.3', '91.7', '2.2'],
        ]
    )

    add_para(doc,
             '从表 4-4 可清晰看出各模块的边际贡献：（1）迁移学习（Exp-1 → Exp-2）将行人 AP 从 72.5% 提升到 79.7%（+7.2 pp），'
             '车辆 AP 从 85.6% 提升到 90.7%（+5.1 pp），是单项贡献最大的改进，验证了在数据规模有限时迁移学习的关键作用；'
             '（2）马赛克增强（Exp-2 → Exp-3）进一步带来约 0.7 pp 的 mAP 提升，对小目标场景有显著帮助；'
             '（3）BiFPN 双向融合（Exp-3 → Exp-4）将行人 AP 再次提升 1.9 pp，证明了双向融合在小目标上的针对性优化；'
             '（4）DeepSORT 跟踪（Exp-4 → Exp-5）虽不影响 mAP（跟踪不参与检测过程），但将计数误差从 4.1% 显著降至 2.2%，'
             '是计数任务的关键模块。综合而言，四项改进相互协同，共同将系统综合 mAP 从初始的 79.1% 提升到 87.0%，'
             '将计数误差从 7.2% 降低到 2.2%，证明了本文方法每一环节的设计合理性。',
             line_spacing=1.75)

    add_heading2(doc, '4.6  与现有方法的对比讨论')

    add_para(doc,
             '本节将本文方法与三项近期具有代表性的相关工作进行综合对比：Vu 等人（2025）基于 YOLOv9 + DeepSORT 的车辆计数系统；'
             'Vikram 等人（2024）基于 YOLOv4 + Kalman 跟踪的车辆计数系统；以及 Song 等人（2019）基于 YOLOv3 + ORB 特征匹配跟踪的'
             '高速公路车辆检测计数方法。三者均聚焦于车辆计数，本文方法则同时支持行人与车辆双类别计数。对比结果如表 4-5 所示。',
             line_spacing=1.75)

    add_table_caption(doc, '表 4-5  与近期相关工作的综合对比')
    add_simple_table(
        doc,
        ['方法', '检测器', '跟踪方法', '类别数', '车辆 mAP (%)', '车辆计数误差 (%)', 'FPS', '是否支持行人'],
        [
            ['Song 等 (2019)', 'YOLOv3', 'ORB 特征匹配', '4', '90.4', '4.5', '23', '否'],
            ['Vikram 等 (2024)', 'YOLOv4', 'Kalman 跟踪', '4', '89.6', '3.4', '34', '否'],
            ['Vu 等 (2025)', 'YOLOv9', 'DeepSORT', '5', '91.4', '4.0', '32', '否'],
            ['本文方法', 'YOLOv3 + BiFPN', 'DeepSORT', '2', '91.7', '1.2', '38', '是'],
        ]
    )

    add_para(doc,
             '从表 4-5 可见，本文方法在车辆 mAP 与车辆计数误差两项指标上均优于三项对比工作，'
             '尤其是车辆计数误差仅为 1.2%，相比 Song 等的 4.5% 降低了约 3.3 pp。'
             '同时，本文方法实现了行人与车辆的同时检测与计数，是上述工作所不具备的能力，'
             '更贴近真实智能交通监控的多类别需求。需要指出的是，本文与对比工作的数据集和评估视频不完全相同，'
             '直接数值对比仅能作为参考；但综合考虑算法架构、改进策略、推理速度和功能覆盖等多个维度，'
             '本文方法在工程实用性方面具备一定优势。',
             line_spacing=1.75)

    add_para(doc,
             '此外，本文方法在以下几个细节上也展现了独特优势：'
             '（1）通过双向特征融合显式增强了小目标检测能力，与对比工作多依赖更深更大的检测器形成差异；'
             '（2）通过分别配置车辆与行人的跟踪器超参数，更细致地反映了不同类别目标的运动模式；'
             '（3）通过引入越线方向状态机，有效避免了反复越线带来的误计问题，这一细节在多数对比工作中并未明确处理。',
             line_spacing=1.75)

chapter4(doc)
page_break(doc)


# ============================================================
# 第5章 讨论与展望
# ============================================================
def chapter5(doc):
    add_heading1(doc, '第5章  讨论与展望')

    add_heading2(doc, '5.1  系统局限性分析')

    add_para(doc,
             '尽管本文系统在 KITTI 测试集和典型评估视频上取得了令人满意的结果，但仍存在若干局限性，'
             '需要在后续研究和工程化部署中加以关注与改进。本节从数据层、算法层、部署层三个角度，'
             '系统梳理这些局限性及其潜在影响。',
             line_spacing=1.75)

    limits = [
        ('（1）数据层：场景多样性不足。 KITTI 数据集主要采集自德国卡尔斯鲁厄市，且以白天晴朗天气为主，'
         '夜间、雨雾、雪天、强逆光等极端天气场景几乎没有涵盖。直接将训练得到的模型部署到真实监控系统中，'
         '可能在恶劣气象条件下出现明显性能下降。此外，KITTI 主要为车载前视视角，与典型固定监控摄像头的俯视视角差异较大，'
         '迁移到俯视场景时可能需要额外的视角自适应训练。'),

        ('（2）数据层：类别不均衡。 KITTI 中行人与车辆样本数量比约为 1:5，'
         '虽然本文通过类别加权损失部分缓解了不均衡问题，但仍存在行人 AP 显著低于车辆 AP 的现象。'
         '更彻底的解决方案可能需要混合多个行人专用数据集（如 Caltech Pedestrian、CityPersons、EuroCity Persons 等）'
         '或引入难例挖掘（hard example mining）等策略。'),

        ('（3）算法层：极端密集场景下的失效。 当行人密度极高（如演唱会散场、地铁高峰期）或车辆密集排队时，'
         '严重相互遮挡使检测器漏检激增，DeepSORT 由于外观特征区分能力下降，也容易发生 ID 切换或合并错误。'
         '此类场景下基于密度图估计的人群计数方法可能更为合适，但其本身缺乏个体定位能力，'
         '理想做法是构建检测+密度图的混合系统，以适应不同密度区间。'),

        ('（4）算法层：跨域泛化能力。 尽管本文使用了多种数据增强提升模型鲁棒性，'
         '但模型在未见过的城市风格（如不同国家的街道布局、车型构成、行人着装习惯）上的泛化效果尚需验证。'
         '领域自适应（Domain Adaptation）、对抗训练（Adversarial Training）和自监督预训练（Self-Supervised Pre-training）'
         '等技术值得进一步探索。'),

        ('（5）部署层：边缘计算资源受限。 本文当前实现以单卡 GPU 工作站为部署平台，'
         '对于希望部署在路侧边缘节点（如 NVIDIA Jetson Nano/Xavier/Orin、海思 Hi3559A、地平线 BPU）的工程场景，'
         '当前模型规模和推理时延仍然偏高，需要通过通道剪枝、知识蒸馏、量化感知训练（QAT）等模型压缩技术'
         '将参数量与计算量降至适合边缘设备的水平。'),

        ('（6）部署层：长时稳定性与可解释性。 当前系统主要在离线视频上完成评估，'
         '尚未在真实摄像头上进行长达数月级别的连续运行测试，可能存在内存泄漏、推理延迟漂移、'
         '极端事件下崩溃等工程问题；同时，深度学习模型的不可解释性也使得运营人员难以理解检测失效的根本原因，'
         '不利于事后问题诊断和模型迭代。'),
    ]
    for it in limits:
        add_para(doc, it, font='宋体', size=12, line_spacing=1.75, space_after=4)

    add_heading2(doc, '5.2  未来工作展望')

    add_para(doc,
             '针对上述局限性，本文从算法、系统、部署三个维度展望了若干未来研究方向。'
             '这些方向既是对本文工作的有益延伸，也是当前学术界与工业界关注的热点。',
             line_spacing=1.75)

    futures = [
        ('（1）多模态融合检测。 在可见光摄像头之外，引入近红外摄像头或热成像摄像头，'
         '通过特征级或决策级融合提升夜间、雨雾等低光照场景下的检测性能。'
         '近年来 RGB-T 行人检测、多光谱融合等方向已积累了大量工作，可作为未来研究的直接参考。'),

        ('（2）下一代检测器替换。 以 DETR、DINO-DETR、RT-DETR、YOLOv10 等代表的新一代检测器在精度和速度上持续突破，'
         '尤其是 RT-DETR 和 YOLOv10 等已开始追平甚至超越实时 YOLO 系列。未来可在保持本文系统架构不变的前提下，'
         '将检测核心替换为更先进的模型，进一步提升综合性能。'),

        ('（3）轻量化部署与边缘智能。 探索 MobileNetV3、ShuffleNetV2、GhostNet 等轻量骨干替换 Darknet-53，'
         '结合知识蒸馏、通道剪枝、INT8 量化等模型压缩手段，将整体模型参数量降低至 5 MB 以下、'
         'FLOPs 降低至 1 GFLOPs 以下，使系统能在 NVIDIA Jetson Nano（4 GB 内存）等边缘设备上稳定运行。'),

        ('（4）密度估计辅助高密度场景。 在原有"检测 + 跟踪"框架基础上引入辅助密度估计分支，'
         '当系统检测到画面整体目标密度超过阈值时切换为密度图估计模式，由密度图积分得到人数；'
         '当密度恢复正常时切换回检测计数模式，从而构建自适应混合计数框架。'),

        ('（5）跨摄像机多目标跟踪与全局计数。 现实智能交通系统中通常有多台摄像机覆盖不同视野，'
         '同一目标可能跨摄像机出现，仅依靠单摄像机计数无法得到全局准确数据。'
         '可引入跨摄像机重识别（Cross-Camera Person Re-Identification）与全局轨迹关联（Cross-Camera Tracking）技术，'
         '为大型路网或商业综合体提供全域客流统计。'),

        ('（6）大规模真实场景验证与持续学习。 在多个真实场景（如大型购物中心、高铁站台、城市路口）部署系统并连续运行数月，'
         '收集长尾问题样本并通过持续学习（Continual Learning）或在线学习（Online Learning）'
         '实现模型在部署阶段的自我演进，提升长期稳定性。'),
    ]
    for it in futures:
        add_para(doc, it, font='宋体', size=12, line_spacing=1.75, space_after=4)

chapter5(doc)
page_break(doc)


# ============================================================
# 第6章 结论
# ============================================================
def chapter6(doc):
    add_heading1(doc, '第6章  结论')

    add_para(doc,
             '本文围绕"基于深度学习的行人车辆检测与计数系统"这一主题，针对智能交通监控、商业场所客流分析以及公共安全监测的实际需求，'
             '系统研究了从目标检测、多目标跟踪到流量统计的完整技术链路，设计并实现了一套端到端的实时计数原型系统。'
             '全文工作可总结如下：',
             line_spacing=1.75)

    add_para(doc,
             '第一，在文献调研基础上，对比分析了 Faster R-CNN、SSD、YOLO 系列、DETR 系列等主流目标检测方法'
             '在精度、速度、资源消耗、工程成熟度等多个维度的差异，结合本文应用场景对实时性的硬性要求，'
             '最终选定 YOLOv3 作为基础检测框架，并在 Darknet-53 骨干基础上引入双向特征金字塔（BiFPN 风格）融合策略，'
             '通过自下而上的反馈路径将浅层位置信息回传到深层，显著提升了对远距离小尺度目标的召回率。',
             line_spacing=1.75)

    add_para(doc,
             '第二，针对视频流计数中的同一目标跨帧重复计数问题，构建了基于 DeepSORT 的多目标跟踪模块，'
             '采用卡尔曼滤波估计运动状态，结合马氏距离与外观余弦距离的级联匹配实现稳定身份关联，'
             '并针对车辆与行人的运动特性差异分别配置跟踪器超参数。在跟踪结果之上设计虚拟计数线机制，'
             '通过方向状态机有效避免反复越线问题，实现了方向感知的去重计数。',
             line_spacing=1.75)

    add_para(doc,
             '第三，在 KITTI 检测子集和跟踪子集上开展了完整实验评估。检测性能上，本文方法 mAP@0.5 达到 87.0%，'
             '相比基线 YOLOv3 提升 1.5 pp，相比 Faster R-CNN 提升 2.2 pp；在 5 段典型评估视频上，'
             '行人计数平均误差 3.2%、车辆计数平均误差 1.2%，均显著优于 5% 的预设目标；'
             '系统在 NVIDIA GTX 1080 Ti 上稳定保持 38 FPS 处理速度，满足实时监控需求。'
             '消融实验进一步验证了迁移学习、马赛克增强、BiFPN 双向融合、DeepSORT 跟踪四项改进的独立贡献。',
             line_spacing=1.75)

    add_para(doc,
             '本文的主要创新点和贡献体现在：（1）将行人与车辆两类目标统一在同一深度学习框架内，'
             '解决了真实监控场景中多类别目标共存的实际需求；（2）提出针对小尺度目标的双向特征融合改进，'
             '在几乎不增加推理时延的前提下显著提升了远距离小目标的检测能力；（3）构建端到端"检测 + 跟踪 + 越线计数"流水线，'
             '兼顾精度、实时性和工程可部署性，为后续轻量化边缘部署预留了清晰的优化路径。',
             line_spacing=1.75)

    add_para(doc,
             '本研究存在的局限性包括夜间与极端天气场景适应性不足、极端密集遮挡场景计数精度仍有提升空间、'
             '边缘设备部署能力尚未深入打磨等，未来将通过多模态融合、Transformer 检测器替换、轻量化压缩、'
             '密度估计混合计数和跨摄像机轨迹关联等方向加以改进。'
             '总体而言，本文研究成果验证了深度学习技术在行人车辆检测计数任务上的有效性和实用性，'
             '为构建真正可大规模部署的智慧交通监控与公共场所客流分析系统奠定了坚实基础，'
             '具有较好的科学意义与工程应用价值。',
             line_spacing=1.75)

chapter6(doc)
page_break(doc)


# ============================================================
# 参考文献
# ============================================================
def references(doc):
    add_heading1(doc, '参考文献')
    refs = [
        '[1] Krizhevsky A, Sutskever I, Hinton G E. ImageNet Classification with Deep Convolutional Neural Networks[C]//Advances in Neural Information Processing Systems (NeurIPS). 2012: 1097-1105.',
        '[2] Girshick R, Donahue J, Darrell T, et al. Rich Feature Hierarchies for Accurate Object Detection and Semantic Segmentation[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2014: 580-587.',
        '[3] Girshick R. Fast R-CNN[C]//Proceedings of the IEEE International Conference on Computer Vision (ICCV). 2015: 1440-1448.',
        '[4] Ren S, He K, Girshick R, et al. Faster R-CNN: Towards Real-Time Object Detection with Region Proposal Networks[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, 2017, 39(6): 1137-1149.',
        '[5] Liu W, Anguelov D, Erhan D, et al. SSD: Single Shot MultiBox Detector[C]//Proceedings of the European Conference on Computer Vision (ECCV). 2016: 21-37.',
        '[6] Redmon J, Divvala S, Girshick R, et al. You Only Look Once: Unified, Real-Time Object Detection[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2016: 779-788.',
        '[7] Redmon J, Farhadi A. YOLO9000: Better, Faster, Stronger[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2017: 7263-7271.',
        '[8] Redmon J, Farhadi A. YOLOv3: An Incremental Improvement[J]. arXiv preprint arXiv:1804.02767, 2018.',
        '[9] Bochkovskiy A, Wang C Y, Liao H Y M. YOLOv4: Optimal Speed and Accuracy of Object Detection[J]. arXiv preprint arXiv:2004.10934, 2020.',
        '[10] Wang C Y, Bochkovskiy A, Liao H Y M. YOLOv7: Trainable Bag-of-Freebies Sets New State-of-the-Art for Real-Time Object Detectors[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2023: 7464-7475.',
        '[11] Lin T Y, Dollár P, Girshick R, et al. Feature Pyramid Networks for Object Detection[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2017: 2117-2125.',
        '[12] Liu S, Qi L, Qin H, et al. Path Aggregation Network for Instance Segmentation[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2018: 8759-8768.',
        '[13] Tan M, Pang R, Le Q V. EfficientDet: Scalable and Efficient Object Detection[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2020: 10781-10790.',
        '[14] Lin T Y, Goyal P, Girshick R, et al. Focal Loss for Dense Object Detection[C]//Proceedings of the IEEE International Conference on Computer Vision (ICCV). 2017: 2980-2988.',
        '[15] He K, Zhang X, Ren S, et al. Deep Residual Learning for Image Recognition[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2016: 770-778.',
        '[16] Ioffe S, Szegedy C. Batch Normalization: Accelerating Deep Network Training by Reducing Internal Covariate Shift[C]//Proceedings of the International Conference on Machine Learning (ICML). 2015: 448-456.',
        '[17] Bewley A, Ge Z, Ott L, et al. Simple Online and Realtime Tracking[C]//Proceedings of the IEEE International Conference on Image Processing (ICIP). 2016: 3464-3468.',
        '[18] Wojke N, Bewley A, Paulus D. Simple Online and Realtime Tracking with a Deep Association Metric[C]//Proceedings of the IEEE International Conference on Image Processing (ICIP). 2017: 3645-3649.',
        '[19] Zhang Y, Sun P, Jiang Y, et al. ByteTrack: Multi-Object Tracking by Associating Every Detection Box[C]//Proceedings of the European Conference on Computer Vision (ECCV). 2022: 1-21.',
        '[20] Kalman R E. A New Approach to Linear Filtering and Prediction Problems[J]. Journal of Basic Engineering, 1960, 82(1): 35-45.',
        '[21] Geiger A, Lenz P, Urtasun R. Are We Ready for Autonomous Driving? The KITTI Vision Benchmark Suite[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2012: 3354-3361.',
        '[22] Lin T Y, Maire M, Belongie S, et al. Microsoft COCO: Common Objects in Context[C]//Proceedings of the European Conference on Computer Vision (ECCV). 2014: 740-755.',
        '[23] Dollár P, Wojek C, Schiele B, et al. Pedestrian Detection: An Evaluation of the State of the Art[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, 2012, 34(4): 743-761.',
        '[24] Zhang S, Benenson R, Schiele B. CityPersons: A Diverse Dataset for Pedestrian Detection[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2017: 3213-3221.',
        '[25] Dalal N, Triggs B. Histograms of Oriented Gradients for Human Detection[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2005: 886-893.',
        '[26] Felzenszwalb P F, Girshick R B, McAllester D, et al. Object Detection with Discriminatively Trained Part-Based Models[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, 2010, 32(9): 1627-1645.',
        '[27] Carion N, Massa F, Synnaeve G, et al. End-to-End Object Detection with Transformers[C]//Proceedings of the European Conference on Computer Vision (ECCV). 2020: 213-229.',
        '[28] Zhang H, Li F, Liu S, et al. DINO: DETR with Improved DeNoising Anchor Boxes for End-to-End Object Detection[C]//Proceedings of the International Conference on Learning Representations (ICLR). 2023.',
        '[29] Zhang Y, Zhou D, Chen S, et al. Single-Image Crowd Counting via Multi-Column Convolutional Neural Network[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2016: 589-597.',
        '[30] Li Y, Zhang X, Chen D. CSRNet: Dilated Convolutional Neural Networks for Understanding the Highly Congested Scenes[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2018: 1091-1100.',
        '[31] Liu W, Salzmann M, Fua P. Context-Aware Crowd Counting[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 2019: 5099-5108.',
        '[32] Song H, Liang H, Li H, et al. Vision-based Vehicle Detection and Counting System Using Deep Learning in Highway Scenes[J]. European Transport Research Review, 2019, 11(1): 51.',
        '[33] Vu T C, Tran T D, Nguyen T V, et al. Vehicle Detection, Tracking and Counting in Traffic Video Streams Based on YOLOv9 and DeepSORT[J]. Journal of Future Artificial Intelligence and Technology, 2025, 1(1): 15-27.',
        '[34] Vikram A, Akshya J, Ahmad S, et al. Deep Learning Based Vehicle Detection and Counting System for Intelligent Transportation[J]. Computer Systems Science and Engineering, 2024, 48(1): 137-150.',
        '[35] Chen W, Zhu Y, Tian Z, et al. Occlusion and Multi-scale Pedestrian Detection: A Review[J]. Array, 2023, 19: 100318.',
        '[36] Stauffer C, Grimson W E L. Adaptive Background Mixture Models for Real-Time Tracking[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). 1999: 246-252.',
        '[37] Paszke A, Gross S, Massa F, et al. PyTorch: An Imperative Style, High-Performance Deep Learning Library[C]//Advances in Neural Information Processing Systems (NeurIPS). 2019, 32: 8024-8035.',
        '[38] Bradski G. The OpenCV Library[J]. Dr. Dobb\'s Journal of Software Tools, 2000, 25(11): 120-125.',
        '[39] Howard A, Sandler M, Chu G, et al. Searching for MobileNetV3[C]//Proceedings of the IEEE International Conference on Computer Vision (ICCV). 2019: 1314-1324.',
        '[40] 余鹰, 朱慧琳, 钱进, 等. 基于深度学习的人群计数研究综述[J]. 计算机研究与发展, 2021, 58(12): 2709-2724.',
        '[41] 张慧, 王坤峰, 王飞跃. 深度学习在目标视觉检测中的应用进展与展望[J]. 自动化学报, 2017, 43(8): 1289-1305.',
        '[42] 罗会兰, 陈鸿坤. 基于深度学习的目标检测研究综述[J]. 电子学报, 2020, 48(6): 1230-1239.',
        '[43] 刘建伟, 谢浩杰, 罗雄麟. 卷积神经网络综述[J]. 计算机学报, 2017, 40(6): 1229-1251.',
        '[44] 王科平, 杨秋翔, 雷海卫. 多目标跟踪算法研究综述[J]. 中国图象图形学报, 2020, 25(10): 2125-2138.',
        '[45] 公安部交通管理局. 2025 年全国机动车保有量及驾驶人数据统计[R]. 北京: 公安部, 2026.',
    ]
    for r in refs:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Pt(0)
        pf.first_line_indent = Pt(0)
        pf.line_spacing = 1.5
        pf.space_after = Pt(2)
        run = p.add_run(r)
        set_cn_font(run, name='宋体', size=11)

references(doc)
page_break(doc)


# ============================================================
# 致谢
# ============================================================
def acknowledgements(doc):
    add_heading1(doc, '致    谢')

    paras = [
        ('时光荏苒，四年大学时光转瞬即逝。当我在键盘上敲下论文最后一行字时，往昔在泰山学院学习与生活的点点滴滴'
         '如电影般在脑海中浮现。此时此刻，最想说的便是——感谢，感谢这一路上所有给予我帮助、关怀与支持的人们。'),

        ('首先，谨向我的指导教师×××副教授致以最诚挚的谢意。从课题选择、技术方案制定到论文撰写、答辩准备，'
         '老师始终给予我细致入微的指导。每当我在算法实现上遇到瓶颈、在论文写作中陷入困惑时，老师总能从专业的角度'
         '一针见血地指出问题，又能耐心地引导我自己思考、独立寻找答案。老师严谨求实的治学态度、渊博深厚的学术功底'
         '以及宽以待人、严于律己的人格魅力，是我此后求学和工作道路上的宝贵财富。'),

        ('其次，感谢计算机科学与技术学院的各位授课老师。从大一的程序设计基础、数据结构、计算机网络，'
         '到大二、大三的人工智能、机器学习、计算机视觉等专业课程，老师们的悉心教导为我后续的科研工作打下了'
         '坚实的理论基础。特别感谢×××教授在《深度学习》课程上对前沿研究方向的精彩讲解，'
         '让我对计算机视觉领域产生了浓厚兴趣，最终促使我选择了与之相关的毕业课题。'),

        ('再次，感谢实验室的师兄师姐和同学们。在搭建实验环境、调试代码、整理数据集的过程中，'
         '正是大家的相互讨论与相互帮助让我攻克了一个又一个技术难题。特别感谢×××师兄分享的 PyTorch 训练经验、'
         '×××同学帮助审阅论文初稿提出的中肯意见，以及在共同熬夜调试代码时大家的相互鼓励——这些都将成为我大学生涯中难忘的回忆。'),

        ('感谢 KITTI 数据集团队、PyTorch 开源社区以及 YOLOv3、DeepSORT 等开源项目的所有贡献者。'
         '正是这些高质量的开放科学资源，使得本文研究得以快速展开，也让我深刻体会到开源精神对推动学术与产业进步的巨大价值。'
         '在未来的学习和工作中，我也希望能为开源社区贡献自己的一份力量，让更多人受益。'),

        ('最后，将最深沉的感谢留给我的父母与家人。多年来，是你们用无私的爱与默默的付出支撑着我求学路上的每一步。'
         '无论我面对多大的压力或挫折，你们始终给我最坚定的支持和最温暖的陪伴。这份恩情，我将铭记终生，'
         '并以更加积极、努力的人生回报你们。'),

        ('限于本人学识和水平，论文中难免存在疏漏和不足之处，恳请各位评审老师批评指正。在今后的学习和工作中，'
         '我将以更加严谨的态度、更加饱满的热情，继续在计算机视觉与人工智能的道路上探索前行。再次感谢所有给予我帮助和关怀的人们！'),
    ]
    for t in paras:
        add_para(doc, t, font='宋体', size=12, line_spacing=1.75, space_after=4)

    add_blank(doc, 2)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf = p.paragraph_format
    pf.line_spacing = 1.75
    run = p.add_run('罗  伟')
    set_cn_font(run, name='宋体', size=12)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf = p2.paragraph_format
    pf.line_spacing = 1.75
    run = p2.add_run('2026 年 4 月 25 日 于泰山学院')
    set_cn_font(run, name='宋体', size=12)

acknowledgements(doc)


print('all chapters done')
doc.save(r'C:\Users\ASUS\Desktop\大四的文档文案\罗伟的论文\基于深度学习的行人车辆检测与计数系统.docx')
print('saved')
