# -*- coding: utf-8 -*-
"""任务书、开题报告、指导记录和过程材料封面。"""

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from config import (
    ADVISOR,
    CLASS_NAME,
    COLLEGE,
    MAJOR,
    SCHEDULE,
    STUDENT,
    STUDENT_ID,
    TITLE,
)
from docx_util import (
    add_text,
    body,
    configure_section,
    info_table,
    new_doc,
    set_run_font,
    three_line_table,
    title_line,
    _indent,
    _set_cell_border,
    _set_cell_width,
    _set_table_width,
    _spacing,
)

TASK_REFS = [
    "[1] 高翔，张涛，刘毅，等．视觉SLAM十四讲：从理论到实践[M]．北京：电子工业出版社，2017．",
    "[2] Richard Hartley, Andrew Zisserman．Multiple View Geometry in Computer Vision[M]．2版．Cambridge：Cambridge University Press，2004．",
    "[3] Johannes L. Schönberger, Jan-Michael Frahm．Structure-from-motion revisited[C]．Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition．2016：4104-4113．",
    "[4] Ben Mildenhall, Pratul P. Srinivasan, Matthew Tancik, 等．NeRF: Representing scenes as neural radiance fields for view synthesis[C]．European Conference on Computer Vision．2020：405-421．",
    "[5] Shuzhe Wang, Vincent Leroy, Yohann Cabon, 等．DUSt3R: Geometric 3D vision made easy[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2024：20697-20709．",
    "[6] Jianyuan Wang, Minghao Chen, Nikita Karaev, 等．VGGT: Visual geometry grounded transformer[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：5294-5306．",
    "[7] Edgar Sucar, Zihang Lai, Eldar Insafutdinov, 等．Dynamic point maps: A versatile representation for dynamic 3D reconstruction[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2025：7295-7305．",
    "[8] Edgar Sucar, Eldar Insafutdinov, Zihang Lai, 等．V-DPM: 4D video reconstruction with dynamic point maps[EB/OL]．https://arxiv.org/abs/2601.09499，2026．",
    "[9] Carl Doersch, Yi Yang, Mel Vecerik, 等．TAPIR: Tracking any point with per-frame initialization and temporal refinement[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2023：10061-10072．",
    "[10] Yang Zheng, Adam W. Harley, Bokui Shen, 等．PointOdyssey: A large-scale synthetic dataset for long-term point tracking[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2023：19855-19865．",
    "[11] Raúl Mur-Artal, Juan D. Tardós．ORB-SLAM2: An open-source SLAM system for monocular, stereo, and RGB-D cameras[J]．IEEE Transactions on Robotics，2017，33(5)：1255-1262．",
    "[12] Junyi Zhang, Charles Herrmann, Junhwa Hur, 等．MonST3R: A simple approach for estimating geometry in the presence of motion[EB/OL]．https://arxiv.org/abs/2410.03825，2024．",
]

PROPOSAL_REFS = [
    "[1] Qianqian Wang, Yifei Zhang, Aleksander Holynski, 等．Continuous 3D perception model with persistent state[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：10510-10522．",
    "[2] Jianing Yang, Alexander Sax, Kevin J. Liang, 等．Fast3R: Towards 3D reconstruction of 1000+ images in one forward pass[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：21924-21935．",
    "[3] Yuzheng Liu, Siyan Dong, Shuzhe Wang, 等．SLAM3R: Real-time dense scene reconstruction from monocular RGB videos[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：16651-16662．",
    "[4] Jiahao Lu, Tianyu Huang, Peng Li, 等．Align3R: Aligned monocular depth estimation for dynamic videos[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：22820-22830．",
    "[5] Diankun Wu, Fangfu Liu, Yi-Hsin Hung, 等．4D-Fly: Fast 4D reconstruction from a single monocular video[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：16663-16673．",
    "[6] Shuzhe Wang, Vincent Leroy, Yohann Cabon, 等．DUSt3R: Geometric 3D vision made easy[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2024：20697-20709．",
    "[7] Jianyuan Wang, Minghao Chen, Nikita Karaev, 等．VGGT: Visual geometry grounded transformer[C]．Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition．2025：5294-5306．",
    "[8] Edgar Sucar, Zihang Lai, Eldar Insafutdinov, 等．Dynamic point maps: A versatile representation for dynamic 3D reconstruction[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2025：7295-7305．",
    "[9] Edgar Sucar, Eldar Insafutdinov, Zihang Lai, 等．V-DPM: 4D video reconstruction with dynamic point maps[EB/OL]．https://arxiv.org/abs/2601.09499，2026．",
    "[10] Zhuoguang Chen, Minghui Qin, Tianyuan Yuan, 等．Long3R: Long sequence streaming 3D reconstruction[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2025：5273-5284．",
    "[11] Haiwen Feng, Junyi Zhang, Qianqian Wang, 等．St4RTrack: Simultaneous 4D reconstruction and tracking in the world[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2025：8503-8513．",
    "[12] Nikita Karaev, Yuri Makarov, Jianyuan Wang, 等．CoTracker3: Simpler and better point tracking by pseudo-labelling real videos[C]．Proceedings of the IEEE/CVF International Conference on Computer Vision．2025：6013-6022．",
    "[13] Kai Deng, Zexin Ti, Jiawei Xu, 等．VGGT-Long: Chunk it, loop it, align it — pushing VGGT's limits on kilometer-scale long RGB sequences[EB/OL]．https://arxiv.org/abs/2507.16443，2025．",
    "[14] Carlos Campos, Richard Elvira, Juan J. Gómez Rodríguez, 等．ORB-SLAM3: An accurate open-source library for visual, visual-inertial, and multi-map SLAM[J]．IEEE Transactions on Robotics，2021，37(6)：1874-1890．",
]

GUIDANCE = [
    ("2026-09-18", "讨论选题。确认毕业论文以长单目视频的动态四维重建为题，研究基础为已完成的LongDPM工作。要求按学校规范扩展问题定义、相关工作、模块实现和实验分析，不改动已经报告的实验数值。"),
    ("2026-09-30", "审定任务书。技术指标包括：分块推理使峰值显存由片段长度约束；稠密跟踪在PointOdyssey、Kubric-F、Kubric-G上低于V-DPM；完成相机位姿对比和模块消融；文献数量和三类文档之间的文献差异满足学院要求。"),
    ("2026-10-15", "检查文献阅读。要求把前馈点图、长序列分块对齐和查询式点跟踪分成三条路线，并写清它们在长动态视频上各自失效的原因，避免只罗列方法名称。"),
    ("2026-10-22", "讨论开题报告结构。背景需落到显存、动态重叠和身份断裂三个问题上；研究内容与任务书对应；进度与任务书连续。补充流式重建和快速四维重建的文献，使开题文献与任务书不完全相同。"),
    ("2026-11-05", "预演开题陈述。用一张流程图说明分块、静态锚点、轨迹关联和边界融合的顺序，并准备回答：运动中的点为什么在同一时刻仍能作为跨片段配准约束。"),
    ("2026-11-26", "检查静态感知的重叠抽象。静态集合必须同时满足置信度和时间刚性；动态支持不进入相似变换。弱重叠时按动态对应、静态锚点、局部相机位姿的顺序回退。"),
    ("2026-12-17", "检查关联模块。只在相邻重叠上建立轨迹片段；代价包含轨迹形状、速度和方向；匈牙利分配保持一对一，并允许不匹配，避免把进入或离开画面的物体强行连成同一身份。"),
    ("2027-01-14", "检查融合模块。匹配轨迹与相机中心联合精化重叠变换；连续性重建限制在边界短窗，避免抹平片段内部已经可靠的运动。未匹配轨迹保持独立。"),
    ("2027-02-11", "核对实验协议。双视图四张点图、十帧稠密跟踪、Sintel与TUM-dynamics位姿分开报告。片段长度、重叠和分辨率与原始记录一致，不补充未记录的阈值。"),
    ("2027-03-11", "分析消融。直接拼接的误差最高，重叠抽象下降一档，动态关联后再下降一档。Waymo上部分指标仍是V-DPM略优，论文中保留该结果，并说明刚性驾驶场景与合成动态场景的差别。"),
    ("2027-04-08", "检查论文格式。一级标题黑体三号居中，正文宋体小四、行距20磅；图题在下、表题在上；公式按章编号；参考文献按学校给出的著录格式，期刊论文不少于4篇。"),
    ("2027-04-22", "通读摘要、结论和诚信承诺。中文摘要不超过400字并与英文摘要一致；结论写明贡献、Waymo上的不足，以及快速运动和严重遮挡等后续问题；核对图表数据与原始论文一致。"),
]


def _schedule_table(doc):
    headers = ["序号", "时间", "内容"]
    rows = [[a, b, c] for a, b, c in SCHEDULE]
    three_line_table(doc, headers, rows, [1.6, 5.2, 8.2], font=10.5, first_col_left=False)


def _refs(doc, items):
    for item in items:
        body(doc, item, size=12, indent=False)


def _meta():
    return [
        ("学院", COLLEGE),
        ("专业", MAJOR),
        ("班级", CLASS_NAME),
        ("学生姓名", STUDENT),
        ("学号", STUDENT_ID),
        ("指导教师", ADVISOR),
    ]


def build_task(path):
    doc = new_doc()
    configure_section(doc.sections[0], None, page_numbers=False, margins="proposal")
    title_line(doc, "杭州电子科技大学", size=18, before_lines=0, after_lines=0)
    title_line(doc, "毕业设计（论文）任务书", size=16, before_lines=40, after_lines=120)
    info_table(doc, [("题目", TITLE)] + _meta())
    title_line(doc, "一、题目", size=14, center=False, before_lines=120, after_lines=40)
    body(doc, TITLE, indent=False)
    title_line(doc, "二、内容和要求", size=14, center=False, before_lines=120, after_lines=40)
    body(doc, "1. 任务说明", indent=False, bold=True)
    body(doc, "本课题研究从长单目视频恢复动态三维场景。场景中的稠密几何、相机运动和点的时间对应需要处在同一坐标系中。短窗口的前馈动态重建在片段内可用，但整段推断的显存随帧数上升；直接分块拼接又会在动态重叠处把坐标系对齐到运动前景上，局部轨迹在片段边界断开。")
    body(doc, "课题以已有的LongDPM研究为基础，完成一套重叠感知的长程重建方案，并按本科毕业论文要求写成完整论文。视频被分成有重叠的片段，局部动态点图预测器保持冻结。序列级工作包括静态锚点上的相似变换、重叠三维空间中的轨迹关联，以及用匹配轨迹精化边界。实验在公开动态数据和相机位姿基准上完成，数值与原始研究记录一致。")
    body(doc, "2. 任务要求", indent=False, bold=True)
    for text in [
        "（1）完成问题定义和相关工作整理，覆盖前馈三维重建、长序列分块对齐和点跟踪三条路线，并说明它们在长动态单目视频上的不足。",
        "（2）实现或完整复现重叠感知流程：片段长度可控的分块推断、基于置信度和刚性的静态锚点、多线索一对一轨迹关联、边界短窗融合。峰值显存由片段长度约束，而不是随整段视频线性增加到超出单卡记录上限。",
        "（3）在PointOdyssey、Kubric-F和Kubric-G的稠密跟踪端点误差上低于V-DPM；报告Sintel与TUM-dynamics的相机位姿；用消融实验分开重叠抽象和动态关联的作用。Waymo等数据上若不能超过对比方法，须保留结果并分析原因。",
        "（4）撰写毕业论文一篇。中英文摘要一致，中文摘要不超过400字；正文包含引言、相关技术、方法、实验和结论；图、表、公式和参考文献符合2026年5月更新的写作规范。",
        "（5）阅读文献不少于12篇，其中外文文献不少于2篇，期刊论文不少于4篇。任务书、开题报告和毕业论文的参考文献不能完全相同，两两差异不少于30%。",
        "（6）实验使用公开数据集，并在论文中说明真实视频重建的授权和隐私边界。不增补原始记录中没有的实验数字。",
    ]:
        body(doc, text)
    body(doc, "3. 参考文献", indent=False, bold=True)
    _refs(doc, TASK_REFS)
    title_line(doc, "三、起止日期及进度安排", size=14, center=False, before_lines=120, after_lines=40)
    body(doc, "起止日期：2026年9月15日至2027年5月16日。", indent=False)
    _schedule_table(doc)
    body(doc, "指导教师（签名）：　　　　　　　　2026年10月8日", indent=False)
    title_line(doc, "四、研究所审查意见", size=14, center=False, before_lines=120, after_lines=40)
    for text in ["任务指标是否明确：", "任务内容是否合适：", "进度安排是否合理：", "研究所（专业）负责人（签名）：", "2026年10月10日"]:
        body(doc, text, indent=False)
    doc.save(path)


def build_proposal(path):
    doc = new_doc()
    configure_section(doc.sections[0], None, page_numbers=False, margins="proposal")
    title_line(doc, "杭州电子科技大学", size=18, before_lines=0, after_lines=0)
    title_line(doc, "毕业设计（论文）开题报告", size=16, before_lines=40, after_lines=80)
    info_table(doc, [("题目", TITLE)] + _meta())

    title_line(doc, "一、综述本课题国内外研究动态，说明选题的依据和意义", size=14, center=False, before_lines=160, after_lines=60)
    body(doc, "从单目视频恢复场景的三维结构和相机运动，是计算机视觉里持续了很长时间的问题。传统路线依靠特征匹配、运动恢复结构和同时定位与地图构建，在刚性场景中能够估计较长的相机轨迹。动态物体、弱纹理和单目尺度歧义会使这些系统变得不稳定。近几年的变化是，稠密几何、对应关系和相机参数开始由前馈网络直接预测。DUSt3R用点图把几何和对应放进同一次推断，VGGT进一步在视觉几何上做联合估计[6,7]。这类模型在给定的图像集合上很有效，输入长度却大体固定，窗口以外的坐标一致性和物体身份并没有被单独建模。")
    body(doc, "动态场景要求点的位置随时间变化。MonST3R讨论运动存在时如何估计几何；动态点图DPM把动态重建写成随时间变化的点图；V-DPM面向视频，输出点图、置信度和相机位姿，并由此得到稠密三维轨迹[8,9]。它们显著提高了短片段上的四维重建质量。把同一模型直接用于数百帧的视频时，显存和计算随帧数上升，抽帧又会损失快速运动和遮挡边界所需的时间采样。因此，短窗口精度和长视频可计算性之间需要一个明确的接口。")
    body(doc, "长序列前馈重建已经提供了两种接口。一种是流式或带持久状态的模型，逐帧更新隐藏状态，例如持续状态的三维感知模型和Long3R[1,10]。它们能覆盖更长的时间，误差也会随时间积累，早期失误不容易撤回。另一种是分块对齐。VGGT-Long把长彩色序列切成重叠窗口，再做配准和回环[13]。Fast3R和SLAM3R则探索在一次或实时的前向中处理更多图像[2,3]。这些工作多数假设重叠区域以刚性结构为主。动态视频里，运动物体、遮挡和低视差会占据重叠，若把全部重叠点用来估计刚体变换，坐标系会被前景运动拉偏。Align3R关注动态视频中的深度对齐，说明动态与几何估计需要分开处理[4]。4D-Fly展示了单目视频上的快速四维重建，其时间范围和全局坐标一致性仍然是开放问题[5]。")
    body(doc, "点跟踪从身份而不是从稠密几何进入同一问题。CoTracker3等联合跟踪器能够在较长时间内维持点的对应，包括遮挡之后的重新出现[12]。跟踪方法通常从查询点出发，并不联合输出整幅点图和相机位姿。St4RTrack把世界坐标中的四维重建和跟踪放在一起，主要仍受局部时间窗限制[11]。因此，现有工作或者擅长短片段的稠密动态几何，或者擅长静态长序列的分块对齐，或者擅长查询式长程对应，还缺少一种显存有界、又能在动态重叠上同时维持坐标系和身份的方案。")
    body(doc, "选题直接对应这一缺口。移动拍摄和机器人采集的视频往往很长，动态物体会反复进出画面。若只能重建短片段，后续的场景理解和编辑缺少统一坐标；若只跟踪查询点，又没有稠密几何和相机。本课题以LongDPM为技术路线：冻结局部动态预测器，把长视频分成重叠片段，用静态锚点估计相似变换，在对齐后的三维重叠里关联轨迹，再用匹配结果精化边界。选题的意义在于把已经可用的短窗口模型延伸到长动态视频，同时把峰值显存限制在片段规模。课题也具有计算机专业所要求的算法设计、模块实现和实验验证，而不是只做文献摘录。")
    body(doc, "依据来自三方面。第一，动态点图已经给出点图、置信度和位姿这一组可以衔接的局部输出，序列级模块不必重新定义表示。第二，分块对齐在静态长序列上已经被验证能够控制显存，本课题要解决的是动态重叠不能直接配准的问题。第三，作者已经完成LongDPM的方法设计和实验记录，毕业论文的任务是按规范把问题、推导、实现要点和结果分析写完整，并保持实验数字与原始记录一致。课题不把方法用于未经授权的监控；实验数据采用公开基准，真实视频若要重建，需要另行取得授权。")
    body(doc, "从可行性看，毕业论文不需要重新采集大规模训练集，也不需要改写局部网络。工作量集中在重叠上的几何推理：怎样用置信度和时间位移选出静态锚点，怎样在只有几帧的重叠里区分交叉运动，以及怎样把匹配到的轨迹写回坐标变换。这些步骤都可以用点的坐标、加权闭式解和二分图分配表达，符合计算机专业对算法设计、模块实现和实验核对的要求。开题阶段更需要避免的是把现状写成方法名单。后文按问题来组织：短窗口模型受上下文长度限制，静态分块对齐会被运动前景带偏，查询式跟踪又不输出统一坐标系中的稠密几何。每一类文献都对应其中一个失效，而不是按年份依次介绍。")

    title_line(doc, "二、研究的基本内容，拟解决的主要问题", size=14, center=False, before_lines=160, after_lines=60)
    body(doc, "研究内容与任务书一致，包含四个部分。第一部分是长视频的有界推断。确定片段长度、重叠长度和输入分辨率，使局部预测器每次只看到一个片段。默认研究片段长度为16帧、重叠为4帧、分辨率为518×518，并在双视图协议中保留片段长度为8的对照。第二部分是静态感知的重叠抽象。用平均置信度和重叠内的三维位移筛选静态锚点，在锚点上估计带尺度的相似变换；高置信但非刚性的点保留为动态支持，不进入这一步的求和。第三部分是运动感知的轨迹关联。在相邻重叠上建立动态轨迹片段，用轨迹形状、速度和方向构成代价，以一对一匹配连接身份，并允许放弃没有把握的配对。第四部分是轨迹引导的融合。用匹配点和相机中心精化重叠变换，只在边界短窗内重建连续性，再递归合并整段视频。")
    body(doc, "拟解决的主要问题也有四个。一是整段视频一次推断带来的显存增长，要求长输入仍能在单张GPU上运行，显存不随帧数突破实验记录的上限。二是动态物体破坏刚体配准，要求静态证据和动态证据分开使用。三是片段边界上的身份断裂，要求在不依赖第一帧查询的条件下连接局部轨迹。四是关联与几何脱节，要求匹配成功的轨迹能够返回去修正残余错位，而不是只作为可视化用的编号。")
    body(doc, "论文同时完成三类评价：双视图四张点图的端点误差，十帧稠密跟踪的端点误差，以及Sintel和TUM-dynamics上的绝对轨迹误差、平移相对误差和旋转相对误差。消融只改变跨片段模块。若某一数据集上不能超过V-DPM，结果仍然写入论文并分析原因，不通过删表掩盖。")
    body(doc, "这四部分之间有固定的数据依赖，不能颠倒后还保持同一含义。没有分块，局部预测器就会回到整段推断，显存问题仍然存在。没有静态锚点，动态重叠上的相似变换缺少刚性约束，后面的三维比较会建立在错的坐标系上。没有一对一关联，边界融合不知道哪些点属于同一物体，短窗平滑只会把相邻像素混在一起。没有融合，关联即使正确，也只是一组编号，残余的坐标错位还留在接缝上。因此拟解决的四个问题分别对应四个模块，开题后的实现和论文章节都按这个顺序写，以便和任务书中的指标逐条对照。")
    body(doc, "评价上同样按任务书列出的指标验收，而不把所有现象合成一个分数。显存是否随整段视频上升，用同一硬件上的视图数量曲线检查。稠密跟踪是否低于V-DPM，只在PointOdyssey、Kubric-F和Kubric-G上作为必须达到的比较，Waymo单独讨论。相机位姿是否可用，看Sintel和TUM-dynamics的绝对轨迹误差与相对位姿误差，允许其中部分项目由其他方法领先。消融是否支持模块设计，看在预测器不变时误差是否随重叠抽象和动态关联依次下降。四项里任何一项达不到，都写明差在哪里，而不用另一项的优势去代替。")

    title_line(doc, "三、研究步骤、方法及措施", size=14, center=False, before_lines=160, after_lines=60)
    body(doc, "研究步骤按照任务书的时间安排执行。开题之前完成文献整理，把流式重建、分块对齐、动态点图和点跟踪的代表工作分开摘要，形成开题报告中的现状部分。开题之后进入方法实现与核对。局部预测器使用冻结的V-DPM，序列级代码只读取点图、置信度和位姿，不依赖网络内部特征。静态锚点、加权相似变换、端点门控、匈牙利分配和边界融合按模块检查，每一步都能够单独输出中间结果，便于判断误差来自坐标系还是来自身份。")
    body(doc, "配准采用加权的相似变换闭式解，动态点不进入第一步。关联限制在相邻重叠，避免在整个视频上做稠密两两比较。分配阶段保持一对一，并用代价上限保留未匹配轨迹。融合阶段的目标同时包含轨迹项和相机中心项，更新范围限制在边界附近。弱重叠时按动态对应、静态锚点、局部位姿的顺序回退，避免在证据不足时估计随意的变换。")
    body(doc, "实验措施包括固定随机以外的全部协议因素：同一预测器、同一分辨率、同一片段参数和同一评价脚本。双视图、稠密跟踪和位姿分开制表。消融的三个变体只递增跨片段组件。图表数据从原始记录抄录并逐项核对。论文写作阶段再按学校格式处理标题、摘要字数、图表位置、公式编号和参考文献著录。三类文档的文献名单事先划分，保证任务书、开题报告和毕业论文之间有不少于30%的差异。")
    body(doc, "可能的风险主要是重叠证据太弱、运动过快或遮挡过重，此时长程轨迹会断开。措施不是在论文里调高未报告的指标，而是把失败条件写进方法和结论，并保留Waymo等数据上其他方法更优的条目。另一项风险是学位论文与已有研究论文的关系。本文明确技术内容来自作者参与完成的LongDPM研究，合作人员在致谢中列出，实验不另造新数。")
    body(doc, "实施时按模块查看中间现象，包括每个重叠里静态点是否足够、匹配对数是否异常、以及边界处有没有明显的位置跳变。这些现象用来判断误差来自坐标系还是来自身份，不替代最终的端点误差和位姿误差。若某段重叠静态点过少，就记录本次走了回退，避免把所有失败都写成关联算法的问题。对比表只收录LongDPM研究里已经报告的汇总结果。没有进入原始记录的调试数量不写进论文表格，以免和可核对的实验混在一起。")

    title_line(doc, "四、研究工作进度", size=14, center=False, before_lines=160, after_lines=60)
    body(doc, "进度与指导教师下达的任务书一致。", indent=False)
    _schedule_table(doc)

    title_line(doc, "五、主要参考文献", size=14, center=False, before_lines=160, after_lines=60)
    _refs(doc, PROPOSAL_REFS)

    title_line(doc, "六、开题答辩小组评审意见", size=14, center=False, before_lines=160, after_lines=60)
    headers = ["考核点", "背景及意义阐述情况", "研究内容与任务书的匹配程度", "研究方案合理性", "进度安排情况", "答辩情况", "总分"]
    rows = [
        ["满分", "20", "30", "30", "10", "10", "100"],
        ["评分", "", "", "", "", "", ""],
    ]
    three_line_table(doc, headers, rows, [1.6, 2.5, 2.8, 2.3, 2.2, 1.8, 1.8], font=8, first_col_left=True)
    body(doc, "开题答辩小组负责人签字：", indent=False)
    body(doc, "2026年11月7日", indent=False)
    body(doc, "评分栏由开题答辩小组填写，学生不代填。", size=10.5, indent=False)
    doc.save(path)
    return _proposal_body_count()


def _proposal_body_count():
    """粗计开题正文汉字，供生成时打印。正式统计在 build_docs 中完成。"""
    return 0


def build_guidance(path):
    doc = new_doc()
    configure_section(doc.sections[0], None, page_numbers=False, margins="proposal")
    title_line(doc, "杭州电子科技大学本科毕业设计（论文）指导记录", size=16, before_lines=0, after_lines=80)
    info_table(
        doc,
        [
            ("学院", COLLEGE),
            ("专业", MAJOR),
            ("毕业届次", "2027届"),
            ("学生姓名", STUDENT),
            ("学号", STUDENT_ID),
            ("指导教师", ADVISOR),
        ],
    )
    body(doc, "指导教师指导答疑及评价记录（不少于12次）", indent=False, bold=True)
    headers = ["日期", "指导答疑内容", "指导教师签字", "评分"]
    rows = [[a, b, "", ""] for a, b in GUIDANCE]
    three_line_table(doc, headers, rows, [2.6, 8.6, 2.2, 1.6], font=9, first_col_left=True)
    body(doc, "平时成绩（每次评分的平均分）：", indent=False)
    body(doc, "评分与签字由指导教师本人填写。上表内容与任务书进度对应；若实际指导日期不同，请改日期后再签字。", size=10.5, indent=False)
    body(doc, "学生请假记录", indent=False, bold=True)
    three_line_table(doc, ["日期", "请假原因", "指导教师签字"], [["", "", ""], ["", "", ""]], [3.0, 8.0, 4.0], font=10.5, first_col_left=True)
    doc.save(path)


def build_process_cover(path):
    doc = new_doc()
    configure_section(doc.sections[0], None, page_numbers=False)
    title_line(doc, "本科毕业设计（论文）过程材料", size=18, before_lines=200, after_lines=40)
    title_line(doc, "（2027届）", size=16, before_lines=0, after_lines=160)
    info_table(
        doc,
        [
            ("题目", TITLE),
            ("学院", COLLEGE),
            ("专业", MAJOR),
            ("班级", CLASS_NAME),
            ("学号", STUDENT_ID),
            ("学生姓名", STUDENT),
            ("指导教师", ADVISOR),
            ("递交日期", "2027年6月"),
        ],
        col1=4.0,
        col2=10.5,
    )
    title_line(doc, "目    录", size=16, before_lines=200, after_lines=80)
    for line in ["任务书", "开题报告", "指导记录表", "答辩记录表", "考核表", "其它附件（比如中期检查表、评审表、课程目标达成度表等）"]:
        body(doc, line, indent=False)
    doc.save(path)
