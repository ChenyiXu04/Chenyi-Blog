# -*- coding: utf-8 -*-
"""生成毕业论文、任务书、开题报告、指导记录和过程材料封面。"""

import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document

from make_forms import PROPOSAL_REFS, TASK_REFS, build_guidance, build_process_cover, build_proposal, build_task
from make_thesis import ABSTRACT_CN, REFS, build_thesis

OUT = os.path.dirname(os.path.abspath(__file__))


def cjk_count(text):
    return len(re.findall(r"[\u4e00-\u9fff]", text))


def doc_text(path):
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def first_cites(text):
    seen = []
    for match in re.finditer(r"\[(\d+(?:[,，\-–]\d+)*)\]", text):
        for part in re.split(r"[,，]", match.group(1)):
            if re.search(r"[-–]", part):
                a, b = re.split(r"[-–]", part)
                nums = range(int(a), int(b) + 1)
            else:
                nums = [int(part)]
            for num in nums:
                if num not in seen:
                    seen.append(num)
    return seen


def ref_title(item):
    return re.sub(r"\s+", "", item.split("．", 1)[-1])[:40]


def overlap_report(a, b, name):
    sa, sb = set(map(ref_title, a)), set(map(ref_title, b))
    only_a = len(sa - sb) / len(sa)
    only_b = len(sb - sa) / len(sb)
    print(f"{name}: A独有 {only_a:.0%} ，B独有 {only_b:.0%}")
    return only_a >= 0.30 and only_b >= 0.30


def main():
    thesis = os.path.join(OUT, "毕业论文-面向长单目视频的重叠感知四维重建.docx")
    task = os.path.join(OUT, "任务书.docx")
    proposal = os.path.join(OUT, "开题报告.docx")
    guidance = os.path.join(OUT, "指导记录.docx")
    cover = os.path.join(OUT, "过程材料封面.docx")
    build_thesis(thesis)
    build_task(task)
    build_proposal(proposal)
    build_guidance(guidance)
    build_process_cover(cover)

    thesis_text = doc_text(thesis)
    start = thesis_text.find("1  引言")
    end = thesis_text.find("致谢")
    body = thesis_text[start:end]
    print("摘要汉字", cjk_count(ABSTRACT_CN))
    print("正文汉字（引言至结论）", cjk_count(body))
    print("开题汉字", cjk_count(doc_text(proposal)))
    print("任务书汉字", cjk_count(doc_text(task)))
    cites = first_cites(thesis_text)
    print("引用首次出现", cites)
    print("文献条数", len(REFS), len(TASK_REFS), len(PROPOSAL_REFS))
    ok = True
    ok &= overlap_report(TASK_REFS, PROPOSAL_REFS, "任务书 vs 开题")
    ok &= overlap_report(TASK_REFS, REFS, "任务书 vs 论文")
    ok &= overlap_report(PROPOSAL_REFS, REFS, "开题 vs 论文")
    print("差异检查", "通过" if ok else "未通过")
    for path in (thesis, task, proposal, guidance, cover):
        print(os.path.basename(path), os.path.getsize(path))


if __name__ == "__main__":
    main()
