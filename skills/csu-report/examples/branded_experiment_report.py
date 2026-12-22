"""生成含校徽封面的实验报告。封面信息和测量数据均为演示用。"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'templates'))

from script_template import (
    add_body_text,
    add_heading_styled,
    add_page_numbering,
    add_table_styled,
    create_report_document,
)

EXAMPLE_FILENAME = 'CSU-Report-封面示例.docx'


def build_example():
    fields = {
        '题目': '单摆周期测量实验',
        '学生': '示例同学',
        '学号': '0000000000',
        '专业班级': '物理学（示例班）',
        '指导教师': '示例教师',
        '学院': '物理学院（示例）',
    }
    doc = create_report_document(fields)
    add_page_numbering(doc.sections[-1], header_title=fields['题目'], page_cache=2, total_pages=2)
    add_heading_styled(doc, '一、实验目的')
    add_body_text(doc, '在小摆角条件下测定单摆周期，并与理论值比较。以下数据仅用于展示报告排版。')
    add_heading_styled(doc, '1.1 实验方法', level=2)
    add_body_text(doc, '将摆长设为 0.50 m，记录连续 10 次完整振荡的总时间，再除以 10 得到周期。')
    add_heading_styled(doc, '1.2 测量结果', level=2)
    add_table_styled(doc, [
        ['测量次数', '10 次振荡总时间（s）', '周期（s）'],
        ['1', '14.18', '1.418'],
        ['2', '14.23', '1.423'],
        ['3', '14.17', '1.417'],
    ], caption='单摆周期记录', style='three-line')
    add_body_text(doc, '平均周期为 1.419 s，与取 g = 9.81 m/s² 求得的理论值约 1.419 s 接近。')

    return doc


def main():
    build_example().save(EXAMPLE_FILENAME)
    print(f'文档已生成: {EXAMPLE_FILENAME}')


if __name__ == '__main__':
    main()
