# -*- coding: utf-8 -*-
"""
最小可运行示例：生成对称简支伸臂梁极简黑白影响线、包络图与 Word 报告片段。
运行方式：
    python examples/demo_overhang_beam.py
输出目录：
    examples/output/
"""
import os
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
SCRIPTS_DIR = os.path.join(ROOT, 'skills', 'civil-course-design-report', 'scripts')
sys.path.insert(0, SCRIPTS_DIR)

from minimal_fig_kit import draw_overhang_beam_ils_and_envelopes
from report_kit import (
    create_document, add_cover_and_body_section,
    h1, h2, body, add_grid_table, add_fig, add_omml,
    mi, mr, msub, msup, mfrac,
)

def main():
    out_dir = os.path.join(os.path.dirname(__file__), 'output')
    fig_dir = os.path.join(out_dir, 'figs')
    os.makedirs(fig_dir, exist_ok=True)

    # 示例虚拟参数：主跨 10.0 m，左右悬臂各 2.5 m
    L0, L1 = 10.0, 2.5
    w_mu, w_mf = 60.0, 32.0
    w_cu, w_cf = 70.0, 36.0
    draw_overhang_beam_ils_and_envelopes(L0, L1, w_mu, w_mf, w_cu, w_cf, fig_dir)

    M_mid = w_mu * L0**2 / 8.0 - w_cf * L1**2 / 2.0
    M_sup = -w_cu * L1**2 / 2.0
    V_left = -w_cu * L1
    V_right = w_mu * L0 / 2.0 + (w_cu - w_cf) * L1**2 / (2.0 * L0)

    doc = create_document()
    add_cover_and_body_section(
        doc,
        title_lines=('混凝土结构设计原理', '课程设计（示例）'),
        info_rows=[
            ('学　　期：', '2026-2027 第 1 学期'),
            ('专　　业：', '土木工程'),
            ('年　　级：', '2024 级'),
            ('姓　　名：', '示例学生'),
            ('学　　号：', '2024000001'),
            ('授课教师：', ''),
            ('成绩评定：', ''),
        ],
        header_text='简支伸臂梁课程设计示例',
        include_toc=False,
    )

    h1(doc, '第一章  内力分析示例')
    h2(doc, '1.1 影响线与基本组合内力')
    body(doc, '本示例演示极简黑白影响线、弯矩/剪力包络图、原生 Word 公式与全框表格的自动生成效果。跨中弯矩影响线如图 1.1 所示，基本组合弯矩包络图如图 1.2 所示，内力汇总见表 1.1。')
    add_fig(doc, os.path.join(fig_dir, 'fig_il_Mmid.png'), '图 1.1  跨中弯矩影响线', width_cm=12.0)
    add_omml(
        doc,
        msub(mi('M'), mr('中,d'))
        + mr(' = ')
        + mfrac(mr('60.00 × ') + msup(mr('10.0'), mr('2')), mr('8'))
        + mr(' − ')
        + mfrac(mr('36.00 × ') + msup(mr('2.5'), mr('2')), mr('2'))
        + mr(f' = {M_mid:.2f} kN·m')
    )
    add_fig(doc, os.path.join(fig_dir, 'fig_env_M.png'), '图 1.2  基本组合弯矩包络图', width_cm=12.6)
    add_grid_table(
        doc,
        ['控制截面内力', '设计值'],
        [
            ['跨中最大正弯矩 M_中,d', f'{M_mid:.2f} kN·m'],
            ['支座最大负弯矩 M_A,d', f'{M_sup:.2f} kN·m'],
            ['左支座左剪力 V_A左,d', f'{V_left:.2f} kN'],
            ['左支座右剪力 V_A右,d', f'+{V_right:.2f} kN'],
        ],
        widths=[7.5, 5.5],
        caption='表 1.1  基本组合内力汇总表',
    )

    docx_path = os.path.join(out_dir, 'demo_report.docx')
    doc.save(docx_path)
    print(f'Demo generated successfully -> {docx_path}')

if __name__ == '__main__':
    main()
