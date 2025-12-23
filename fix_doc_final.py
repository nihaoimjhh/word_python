#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
完整版文档修改脚本 - 修正所有与代码矛盾的地方
根据实际代码修正文档中的错误描述
"""

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
import os

def highlight_text(run, color=WD_COLOR_INDEX.YELLOW):
    """给文本添加黄色高亮"""
    run.font.highlight_color = color

def find_and_replace_with_highlight(doc, old_text, new_text):
    """查找并替换文本，给新文本添加黄色高亮"""
    count = 0

    # 处理段落
    for paragraph in doc.paragraphs:
        if old_text in paragraph.text:
            full_text = paragraph.text
            paragraph.clear()
            parts = full_text.split(old_text)
            for i, part in enumerate(parts):
                if part:
                    paragraph.add_run(part)
                if i < len(parts) - 1:
                    new_run = paragraph.add_run(new_text)
                    highlight_text(new_run)
                    count += 1

    # 处理表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if old_text in paragraph.text:
                        full_text = paragraph.text
                        paragraph.clear()
                        parts = full_text.split(old_text)
                        for i, part in enumerate(parts):
                            if part:
                                paragraph.add_run(part)
                            if i < len(parts) - 1:
                                new_run = paragraph.add_run(new_text)
                                highlight_text(new_run)
                                count += 1

    return count

def main():
    # 使用当前工作目录
    base_dir = os.getcwd()

    # 优先查找"教学案例_最终修改版.docx"，如果不存在则查找其他docx文件
    target_file = '教学案例_最终修改版.docx'
    doc_path = os.path.join(base_dir, target_file)

    if not os.path.exists(doc_path):
        # 如果目标文件不存在，查找其他docx文件
        docx_files = [f for f in os.listdir(base_dir)
                      if f.endswith('.docx')
                      and not f.startswith('.~')
                      and not f.startswith('~$')]

        if not docx_files:
            print("错误：未找到.docx文件")
            return

        doc_path = os.path.join(base_dir, docx_files[0])

    print(f"正在处理: {doc_path}\n")

    try:
        doc = Document(doc_path)
        print("文档加载成功！\n")
    except Exception as e:
        print(f"错误: {e}")
        return

    print("=" * 70)
    print("开始修改文档（根据实际代码修正）")
    print("=" * 70)

    # 所有修改规则
    replacements = [
        # 1. 多周期CPU -> 单周期CPU（带多周期取指单元）
        ("多周期CPU", "单周期CPU（带多周期取指单元）"),
        ("多周期 CPU", "单周期CPU（带多周期取指单元）"),
        ("多周期                                                              CPU",
         "单周期CPU（带多周期取指单元）"),

        # 2. 状态机命名（完整的6个状态）
        # 状态映射: S0→IDLE, S1→BYTE0, S2→BYTE1, S3→BYTE2, S4→BYTE3, S5→WAIT
        # 注意：32位指令拼接在BYTE3(S4)状态完成，WAIT(S5)状态只是清除inst_valid
        ("S0状态", "IDLE状态"),
        ("S0 状态", "IDLE状态"),
        ("S1状态", "BYTE0状态"),
        ("S1 状态", "BYTE0状态"),
        ("S2状态", "BYTE1状态"),
        ("S2 状态", "BYTE1状态"),
        ("S3状态", "BYTE2状态"),
        ("S3 状态", "BYTE2状态"),
        ("S4状态", "BYTE3状态"),
        ("S4 状态", "BYTE3状态"),
        ("S5状态", "WAIT状态"),
        ("S5 状态", "WAIT状态"),

        # 3. 状态转换序列
        ("S1-S4顺序", "BYTE0→BYTE1→BYTE2→BYTE3顺序"),
        ("S1-S4 顺序", "BYTE0→BYTE1→BYTE2→BYTE3顺序"),
        ("按 S1-", "按 BYTE0→BYTE1→BYTE2→BYTE3"),
        ("从 S0 重启", "从 IDLE 重启"),

        # 4. 流水线描述 - 关键修正
        ("四级流水线思想，但通过时序控制实现非重叠执行",
         "四阶段设计思想（取指、译码、执行、写回），但译码/执行/写回为组合逻辑在同一周期完成"),

        # 5. 指令执行周期数修正
        ("6-7\n个时钟周期", "6个时钟周期"),
        ("消耗   6-7\n个时钟周期", "消耗6个时钟周期"),
        ("消耗 6-7 个时钟周期", "消耗6个时钟周期"),
        ("需消耗 6-7 个时钟周期", "需消耗6个时钟周期"),

        # 6. 核心特征描述修正
        ("其核心特征是一条指令的执行分散在多个时钟周期中完成，通过时序拆分简化单周期内的电路复杂度",
         "其核心特征是取指阶段采用多周期状态机（6个周期），而译码/执行/写回阶段采用组合逻辑（同一周期完成）"),

        # 7. 取指阶段时序修正
        ("取指阶段（IF）：6 个时钟周期（适配 ROM 8 位数据宽度的读取需求）；​\n    执行                       /                       写回阶段（EX/WB）：1\n个时钟周期（组合逻辑完成，无额外时序开销）",
         "取指阶段（IF）：6个时钟周期（通过6状态状态机完成32位指令读取）；\n    译码/执行/写回阶段（ID/EX/WB）：组合逻辑实现，在inst_valid有效时同一周期完成"),

        # 7. 状态机数量修正
        ("6  状态状态机", "6状态状态机"),
        ("6 状态状态机", "6状态状态机"),

        # 8. inst_valid信号描述修正
        ("当    S5    状态完成    32     位指令拼接后，inst_valid     置\n1",
         "当BYTE3状态完成32位指令拼接后，inst_valid置1"),
        ("S5 状态完成 32 位指令拼接后", "BYTE3状态完成32位指令拼接后"),
        ("在 S5 状态完成 32 位指令拼接后", "在BYTE3状态完成32位指令拼接后"),

        # 9. RISC-V命名
        ("RISC-V 32I", "RV32I"),
        ("RISC-V   架构为核心构建多周期      CPU", "RISC-V架构为核心构建单周期CPU（带多周期取指单元）"),
    ]

    # 执行替换
    total_changes = 0
    print("\n开始修改...")
    for old_text, new_text in replacements:
        count = find_and_replace_with_highlight(doc, old_text, new_text)
        if count > 0:
            print(f"✓ 已替换 {count} 处: '{old_text[:50]}...'")
            total_changes += count

    print("\n" + "=" * 70)
    print(f"总共修改了 {total_changes} 处")
    print("=" * 70)

    # 保存（直接覆盖原文件）
    doc.save(doc_path)
    print(f"\n✓ 已保存到: {doc_path}")
    print("\n说明：所有修改用黄色高亮标记")

if __name__ == "__main__":
    main()

