# -*- coding: utf-8 -*-
"""
一键运行整条工作流（供 Automations / 手动调用）：
  1) expense_pipeline.main()  —— 拉取(模拟)数据 → 清洗 → 过滤 → 生成决策建议 → 落本地 xlsx
  2) feishu_output.main()     —— 读取 xlsx → 按单据编号去重 → 写入飞书多维表格
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "pylib"))   # openpyxl
import expense_pipeline
import feishu_output


def run():
    print("== 1/2 生成清洗 + 老板审批表（本地）==")
    expense_pipeline.main()
    print("\n== 2/2 写入飞书多维表格（去重）==")
    feishu_output.main()


if __name__ == "__main__":
    run()
