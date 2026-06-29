#!/usr/bin/env python3
"""生成个人理财管理系统项目PPT"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
import os

# 配色 —— 与前端一致
SIDEBAR = RGBColor(0x3D, 0x5A, 0x50)
GOLD = RGBColor(0xC9, 0xA9, 0x62)
BG = RGBColor(0xF5, 0xF0, 0xE8)
TEXT = RGBColor(0x2C, 0x3E, 0x33)
TEXT_LIGHT = RGBColor(0x6B, 0x7B, 0x71)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xC4, 0x5C, 0x4A)
GREEN = RGBColor(0x4A, 0x7C, 0x59)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

W = prs.slide_width
H = prs.slide_height


def add_bg(slide, color=BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(slide, left, top, width, height, text, font_size=18, color=TEXT, bold=False, align=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = align
    return txBox


def add_sidebar_bar(slide):
    """左侧深色装饰条"""
    shape = slide.shapes.add_shape(
        1, Inches(0), Inches(0), Inches(0.15), H
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = GOLD
    shape.line.fill.background()


def add_section_number(slide, num):
    """右上角章节编号"""
    add_textbox(slide, W.inches - 1.8, 0.3, 1.5, 0.8, num,
                font_size=48, color=GOLD, bold=True, align=PP_ALIGN.RIGHT)


def add_page_title(slide, title, subtitle=""):
    add_textbox(slide, 0.6, 0.4, 10, 0.6, title, font_size=28, color=TEXT, bold=True)
    if subtitle:
        add_textbox(slide, 0.6, 1.0, 10, 0.4, subtitle, font_size=13, color=TEXT_LIGHT)


def add_card(slide, left, top, width, height, title, content, title_color=TEXT):
    """卡片式内容块"""
    shape = slide.shapes.add_shape(
        1, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.color.rgb = RGBColor(0xE8, 0xE0, 0xD2)
    shape.line.width = Pt(1)
    add_textbox(slide, left + 0.2, top + 0.1, width - 0.4, 0.4,
                title, font_size=15, color=title_color, bold=True)
    add_textbox(slide, left + 0.2, top + 0.55, width - 0.4, height - 0.7,
                content, font_size=11, color=TEXT)


# =====================================
# Slide 1: 封面
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
# 金色顶部线
shape = slide.shapes.add_shape(1, Inches(0), Inches(0), W, Inches(0.08))
shape.fill.solid(); shape.fill.fore_color.rgb = GOLD; shape.line.fill.background()
# 标题
add_textbox(slide, 1.5, 1.8, 10, 1, "个人理财管理系统", font_size=52, color=WHITE, bold=True)
add_textbox(slide, 1.5, 2.9, 10, 0.5, "Personal Finance Management System", font_size=18, color=GOLD)
# 底线
shape = slide.shapes.add_shape(1, Inches(1.5), Inches(3.6), Inches(3), Inches(0.015))
shape.fill.solid(); shape.fill.fore_color.rgb = GOLD; shape.line.fill.background()
add_textbox(slide, 1.5, 4.2, 6, 0.4, "数据库系统原理 · 课程设计", font_size=16, color=RGBColor(0x6B, 0x7B, 0x71))
add_textbox(slide, 1.5, 5.0, 6, 0.4, "DBMS: GaussDB  |  前端: Flask + HTML/CSS  |  客户端: DBeaver", font_size=12, color=RGBColor(0x9B, 0xAA, 0x9F))
add_textbox(slide, 1.5, 5.8, 6, 0.3, "2026年6月", font_size=11, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 2: 目录
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_sidebar_bar(slide)
add_textbox(slide, 0.6, 0.4, 6, 0.6, "目录 CONTENTS", font_size=28, color=TEXT, bold=True)
items = [
    ("01", "需求分析", "Requirements Analysis"),
    ("02", "概念结构设计", "Conceptual Design"),
    ("03", "逻辑结构设计", "Logical Design"),
    ("04", "物理结构设计", "Physical Design"),
    ("05", "数据库实施", "Implementation"),
    ("06", "运行与维护", "Operation & Maintenance"),
]
for i, (num, cn, en) in enumerate(items):
    y = 1.5 + i * 0.9
    add_textbox(slide, 0.6, y, 0.8, 0.5, num, font_size=32, color=GOLD, bold=True)
    add_textbox(slide, 1.5, y, 4, 0.35, cn, font_size=20, color=TEXT, bold=True)
    add_textbox(slide, 1.5, y + 0.35, 4, 0.25, en, font_size=10, color=TEXT_LIGHT)

# =====================================
# Slide 3: 需求分析 - 章节页
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
add_textbox(slide, 0.8, 2.5, 3, 1, "01", font_size=72, color=GOLD, bold=True)
add_textbox(slide, 0.8, 3.5, 6, 0.8, "需求分析", font_size=40, color=WHITE, bold=True)
add_textbox(slide, 0.8, 4.3, 6, 0.4, "REQUIREMENTS ANALYSIS", font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 4: 系统功能
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "01")
add_page_title(slide, "系统功能需求", "六大核心模块")
modules = [
    ("🏦 账户管理", "增删改查账户\n支持现金/银行卡/电子钱包/投资账户"),
    ("📂 类别管理", "收入/支出分类\n父子层级结构"),
    ("💳 交易管理", "收入/支出/转账\n按日期/账户/类别查询"),
    ("🎯 预算管理", "按月按类别设定预算\n实际支出对比"),
    ("📊 报表分析", "月度收支/类别占比\n预算完成率/现金流"),
    ("🏛️ 资产负债", "资产与负债项目\n净资产计算"),
]
for i, (title, desc) in enumerate(modules):
    col = i % 3
    row = i // 3
    x, y = 0.5 + col * 4.1, 1.6 + row * 2.8
    add_card(slide, x, y, 3.8, 2.5, title, desc)

# =====================================
# Slide 5: 业务流程
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "01")
add_page_title(slide, "关键业务流程")
flows = [
    ("交易录入", "① 选择交易类型(收入/支出/转账)\n② 选择账户\n③ 选择类别\n④ 输入金额、日期、备注\n⑤ 保存 → 自动更新账户余额"),
    ("预算设置", "① 选择预算月份\n② 选择支出类别\n③ 输入预算金额\n④ 保存 → 系统跟踪完成率"),
    ("报表查看", "① 选择时间范围\n② 选择报表类型\n③ 系统生成统计结果"),
]
for i, (title, content) in enumerate(flows):
    add_card(slide, 0.5 + i * 4.2, 1.6, 3.9, 3.5, title, content)

# =====================================
# Slide 6: 概念结构 - 章节页
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
add_textbox(slide, 0.8, 2.5, 3, 1, "02", font_size=72, color=GOLD, bold=True)
add_textbox(slide, 0.8, 3.5, 6, 0.8, "概念结构设计", font_size=40, color=WHITE, bold=True)
add_textbox(slide, 0.8, 4.3, 6, 0.4, "CONCEPTUAL DESIGN", font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 7: 实体与属性
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "02")
add_page_title(slide, "实体识别与属性定义", "6个核心实体")
entities = [
    ("用户 User", "user_id, user_name, password_hash, create_time"),
    ("账户 Account", "account_id, account_name, account_type, balance"),
    ("类别 Category", "category_id, category_name, category_type, parent_id"),
    ("交易记录 Transaction", "transaction_id, amount, trans_type, trans_date, remark"),
    ("预算 Budget", "budget_id, category_id, year_month, budget_amount"),
    ("资产负债 AssetLiability", "item_id, item_name, item_type, amount, acquire_date"),
]
for i, (name, attrs) in enumerate(entities):
    col = i % 2; row = i // 2
    add_card(slide, 0.5 + col * 6.3, 1.6 + row * 1.7, 6.0, 1.5, name, attrs, GOLD)

# =====================================
# Slide 8: 局部E-R图
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "02")
add_page_title(slide, "局部E-R图设计", "4个局部视图")
ers = [
    ("视图1: 用户-账户", "User 1:n Account\n用户拥有多个资金账户"),
    ("视图2: 交易-类别", "Account 1:n Transaction\nCategory 1:n Transaction\nCategory自引用(父子层级)"),
    ("视图3: 预算管理", "User 1:n Budget\nCategory 1:n Budget\n按月按类别设定预算"),
    ("视图4: 资产负债", "User 1:n AssetLiability\n资产与负债统一管理"),
]
for i, (title, content) in enumerate(ers):
    col = i % 2; row = i // 2
    add_card(slide, 0.5 + col * 6.3, 1.6 + row * 2.8, 6.0, 2.5, title, content)

# =====================================
# Slide 9: 全局E-R图
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "02")
add_page_title(slide, "全局集成E-R图", "6个实体 · 9个联系")
er_text = (
    "User ───1:n─── Account          User ───1:n─── Category\n"
    "User ───1:n─── Transaction      User ───1:n─── Budget\n"
    "User ───1:n─── AssetLiability   Account ───1:n─── Transaction\n"
    "Category ───1:n─── Transaction  Category ───1:n─── Budget\n"
    "Category ───1:n─── Category (自引用，父子层级)"
)
add_card(slide, 0.5, 1.6, 8, 3.5, "关系汇总", er_text)
add_card(slide, 9, 1.6, 3.8, 3.5, "设计要点",
    "• 全部为1:n联系，无m:n\n"
    "• 自引用实现类别层级\n"
    "• 余额冗余存储(触发器维护)\n"
    "• 转账=支出+收入两笔记录")

# =====================================
# Slide 10: 逻辑结构 - 章节页
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
add_textbox(slide, 0.8, 2.5, 3, 1, "03", font_size=72, color=GOLD, bold=True)
add_textbox(slide, 0.8, 3.5, 6, 0.8, "逻辑结构设计", font_size=40, color=WHITE, bold=True)
add_textbox(slide, 0.8, 4.3, 6, 0.4, "LOGICAL DESIGN", font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 11: 关系模式
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "03")
add_page_title(slide, "关系模式转换", "6个关系模式 · 全部BCNF")
tables = [
    "① user_info(user_id PK, user_name, password_hash, create_time)",
    "② account(account_id PK, user_id FK, account_name, account_type, balance)",
    "③ category(category_id PK, user_id FK, category_name, category_type, parent_id FK)",
    "④ transaction_record(transaction_id PK, user_id FK, account_id FK, category_id FK, amount, trans_type, trans_date, remark)",
    "⑤ budget(budget_id PK, user_id FK, category_id FK, year_month, budget_amount) UNIQUE(user_id, category_id, year_month)",
    "⑥ asset_liability(item_id PK, user_id FK, item_name, item_type, amount, acquire_date)",
]
for i, t in enumerate(tables):
    add_textbox(slide, 0.5, 1.5 + i * 0.7, 12, 0.6, t, font_size=12, color=TEXT)

add_card(slide, 0.5, 5.8, 12, 1.2, "范式分析",
    "全部6表达到BCNF — 无部分依赖，无传递依赖。唯一有意冗余: account.balance (由Python后端/触发器维护，以空间换时间)")

# =====================================
# Slide 12: 用户视图
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "03")
add_page_title(slide, "用户子模式设计", "7个视图")
views = [
    "v_transaction_detail — 交易明细(显示账户名、类别名)",
    "v_account_balances — 各账户余额一览",
    "v_monthly_income_expense — 月度收支汇总",
    "v_category_expense_ratio — 各类别支出占比",
    "v_budget_status — 预算执行情况(实际 vs 预算)",
    "v_cash_flow_trend — 日现金流趋势",
    "v_net_worth — 净资产(资产-负债+账户余额)",
]
for i, v in enumerate(views):
    add_card(slide, 0.5 + (i % 2) * 6.3, 1.6 + (i // 2) * 1.7, 6.0, 1.4, v.split(" — ")[0], v.split(" — ")[1] if " — " in v else "")

# =====================================
# Slide 13: 物理结构 - 章节页
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
add_textbox(slide, 0.8, 2.5, 3, 1, "04", font_size=72, color=GOLD, bold=True)
add_textbox(slide, 0.8, 3.5, 6, 0.8, "物理结构设计", font_size=40, color=WHITE, bold=True)
add_textbox(slide, 0.8, 4.3, 6, 0.4, "PHYSICAL DESIGN", font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 14: 物理设计详情
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "04")
add_page_title(slide, "物理设计要点")
add_card(slide, 0.5, 1.5, 5.8, 2.5, "数据类型",
    "• 主键: SERIAL 自增\n• 金额: DECIMAL(12,2) 精确\n• 字符串: VARCHAR(n)\n• 日期: DATE | 时间戳: TIMESTAMP\n• 枚举替代: VARCHAR + CHECK")
add_card(slide, 6.8, 1.5, 5.8, 2.5, "索引设计 (16个)",
    "• 外键索引 (9个): 加速JOIN\n• 日期索引 (3个): 范围查询\n• 部分索引 (2个): 仅支出/收入\n• 辅助索引 (2个): 类别类型+预算年月")
add_card(slide, 0.5, 4.3, 12.3, 2.7, "约束设计",
    "PRIMARY KEY ×6 | FOREIGN KEY ×9(含1自引用) | CHECK ×6 | UNIQUE ×1\n"
    "账户类型: 现金/银行卡/电子钱包/投资账户 | 交易类型: 收入/支出/转账 | 项目类型: 资产/负债")

# =====================================
# Slide 15: 数据库实施 - 章节页
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
add_textbox(slide, 0.8, 2.5, 3, 1, "05", font_size=72, color=GOLD, bold=True)
add_textbox(slide, 0.8, 3.5, 6, 0.8, "数据库实施", font_size=40, color=WHITE, bold=True)
add_textbox(slide, 0.8, 4.3, 6, 0.4, "IMPLEMENTATION", font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 16: 建表与数据
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "05")
add_page_title(slide, "DDL建表 & 测试数据")
add_card(slide, 0.5, 1.5, 6.0, 3.5, "CREATE TABLE (DDL)",
    "6张数据表 + 主键/外键/CHECK/UNIQUE约束\n"
    "COMMENT ON 中文注释\n"
    "16个索引 (含部分索引)\n"
    "7个用户视图\n"
    "GaussDB兼容: 去掉了plpgsql函数/触发器\n"
    "余额维护由Flask后端Python代码实现")
add_card(slide, 7.0, 1.5, 5.8, 3.5, "INSERT 测试数据",
    "• 1个用户 (张三)\n"
    "• 5个账户 (现金/银行卡/支付宝/微信/股票)\n"
    "• 19个类别 (含父子层级)\n"
    "• 76笔交易 (2026.03~2026.06)\n"
    "• 4条月度预算\n"
    "• 6条资产负债记录\n"
    "共计 111 条测试记录")
add_card(slide, 0.5, 5.3, 12.3, 1.7, "Web应用",
    "Flask 后端: 15个REST API端点 | 前端: HTML+CSS+JS 单页应用 (与前端页面同风格配色)\n"
    "功能: 交易CRUD、转账、预算管理、财务报表（饼图/条形图/进度条）、资产负债查询")

# =====================================
# Slide 17: 运行与维护 - 章节页
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
add_textbox(slide, 0.8, 2.5, 3, 1, "06", font_size=72, color=GOLD, bold=True)
add_textbox(slide, 0.8, 3.5, 6, 0.8, "运行与维护", font_size=40, color=WHITE, bold=True)
add_textbox(slide, 0.8, 4.3, 6, 0.4, "OPERATION & MAINTENANCE", font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

# =====================================
# Slide 18: 运维详情
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide); add_sidebar_bar(slide); add_section_number(slide, "06")
add_page_title(slide, "备份、恢复与维护")
add_card(slide, 0.5, 1.5, 5.8, 2.5, "备份策略",
    "• gs_dump 全量备份 (每周)\n• WAL归档 (每日增量)\n• 支持时间点恢复(PITR)\n• cron定时任务自动化")
add_card(slide, 6.8, 1.5, 5.8, 2.5, "日常维护",
    "• VACUUM ANALYZE (每周)\n• 余额一致性校验 (每月)\n• 慢查询分析 (每季)\n• 索引效率检查")
add_card(slide, 0.5, 4.3, 5.8, 2.5, "已解决问题",
    "• 余额一致性 → 触发器+后端双保险\n• 转账原子性 → Python事务\n• 金额精度 → DECIMAL(12,2)\n• 预算唯一性 → UNIQUE约束")
add_card(slide, 6.8, 4.3, 5.8, 2.5, "改进设想",
    "• 多用户登录与权限\n• 周期性交易自动生成\n• 图形化报表(柱/饼/趋势图)\n• CSV/Excel导出\n• 银行账单导入")

# =====================================
# Slide 19: 总结
# =====================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEXT)
shape = slide.shapes.add_shape(1, Inches(0), Inches(0), W, Inches(0.08))
shape.fill.solid(); shape.fill.fore_color.rgb = GOLD; shape.line.fill.background()
add_textbox(slide, 1.5, 1.8, 10, 1, "总结与展望", font_size=42, color=WHITE, bold=True)
add_textbox(slide, 1.5, 3.0, 10, 3,
    "✅ 完成了个人理财管理系统的完整数据库设计与实现\n"
    "✅ 涵盖: 需求分析 → 概念模型 → 逻辑模型 → 物理模型 → 实施 → 运维\n"
    "✅ DBMS: GaussDB (PostgreSQL兼容)  |  客户端: DBeaver\n"
    "✅ Web应用: Flask + HTML/CSS/JS (前端配色统一)\n"
    "✅ 6张表 + 16索引 + 7视图 + 15个API + 完整测试数据\n\n"
    "后续可扩展: 多用户、移动端、AI理财建议、银行账单导入",
    font_size=14, color=RGBColor(0x9B, 0xAA, 0x9F))

add_textbox(slide, 1.5, 6.4, 10, 0.4, "数据库系统原理 · 课程设计  |  2026年6月", font_size=11, color=RGBColor(0x6B, 0x7B, 0x71))

# 保存
out_path = r'c:\Users\dwt\Desktop\数据库课设\个人理财管理系统_答辩PPT.pptx'
prs.save(out_path)
print(f"PPT已生成: {out_path}")
