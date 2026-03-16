#!/usr/bin/env python3
import sys
sys.path.insert(0, '/Users/leo/Library/Python/3.9/lib/python3.9/site-packages')

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# Create presentation
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(5.625)

# Colors
PRIMARY = RGBColor(6, 90, 130)      # 065A82
SECONDARY = RGBColor(28, 114, 147)  # 1C7293
ACCENT = RGBColor(33, 41, 92)        # 21295C
WHITE = RGBColor(255, 255, 255)
LIGHT = RGBColor(245, 248, 250)
TEXT = RGBColor(30, 41, 59)
MUTED = RGBColor(100, 116, 139)

def add_title_slide(prs, title, subtitle):
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = PRIMARY
    shape.line.fill.background()
    
    # Top bar
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ACCENT
    shape.line.fill.background()
    
    # Title
    textbox = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(1))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    textbox = slide.shapes.add_textbox(Inches(0.5), Inches(2.6), Inches(9), Inches(0.6))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(202, 220, 252)
    p.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, title):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT
    shape.line.fill.background()
    
    # Title bar
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.1))
    shape.fill.solid()
    shape.fill.fore_color.rgb = PRIMARY
    shape.line.fill.background()
    
    # Title
    textbox = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.6))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE
    
    return slide

# Slide 1: Title
add_title_slide(prs, "OpenClaw 开源替代品", "深度研究：PicoClaw / NanoBot / ZeroClaw / NanoClaw\n异同优劣分析报告")

# Slide 2: Background
slide = add_content_slide(prs, "研究背景")

bg_items = [
    ("OpenClaw 起源", "前身为 Clawdbot/Moltbot，2026年成为GitHub历史上增长最快的开源项目，星标突破31万"),
    ("发展动因", "原版OpenClaw资源占用高(>1GB内存)，启动慢(>500秒)，推动轻量化替代方案涌现"),
    ("生态形成", "从OpenClaw衍生出PicoClaw、NanoBot、ZeroClaw、NanoClaw四条演化路径")
]

for i, (title, desc) in enumerate(bg_items):
    y = Inches(1.4 + i * 1.3)
    # Card
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), y, Inches(9), Inches(1.1))
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.fill.background()
    # Accent bar
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), y, Inches(0.08), Inches(1.1))
    shape.fill.solid()
    shape.fill.fore_color.rgb = SECONDARY
    shape.line.fill.background()
    # Title
    textbox = slide.shapes.add_textbox(Inches(0.8), y + Inches(0.15), Inches(8.5), Inches(0.4))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = PRIMARY
    # Desc
    textbox = slide.shapes.add_textbox(Inches(0.8), y + Inches(0.55), Inches(8.5), Inches(0.45))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = desc
    p.font.size = Pt(13)
    p.font.color.rgb = TEXT

# Slide 3: Overview Table
slide = add_content_slide(prs, "项目全景对比")

# Table
rows = 6
cols = 6
left = Inches(0.3)
top = Inches(1.3)
width = Inches(9.4)
height = Inches(0.5)

table = slide.shapes.add_table(rows, cols, left, top, width, height).table

# Headers
headers = ["项目", "团队", "语言", "代码量", "星标", "许可证"]
for i, h in enumerate(headers):
    cell = table.cell(0, i)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = PRIMARY
    cell.text_frame.paragraphs[0].font.color.rgb = WHITE
    cell.text_frame.paragraphs[0].font.bold = True

# Data
data = [
    ["OpenClaw", "OpenClaw Foundation", "TypeScript", "~50万行", "310K+", "MIT"],
    ["PicoClaw", "中国团队", "Go", "~4000行", "12K+", "MIT"],
    ["NanoBot", "香港大学(HKUDS)", "Python", "~4000行", "33.9K", "MIT"],
    ["ZeroClaw", "ZeroClaw Labs", "Rust", "~10万行", "27.3K", "Apache-2.0/MIT"],
    ["NanoClaw", "独立开发者", "Node.js", "~500行", "6.7K", "MIT"]
]

for r, row_data in enumerate(data):
    for c, val in enumerate(row_data):
        cell = table.cell(r+1, c)
        cell.text = val
        cell.text_frame.paragraphs[0].font.size = Pt(11)

# Set column widths
col_widths = [Inches(1.3), Inches(1.8), Inches(1.3), Inches(1.1), Inches(1.1), Inches(1.5)]
for i, w in enumerate(col_widths):
    table.columns[i].width = w

# Slide 4: Performance
slide = add_content_slide(prs, "性能对比")

# Table
rows = 5
cols = 6
table = slide.shapes.add_table(rows, cols, Inches(0.3), Inches(1.3), Inches(9.4), Inches(0.5)).table

perf_headers = ["指标", "OpenClaw", "PicoClaw", "NanoBot", "ZeroClaw", "NanoClaw"]
for i, h in enumerate(perf_headers):
    cell = table.cell(0, i)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = PRIMARY
    cell.text_frame.paragraphs[0].font.color.rgb = WHITE
    cell.text_frame.paragraphs[0].font.bold = True

perf_data = [
    ["内存占用", ">1GB", "<10MB", "~100MB", "<5MB", "~50MB"],
    ["启动时间", ">500s", "<1s", "~30s", "<10ms", "~5s"],
    ["二进制大小", "~28MB", "~15MB", "N/A", "8.8MB", "N/A"],
    ["硬件成本", "$599+", "$10", "$50+", "$20+", "$50+"]
]

for r, row_data in enumerate(perf_data):
    for c, val in enumerate(row_data):
        cell = table.cell(r+1, c)
        cell.text = val
        cell.text_frame.paragraphs[0].font.size = Pt(11)

# Slide 5: Features
slide = add_content_slide(prs, "功能特性对比")

rows = 7
cols = 5
table = slide.shapes.add_table(rows, cols, Inches(0.3), Inches(1.2), Inches(9.4), Inches(0.45)).table

feat_headers = ["特性", "PicoClaw", "NanoBot", "ZeroClaw", "NanoClaw"]
for i, h in enumerate(feat_headers):
    cell = table.cell(0, i)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = PRIMARY
    cell.text_frame.paragraphs[0].font.color.rgb = WHITE
    cell.text_frame.paragraphs[0].font.bold = True

feat_data = [
    ["模型支持", "多模型", "11+", "20+", "Claude专用"],
    ["平台接入", "10+", "10+", "15+", "WhatsApp"],
    ["容器隔离", "沙箱", "不支持", "Docker", "Linux容器"],
    ["MCP支持", "支持", "支持", "支持", "不支持"],
    ["定时任务", "支持", "支持", "支持", "支持"],
    ["记忆系统", "本地", "持久化", "分层", "按组/SQLite"]
]

for r, row_data in enumerate(feat_data):
    for c, val in enumerate(row_data):
        cell = table.cell(r+1, c)
        cell.text = val
        cell.text_frame.paragraphs[0].font.size = Pt(11)

# Slide 6: Project Details
slide = add_content_slide(prs, "各项目核心特点")

projects = [
    ("PicoClaw", "FEF3C7", "F59E0B", "AI自引导开发，Go语言重构，可在$10 RISC-V开发板运行，95%代码由AI生成"),
    ("NanoBot", "DCFCE7", "22C55E", "港大开源，研究友好，代码简洁易读，支持11+大模型和10+聊天平台"),
    ("ZeroClaw", "FCE7F3", "EC4899", "Rust原生打造，Trait驱动架构，极致性能(<5MB内存，<10ms启动)，零厂商锁定"),
    ("NanoClaw", "F3E8FF", "A855F7", "Claude Agent SDK驱动，容器隔离确保安全，按组记忆，单进程简洁设计")
]

for i, (name, bg_color, accent_color, desc) in enumerate(projects):
    x = Inches(0.3 + (i % 2) * 4.7)
    y = Inches(1.3 + (i // 2) * 2.1)
    
    # Card
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(4.4), Inches(1.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.fill.background()
    
    # Header
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(4.4), Inches(0.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(int(accent_color[0:2], 16), int(accent_color[2:4], 16), int(accent_color[4:6], 16))
    shape.line.fill.background()
    
    # Name
    textbox = slide.shapes.add_textbox(x + Inches(0.2), y + Inches(0.1), Inches(4), Inches(0.4))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = name
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = WHITE
    
    # Desc
    textbox = slide.shapes.add_textbox(x + Inches(0.2), y + Inches(0.6), Inches(4), Inches(1.1))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = desc
    p.font.size = Pt(12)
    p.font.color.rgb = TEXT

# Slide 7: Use Cases
slide = add_content_slide(prs, "适用场景分析")

scenarios = [
    ("嵌入式/IoT设备", "PicoClaw / ZeroClaw", "极低资源占用，可在$10-$20硬件上运行"),
    ("学习研究", "NanoBot", "代码简洁(~4000行)，Python实现，易于理解和修改"),
    ("企业级/生产环境", "ZeroClaw / NanoClaw", "安全性高(Rust/容器隔离)，稳定性强"),
    ("快速原型开发", "PicoClaw / NanoBot", "一键部署，开箱即用，配置简单")
]

for i, (title, projects, reason) in enumerate(scenarios):
    y = Inches(1.3 + i * 1.05)
    
    # Card
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), y, Inches(9), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.fill.background()
    
    # Accent
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), y, Inches(0.08), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = SECONDARY
    shape.line.fill.background()
    
    # Title
    textbox = slide.shapes.add_textbox(Inches(0.8), y + Inches(0.1), Inches(3), Inches(0.35))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = PRIMARY
    
    # Projects
    textbox = slide.shapes.add_textbox(Inches(0.8), y + Inches(0.45), Inches(4), Inches(0.35))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = "推荐: " + projects
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = RGBColor(5, 150, 105)
    
    # Reason
    textbox = slide.shapes.add_textbox(Inches(4.5), y + Inches(0.2), Inches(4.8), Inches(0.5))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = reason
    p.font.size = Pt(12)
    p.font.color.rgb = TEXT

# Slide 8: Summary
slide_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(slide_layout)

shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
shape.fill.solid()
shape.fill.fore_color.rgb = PRIMARY
shape.line.fill.background()

textbox = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.7))
tf = textbox.text_frame
p = tf.paragraphs[0]
p.text = "总结与建议"
p.font.size = Pt(36)
p.font.bold = True
p.font.color.rgb = WHITE

# Line shape - using RECTANGLE as a workaround
shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.25), Inches(2), Inches(0.02))
shape.fill.background()
shape.line.color.rgb = RGBColor(202, 220, 252)
shape.line.width = Pt(3)

summary_items = [
    "PicoClaw: 极致轻量化，硬件成本最低，适合嵌入式场景",
    "NanoBot: 代码最简洁，研究友好，模型支持最丰富",
    "ZeroClaw: 性能最优(Rust)，生产环境首选",
    "NanoClaw: 安全性最高，Claude深度集成"
]

for i, item in enumerate(summary_items):
    textbox = slide.shapes.add_textbox(Inches(0.5), Inches(1.5 + i * 0.7), Inches(9), Inches(0.5))
    tf = textbox.text_frame
    p = tf.paragraphs[0]
    p.text = item
    p.font.size = Pt(16)
    p.font.color.rgb = RGBColor(202, 220, 252)

shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(4.3), Inches(9), Inches(0.9))
shape.fill.solid()
shape.fill.fore_color.rgb = ACCENT
shape.line.fill.background()

textbox = slide.shapes.add_textbox(Inches(0.7), Inches(4.45), Inches(8.6), Inches(0.6))
tf = textbox.text_frame
p = tf.paragraphs[0]
p.text = "选择建议：根据硬件条件、功能需求和安全要求选择合适的项目，企业推荐ZeroClaw，个人用户推荐PicoClaw或NanoBot"
p.font.size = Pt(14)
p.font.color.rgb = WHITE

# Slide 9: Thank You
slide_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(slide_layout)

shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
shape.fill.solid()
shape.fill.fore_color.rgb = ACCENT
shape.line.fill.background()

textbox = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1))
tf = textbox.text_frame
p = tf.paragraphs[0]
p.text = "谢谢观看"
p.font.size = Pt(48)
p.font.bold = True
p.font.color.rgb = WHITE
p.alignment = PP_ALIGN.CENTER

textbox = slide.shapes.add_textbox(Inches(0.5), Inches(3.2), Inches(9), Inches(0.5))
tf = textbox.text_frame
p = tf.paragraphs[0]
p.text = "OpenClaw 开源替代品深度研究"
p.font.size = Pt(18)
p.font.color.rgb = RGBColor(202, 220, 252)
p.alignment = PP_ALIGN.CENTER

textbox = slide.shapes.add_textbox(Inches(0.5), Inches(5), Inches(9), Inches(0.4))
tf = textbox.text_frame
p = tf.paragraphs[0]
p.text = "2026年3月"
p.font.size = Pt(14)
p.font.color.rgb = RGBColor(148, 163, 184)
p.alignment = PP_ALIGN.CENTER

# Save
output_path = "/Users/leo/WorkBuddy/Claw/OpenClaw_Alternatives_Research.pptx"
prs.save(output_path)
print(f"PPT created: {output_path}")
