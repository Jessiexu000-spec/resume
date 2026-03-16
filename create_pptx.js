const pptxgen = require("pptxgenjs");

// Create presentation
let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "OpenClaw 开源替代品深度研究";
pres.author = "Research Team";

// Color palette - Ocean Gradient theme
const colors = {
  primary: "065A82",
  secondary: "1C7293",
  accent: "21295C",
  light: "F5F8FA",
  white: "FFFFFF",
  text: "1E293B",
  muted: "64748B"
};

// ========== Slide 1: Title ==========
let slide1 = pres.addSlide();
slide1.background = { color: colors.primary };

// Decorative shape
slide1.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.2,
  fill: { color: colors.accent }
});

slide1.addText("OpenClaw 开源替代品", {
  x: 0.5, y: 1.5, w: 9, h: 1,
  fontSize: 44, fontFace: "Arial", color: colors.white, bold: true, align: "center"
});

slide1.addText("深度研究：PicoClaw / NanoBot / ZeroClaw / NanoClaw", {
  x: 0.5, y: 2.6, w: 9, h: 0.6,
  fontSize: 20, fontFace: "Arial", color: "CADCFC", align: "center"
});

slide1.addShape(pres.shapes.LINE, {
  x: 3, y: 3.5, w: 4, h: 0,
  line: { color: "CADCFC", width: 2 }
});

slide1.addText("异同优劣分析报告", {
  x: 0.5, y: 4, w: 9, h: 0.5,
  fontSize: 18, fontFace: "Arial", color: "CADCFC", align: "center"
});

slide1.addText("2026年3月", {
  x: 0.5, y: 5, w: 9, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: "94A3B8", align: "center"
});

// ========== Slide 2: Background ==========
let slide2 = pres.addSlide();
slide2.background = { color: colors.light };

// Title area
slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.1,
  fill: { color: colors.primary }
});
slide2.addText("研究背景", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 32, fontFace: "Arial", color: colors.white, bold: true
});

// Content cards
const bgItems = [
  { title: "OpenClaw 起源", desc: "前身为 Clawdbot/Moltbot，2026年成为GitHub历史上增长最快的开源项目，星标突破31万" },
  { title: "发展动因", desc: "原版OpenClaw资源占用高(>1GB内存)，启动慢(>500秒)，推动轻量化替代方案涌现" },
  { title: "生态形成", desc: "从OpenClaw衍生出PicoClaw、NanoBot、ZeroClaw、NanoClaw四条演化路径" }
];

bgItems.forEach((item, i) => {
  const yPos = 1.4 + i * 1.3;
  slide2.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: yPos, w: 9, h: 1.1,
    fill: { color: colors.white },
    shadow: { type: "outer", color: "000000", blur: 4, offset: 2, angle: 135, opacity: 0.1 }
  });
  slide2.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: yPos, w: 0.08, h: 1.1,
    fill: { color: colors.secondary }
  });
  slide2.addText(item.title, {
    x: 0.8, y: yPos + 0.15, w: 8.5, h: 0.4,
    fontSize: 16, fontFace: "Arial", color: colors.primary, bold: true, margin: 0
  });
  slide2.addText(item.desc, {
    x: 0.8, y: yPos + 0.55, w: 8.5, h: 0.45,
    fontSize: 13, fontFace: "Arial", color: colors.text, margin: 0
  });
});

// ========== Slide 3: Overview Table ==========
let slide3 = pres.addSlide();
slide3.background = { color: colors.light };

slide3.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.1,
  fill: { color: colors.primary }
});
slide3.addText("项目全景对比", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 32, fontFace: "Arial", color: colors.white, bold: true
});

// Table data
const tableData = [
  [
    { text: "项目", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "团队", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "语言", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "代码量", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "星标", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "许可证", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } }
  ],
  [
    { text: "OpenClaw", options: { bold: true, align: "center", fill: { color: "E0F2FE" } } },
    { text: "OpenClaw Foundation", options: { align: "center" } },
    { text: "TypeScript", options: { align: "center" } },
    { text: "~50万行", options: { align: "center" } },
    { text: "310K+", options: { align: "center", color: "059669", bold: true } },
    { text: "MIT", options: { align: "center" } }
  ],
  [
    { text: "PicoClaw", options: { bold: true, align: "center", fill: { color: "FEF3C7" } } },
    { text: "中国团队", options: { align: "center" } },
    { text: "Go", options: { align: "center", color: "0284C7", bold: true } },
    { text: "~4000行", options: { align: "center" } },
    { text: "12K+", options: { align: "center", color: "059669" } },
    { text: "MIT", options: { align: "center" } }
  ],
  [
    { text: "NanoBot", options: { bold: true, align: "center", fill: { color: "DCFCE7" } } },
    { text: "香港大学(HKUDS)", options: { align: "center" } },
    { text: "Python", options: { align: "center", color: "7C3AED", bold: true } },
    { text: "~4000行", options: { align: "center" } },
    { text: "33.9K", options: { align: "center", color: "059669", bold: true } },
    { text: "MIT", options: { align: "center" } }
  ],
  [
    { text: "ZeroClaw", options: { bold: true, align: "center", fill: { color: "FCE7F3" } } },
    { text: "ZeroClaw Labs", options: { align: "center" } },
    { text: "Rust", options: { align: "center", color: "EA580C", bold: true } },
    { text: "~10万行", options: { align: "center" } },
    { text: "27.3K", options: { align: "center", color: "059669" } },
    { text: "Apache-2.0/MIT", options: { align: "center" } }
  ],
  [
    { text: "NanoClaw", options: { bold: true, align: "center", fill: { color: "F3E8FF" } } },
    { text: "独立开发者", options: { align: "center" } },
    { text: "Node.js", options: { align: "center", color: "65A30D", bold: true } },
    { text: "~500行", options: { align: "center", color: "059669", bold: true } },
    { text: "6.7K", options: { align: "center", color: "059669" } },
    { text: "MIT", options: { align: "center" } }
  ]
];

slide3.addTable(tableData, {
  x: 0.3, y: 1.3, w: 9.4, h: 3.5,
  colW: [1.3, 1.8, 1.3, 1.1, 1.1, 1.5],
  border: { pt: 0.5, color: "CBD5E1" },
  fontFace: "Arial",
  fontSize: 11
});

// Key insight
slide3.addText("关键洞察：替代项目代码量比OpenClaw减少90%以上，实现轻量化目标", {
  x: 0.5, y: 5.1, w: 9, h: 0.4,
  fontSize: 12, fontFace: "Arial", color: colors.muted, italic: true
});

// ========== Slide 4: Performance ==========
let slide4 = pres.addSlide();
slide4.background = { color: colors.light };

slide4.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.1,
  fill: { color: colors.primary }
});
slide4.addText("性能对比", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 32, fontFace: "Arial", color: colors.white, bold: true
});

// Performance table
const perfData = [
  [
    { text: "指标", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "OpenClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "PicoClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "NanoBot", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "ZeroClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "NanoClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } }
  ],
  [
    { text: "内存占用", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: ">1GB", options: { align: "center" } },
    { text: "<10MB", options: { align: "center", color: "059669", bold: true } },
    { text: "~100MB", options: { align: "center" } },
    { text: "<5MB", options: { align: "center", color: "059669", bold: true } },
    { text: "~50MB", options: { align: "center" } }
  ],
  [
    { text: "启动时间", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: ">500s", options: { align: "center" } },
    { text: "<1s", options: { align: "center", color: "059669", bold: true } },
    { text: "~30s", options: { align: "center" } },
    { text: "<10ms", options: { align: "center", color: "059669", bold: true } },
    { text: "~5s", options: { align: "center" } }
  ],
  [
    { text: "二进制大小", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "~28MB", options: { align: "center" } },
    { text: "~15MB", options: { align: "center" } },
    { text: "N/A", options: { align: "center" } },
    { text: "8.8MB", options: { align: "center", color: "059669", bold: true } },
    { text: "N/A", options: { align: "center" } }
  ],
  [
    { text: "硬件成本", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "$599+", options: { align: "center" } },
    { text: "$10", options: { align: "center", color: "059669", bold: true } },
    { text: "$50+", options: { align: "center" } },
    { text: "$20+", options: { align: "center" } },
    { text: "$50+", options: { align: "center" } }
  ]
];

slide4.addTable(perfData, {
  x: 0.3, y: 1.3, w: 9.4, h: 2.8,
  colW: [1.3, 1.6, 1.6, 1.6, 1.6, 1.5],
  border: { pt: 0.5, color: "CBD5E1" },
  fontFace: "Arial",
  fontSize: 11
});

// Chart
slide4.addChart(pres.charts.BAR, [
  {
    name: "内存占用(MB)",
    labels: ["OpenClaw", "PicoClaw", "NanoBot", "ZeroClaw", "NanoClaw"],
    values: [1024, 10, 100, 5, 50]
  }
], {
  x: 0.5, y: 4.2, w: 9, h: 2.5,
  barDir: "col",
  chartColors: [colors.accent, "22C55E", "3B82F6", "F59E0B", "8B5CF6"],
  showValue: true,
  valGridLine: { color: "E2E8F0", size: 0.5 },
  catGridLine: { style: "none" },
  showLegend: false,
  catAxisLabelColor: colors.muted,
  valAxisLabelColor: colors.muted
});

// ========== Slide 5: Features ==========
let slide5 = pres.addSlide();
slide5.background = { color: colors.light };

slide5.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.1,
  fill: { color: colors.primary }
});
slide5.addText("功能特性对比", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 32, fontFace: "Arial", color: colors.white, bold: true
});

// Feature comparison table
const featData = [
  [
    { text: "特性", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "PicoClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "NanoBot", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "ZeroClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } },
    { text: "NanoClaw", options: { fill: { color: colors.primary }, color: colors.white, bold: true, align: "center" } }
  ],
  [
    { text: "模型支持", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "多模型", options: { align: "center" } },
    { text: "11+", options: { align: "center", color: "059669", bold: true } },
    { text: "20+", options: { align: "center", color: "059669", bold: true } },
    { text: "Claude专用", options: { align: "center" } }
  ],
  [
    { text: "平台接入", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "10+", options: { align: "center" } },
    { text: "10+", options: { align: "center" } },
    { text: "15+", options: { align: "center", color: "059669", bold: true } },
    { text: "WhatsApp", options: { align: "center" } }
  ],
  [
    { text: "容器隔离", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "沙箱", options: { align: "center" } },
    { text: "不支持", options: { align: "center" } },
    { text: "Docker", options: { align: "center" } },
    { text: "Linux容器", options: { align: "center", color: "059669", bold: true } }
  ],
  [
    { text: "MCP支持", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "支持", options: { align: "center", color: "059669" } },
    { text: "支持", options: { align: "center", color: "059669" } },
    { text: "支持", options: { align: "center", color: "059669" } },
    { text: "不支持", options: { align: "center" } }
  ],
  [
    { text: "定时任务", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "支持", options: { align: "center", color: "059669" } },
    { text: "支持", options: { align: "center", color: "059669" } },
    { text: "支持", options: { align: "center", color: "059669" } },
    { text: "支持", options: { align: "center", color: "059669" } }
  ],
  [
    { text: "记忆系统", options: { bold: true, align: "center", fill: { color: "F1F5F9" } } },
    { text: "本地", options: { align: "center" } },
    { text: "持久化", options: { align: "center" } },
    { text: "分层", options: { align: "center" } },
    { text: "按组/SQLite", options: { align: "center", color: "059669", bold: true } }
  ]
];

slide5.addTable(featData, {
  x: 0.3, y: 1.2, w: 9.4, h: 3.2,
  colW: [1.8, 1.9, 1.9, 1.9, 1.9],
  border: { pt: 0.5, color: "CBD5E1" },
  fontFace: "Arial",
  fontSize: 11
});

// Note
slide5.addText("注：PicoClaw和ZeroClaw在硬件需求上最具优势；NanoBot在模型支持上最丰富；NanoClaw安全性最高", {
  x: 0.5, y: 4.6, w: 9, h: 0.4,
  fontSize: 11, fontFace: "Arial", color: colors.muted, italic: true
});

// ========== Slide 6: Each Project Detail ==========
let slide6 = pres.addSlide();
slide6.background = { color: colors.light };

slide6.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.1,
  fill: { color: colors.primary }
});
slide6.addText("各项目核心特点", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 32, fontFace: "Arial", color: colors.white, bold: true
});

// 2x2 Grid
const projects = [
  { name: "PicoClaw", color: "FEF3C7", accent: "F59E0B", desc: "AI自引导开发，Go语言重构，可在$10 RISC-V开发板运行，95%代码由AI生成" },
  { name: "NanoBot", color: "DCFCE7", accent: "22C55E", desc: "港大开源，研究友好，代码简洁易读，支持11+大模型和10+聊天平台" },
  { name: "ZeroClaw", color: "FCE7F3", accent: "EC4899", desc: "Rust原生打造，Trait驱动架构，极致性能(<5MB内存，<10ms启动)，零厂商锁定" },
  { name: "NanoClaw", color: "F3E8FF", accent: "A855F7", desc: "Claude Agent SDK驱动，容器隔离确保安全，按组记忆，单进程简洁设计" }
];

projects.forEach((p, i) => {
  const xPos = 0.3 + (i % 2) * 4.7;
  const yPos = 1.3 + Math.floor(i / 2) * 2.1;
  
  slide6.addShape(pres.shapes.RECTANGLE, {
    x: xPos, y: yPos, w: 4.4, h: 1.9,
    fill: { color: colors.white },
    shadow: { type: "outer", color: "000000", blur: 4, offset: 2, angle: 135, opacity: 0.1 }
  });
  slide6.addShape(pres.shapes.RECTANGLE, {
    x: xPos, y: yPos, w: 4.4, h: 0.5,
    fill: { color: p.accent }
  });
  slide6.addText(p.name, {
    x: xPos + 0.2, y: yPos + 0.1, w: 4, h: 0.4,
    fontSize: 16, fontFace: "Arial", color: colors.white, bold: true, margin: 0
  });
  slide6.addText(p.desc, {
    x: xPos + 0.2, y: yPos + 0.6, w: 4, h: 1.1,
    fontSize: 12, fontFace: "Arial", color: colors.text, margin: 0
  });
});

// ========== Slide 7: Use Cases ==========
let slide7 = pres.addSlide();
slide7.background = { color: colors.light };

slide7.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 1.1,
  fill: { color: colors.primary }
});
slide7.addText("适用场景分析", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 32, fontFace: "Arial", color: colors.white, bold: true
});

const scenarios = [
  { title: "嵌入式/IoT设备", projects: "PicoClaw / ZeroClaw", reason: "极低资源占用，可在$10-$20硬件上运行" },
  { title: "学习研究", projects: "NanoBot", reason: "代码简洁(~4000行)，Python实现，易于理解和修改" },
  { title: "企业级/生产环境", projects: "ZeroClaw / NanoClaw", reason: "安全性高(Rust/容器隔离)，稳定性强" },
  { title: "快速原型开发", projects: "PicoClaw / NanoBot", reason: "一键部署，开箱即用，配置简单" }
];

scenarios.forEach((s, i) => {
  const yPos = 1.3 + i * 1.05;
  slide7.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: yPos, w: 9, h: 0.9,
    fill: { color: colors.white },
    shadow: { type: "outer", color: "000000", blur: 3, offset: 1, angle: 135, opacity: 0.08 }
  });
  slide7.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: yPos, w: 0.08, h: 0.9,
    fill: { color: colors.secondary }
  });
  slide7.addText(s.title, {
    x: 0.8, y: yPos + 0.1, w: 3, h: 0.35,
    fontSize: 14, fontFace: "Arial", color: colors.primary, bold: true, margin: 0
  });
  slide7.addText("推荐: " + s.projects, {
    x: 0.8, y: yPos + 0.45, w: 4, h: 0.35,
    fontSize: 12, fontFace: "Arial", color: "059669", bold: true, margin: 0
  });
  slide7.addText(s.reason, {
    x: 4.5, y: yPos + 0.2, w: 4.8, h: 0.5,
    fontSize: 12, fontFace: "Arial", color: colors.text, margin: 0
  });
});

// ========== Slide 8: Summary ==========
let slide8 = pres.addSlide();
slide8.background = { color: colors.primary };

slide8.addText("总结与建议", {
  x: 0.5, y: 0.5, w: 9, h: 0.7,
  fontSize: 36, fontFace: "Arial", color: colors.white, bold: true
});

slide8.addShape(pres.shapes.LINE, {
  x: 0.5, y: 1.2, w: 2, h: 0,
  line: { color: "CADCFC", width: 3 }
});

const summaryItems = [
  "PicoClaw: 极致轻量化，硬件成本最低，适合嵌入式场景",
  "NanoBot: 代码最简洁，研究友好，模型支持最丰富",
  "ZeroClaw: 性能最优(Rust)，生产环境首选",
  "NanoClaw: 安全性最高，Claude深度集成"
];

summaryItems.forEach((item, i) => {
  slide8.addText(item, {
    x: 0.5, y: 1.5 + i * 0.7, w: 9, h: 0.5,
    fontSize: 16, fontFace: "Arial", color: "CADCFC"
  });
});

slide8.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 4.3, w: 9, h: 0.9,
  fill: { color: colors.accent }
});
slide8.addText("选择建议：根据硬件条件、功能需求和安全要求选择合适的项目，企业推荐ZeroClaw，个人用户推荐PicoClaw或NanoBot", {
  x: 0.7, y: 4.45, w: 8.6, h: 0.6,
  fontSize: 14, fontFace: "Arial", color: colors.white
});

// ========== Slide 9: Thank You ==========
let slide9 = pres.addSlide();
slide9.background = { color: colors.accent };

slide9.addText("谢谢观看", {
  x: 0.5, y: 2, w: 9, h: 1,
  fontSize: 48, fontFace: "Arial", color: colors.white, bold: true, align: "center"
});

slide9.addText("OpenClaw 开源替代品深度研究", {
  x: 0.5, y: 3.2, w: 9, h: 0.5,
  fontSize: 18, fontFace: "Arial", color: "CADCFC", align: "center"
});

slide9.addText("2026年3月", {
  x: 0.5, y: 5, w: 9, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: "94A3B8", align: "center"
});

// Save
pres.writeFile({ fileName: "/Users/leo/WorkBuddy/Claw/OpenClaw_Alternatives_Research.pptx" })
  .then(() => console.log("PPT created successfully!"))
  .catch(err => console.error(err));
