# tender-document-analyzer

招标文件全面分析工具。读取招标文件的 Word/PDF，按六步法对资质(A类)、响应文件(B类)、商务条款(C类)、技术条款(D类)进行系统性审查，输出《招标文件分析报告》和《废标条款核查对照表》两份 DOCX 文档。

## 触发词

- 分析招标文件
- 招标文件审查
- 审核招标文件
- 投标审查
- 帮我看看这个招标

## 功能

- 支持 Word、PDF、TXT 格式招标文件
- 四维系统性审查（A/B/C/D 四类废标条款）
- 输出《招标文件分析报告》
- 输出《废标条款核查对照表》
- 自动保存至桌面

## 文件结构

```
tender-document-analyzer/
├── SKILL.md           # Skill 定义文件
└── scripts/
    └── md_to_docx.py # Markdown 转 DOCX 脚本
```