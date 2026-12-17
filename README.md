# 数字化水平评测报告编制 Skill

`digitalization-evaluation-report` 是一个用于生成中小企业数字化水平评测报告的标准 Codex Skill。它根据：

- 评测报告模板（`.docx`）
- 现场评测打分表（`.xlsx`）
- 企业评测验收汇编（旧版 `.doc`）

自动完成15个数字化基础、管理及成效采集项、16个数字化经营场景、3.3定级表、第四章分数和佐证材料，并保持模板原有字体、字号、加粗、下划线及表格格式。

## 主要能力

- 解析旧版 Word 97 `.doc` 的正文、段落图片锚点和嵌入图片
- 从现场打分表提取打“√”的选项、单项分、汇总分和综合等级
- 按模板生成完整 DOCX
- 生成前检查图片锚点差值，防止缺图导致后续图片整体错位
- 生成后校验分数、字段、字体、场景描述、图片居中、单倍行距和 OOXML 完整性

## 环境依赖

- Python 3.10+
- `python-docx`
- `openpyxl`
- `Pillow`

安装依赖：

```bash
python -m pip install python-docx openpyxl Pillow
```

## 安装

### Windows PowerShell

```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.codex\skills"
git clone https://github.com/liyuzhan/digitalization-evaluation-report.git `
  "$env:USERPROFILE\.codex\skills\digitalization-evaluation-report"
```

### macOS / Linux

```bash
mkdir -p ~/.codex/skills
git clone https://github.com/liyuzhan/digitalization-evaluation-report.git \
  ~/.codex/skills/digitalization-evaluation-report
```

重新启动 Codex 后即可发现该 Skill。

## 使用

在 Codex 中附上三份输入文件并输入：

```text
使用 $digitalization-evaluation-report，根据附件中的评测报告模板、现场打分表和验收汇编生成完整评测报告。
```

详细执行规则、脚本调用方式及异常处理见 [SKILL.md](SKILL.md)。

## 更新

```bash
cd ~/.codex/skills/digitalization-evaluation-report
git pull --ff-only
```

## 许可

本项目采用 [MIT License](LICENSE)。任何人都可以免费使用、复制、修改、合并、发布、分发、再许可和销售本软件，但需保留版权和许可声明。
