# FactSet 每周盈利追踪（factset-monitor）

**中文** | [English](README.en.md)

一个 Claude 技能：把 FactSet 每周发布的 Earnings Insight 变成一张可以长期追踪的 Google 表格和一份 Google 文档报告。它回答三个问题：

- 哪些板块的盈利增速跑赢标普500
- 各板块的季度盈利增速是什么趋势
- 分析师对接下来几个季度和明年的预测，是在上调还是在下调

> **这个仓库不含任何 FactSet 的数据。** 没有周报 PDF、数字、文章摘要，也没有从周报里取出来的字形图片。你要用自己下载的周报生成自己的数据，只供自己分析，不要转发或公开。本项目和 FactSet 没有关系。

## 它做什么

- **读周报。** 周报里的图是图片，程序逐个识别图上的数字，再用柱子的高度和正文核对。每期大约 400 个数字。
- **更新表格。** 12 页，全部用公式算：总览、全年、单个板块、每周要点、财报季、板块增速、板块修正、板块估值、大盘等。
- **独立核对。** 另一个程序不用表里的公式，从原始数据把 8,000 多个公式格重新算一遍，逐格比较。
- **更新报告。** 只改有变化的句子和表格，文档的链接不变，你自己改过的地方会先认出来。
- **写汇总邮件（可选）。** 和上一期比，列出各板块的变化。

它只整理事实，不给买卖建议，不收录目标价和评级。

## 需要什么

- Claude（Claude Code，或者支持技能的 Claude 应用），连接 Google Drive、Sheets 和 Docs；发邮件还要 Gmail
- Python 3，以及 `pip install python-docx openpyxl numpy pillow`
- poppler 和 curl，例如 `apt-get install poppler-utils curl`
- 标普500、11 个行业 ETF 的收盘价和 10 年期美债收益率，来源不限，例如 FMP

## 安装

```
git clone https://github.com/hulkbai-beep/factset-monitor ~/.claude/skills/factset-monitor
```

然后对 Claude 说：“用 factset-monitor 帮我建一套 FactSet 追踪”。以后每周说：“更新这周的 FactSet 追踪”。

## 第一次要花的功夫

第一次比以后每周的更新费时得多，因为有两件事不能放在公开仓库里，要自己做：

1. **教程序认字。** 字形字典是从 FactSet 的 PDF 里取的，所以这里没有。第一期要看图认大约 200 个小图片，Claude 会分几轮做完，以后每个季度只多几个。
2. **补历史数据。** 表格要有连续四个季度的板块增速，至少要读七八个月的周报，最好有一年。

步骤见 [references/setup.md](references/setup.md) 和 [references/reader.md](references/reader.md)。

## 你的数据放在哪里

放在你自己选的一个私人文件夹里，不在这个仓库里。如果选的文件夹在某个 git 仓库里，又没有被忽略，程序会拒绝使用。表格和文档的 ID、邮箱都写在那个文件夹的 `config.json` 里。

## 目录

```
SKILL.md               给 Claude 看的说明：规则、流程、该读哪一份参考
references/
  setup.md             第一次怎么建
  weekly.md            每周怎么更新，换季度、换年、更正版怎么处理
  method.md            数字怎么算，哪些地方容易弄错
  reader.md            怎么教程序认图上的数字
assets/
  tracker_template.xlsx  空的表格模板，只有公式和格式，年份是占位的
scripts/               程序，每个文件开头都写了用法
tests/                 离线测试，用的是编造的数字
config.example.json    配置的样子
```

## 测试

```
python3 -m unittest discover tests
```

测试不联网，也不用 FactSet 的数据。

## 容易弄错的两点

- **不能拿两期报告的数字直接相减来看上调还是下调。** FactSet 有时会重算以前的预期。“板块修正”一页会把重算的部分扣掉。
- **行业 ETF 的涨跌不等于板块的涨跌。** ETF 对单只股票有权重上限，有时差很多个百分点。

详细的算法见 [references/method.md](references/method.md)。

> 这是整理数据的工具，不构成投资建议。数字可能有误，重要的请对照原报告。

## 许可证

程序、模板和说明用 [MIT 许可证](LICENSE)。它不包括 FactSet 的周报和数据，那些仍归 FactSet 所有。
