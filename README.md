# 招商顾问入职培训课件（虚构演练）

交付包包含 30 页可编辑 PPTX、对应 PDF、逐页原生讲师备注，以及可编辑 SVG 工作台线框。课件围绕虚构业务案例编写，不含真实客户、企业或经营报价。

## 文件

- `deliverables/advisor-training-deck.pptx`：可编辑课件，每页含讲师备注。
- `deliverables/advisor-training-deck.pdf`：由同一 PPTX 导出的阅读版，页码顺序对应。
- `deliverables/wireframe.svg`：可编辑的工作台界面线框源文件。
- `generate.py`：用于生成 PPTX 与 SVG 的脚本。
- `tests/test_deliverables.py`：覆盖页数、备注、状态来源、流程规则、PDF 对应、金额示例和线框标签。

## 章节与业务规则

八章：招商流程总览；线索分级 A/B/C 与跟进时限；官网线索处理；参观接待与需求挖掘；报价与合同；房态与预留；业绩口径；招商助理 Agent。A 级训练条件为意向明确且 3 个月内入驻。官网入会申请和官网参观预约入池后 1 个工作日内首次联系。预留最长 7 天。折扣超出本人权限需主管审批。AI 起草内容进入复核队列，不直接发送；AI 不计算金额，报价金额只能来自报价单。

课件完整列出 8 种线索状态：新线索、已联系、已预约参观、已到访、方案中、谈判中、已签约、已流失；以及 6 种来源：官网入会申请、官网参观预约、活动、转介绍、伙伴推荐、主动拓展。

## 生成与测试

使用 Python 3.11+。安装依赖并生成课件：

```sh
python -m pip install -r requirements.txt
python generate.py
```

PDF 由 LibreOffice 从生成的 PPTX 导出，确保分页与课件一致：

```sh
libreoffice --headless --convert-to pdf --outdir deliverables deliverables/advisor-training-deck.pptx
```

运行完整测试：

```sh
python -m pytest -q
```

当前交付验收记录：30 页，30 页均含非空原生讲师备注，PDF 为 30 页；完整运行命令及结果见交付正文。

## 口径边界

页面里的流程规则按工单要求制作；其他渠道响应 SLA、正式业绩计算与归因、合同模板和系统接口需由组织正式制度及上游系统确定。本包是培训课件与界面示意，不交付生产工作台或 Agent。所有界面均为线框，SVG 不连接任何系统。价格与金额仅允许使用明确标注为虚构的示例；本课件不展示经营报价。
