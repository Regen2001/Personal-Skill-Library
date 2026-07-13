# Personal Skill Library

面向 AI agent 的通用技能库——兼容 Claude Code、Hermes、OpenClaw 等支持 skill 机制的 agent 平台。每个 skill 自包含 `SKILL.md`（agent 指令）与配套脚本，按需取用。

## 技能一览


| 技能                              | 用途                                                                                                                 |
| ----------------------------------- | ---------------------------------------------------------------------------------------------------------------------- |
| **[lark-cli-use](lark-cli-use/)** | 飞书/Lark 能力路由总机——操作飞书文档、表格、云盘、审批、任务、会议、消息等，先经此路由选定具体子 skill，再执行命令 |
| **[docx-export](docx-export/)**   | Word 文档生成——公文（GB/T 9704-2012，红头/国标）/ 日常论文式（GB/T 7713.2-2022）两套排版                           |

各技能的详细说明见其自带的 README.md。

## 许可

本仓库的 skill 编排、路由逻辑、文档生成脚本为原创内容。

`lark-cli-use/lark-skill/` 目录下的子 skill 源自 [lark-cli](https://github.com/larksuite/cli) 官方随附文档，版权归其原作者所有。
