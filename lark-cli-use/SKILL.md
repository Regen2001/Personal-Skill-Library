---
name: lark-cli-use
description: 飞书/Lark 能力总入口与路由总机。凡涉及飞书/Lark/Feishu——云文档(docx/wiki)、多维表格(base/bitable)、电子表格(sheets)、云盘(drive)、知识库(wiki)、即时消息(im/群聊/卡片)、邮箱(mail)、日历日程(calendar)、视频会议(vc/会中)、妙记(minutes)、会议纪要(note)、审批(approval)、任务待办(task)、OKR、考勤、通讯录找人(open_id)、幻灯片(slides)、画板(whiteboard)、Markdown文件、妙搭应用(spark/miaoda)、实时事件监听、认证授权，或给出 feishu.cn / larksuite / doubao.com 的 /docx/ /wiki/ /sheets/ /base/ /slides/ 等 URL/token 时，先读本 skill 选定具体子 skill 再操作。这是使用 lark-cli 前的必经路由层。
---

# lark-cli 使用总机（路由层）

本 skill 是使用飞书/Lark 能力的**唯一入口**。27 个具体 lark 子 skill 的用法细节，首选 `lark-cli skills read <name>`（见下）。

子 skill 的本地离线副本（可选）位于本目录下的 `lark-skill/`。**如果该目录不存在或内容不完整**，从 lark-cli 官方仓库拉取：

```bash
# 克隆官方仓库到临时目录，取其 skills/ 目录作为本地 lark-skill/
git clone --depth 1 https://github.com/larksuite/cli /tmp/lark-cli
cp -r /tmp/lark-cli/skills lark-skill
rm -rf /tmp/lark-cli
```

拉取完成后，本 skill 的离线索引即可使用。注意：离线副本可能与 CLI 版本略有漂移，**实际操作前仍首选 `lark-cli skills read <name>`** 拿版本匹配的用法。

## 铁律（先看这里）

1. **lark-cli 本地直接调用**：本机已安装 lark-cli，直接 `lark-cli <args>` 执行即可。
2. **命令语法以 CLI 为准，不靠猜**：操作前先跑 `lark-cli skills read <skill> [ref路径]` 拿版本匹配的用法。例：`lark-cli skills read lark-doc references/lark-doc-create.md`。
3. **子命令带 `+` 前缀**：如 `lark-cli drive +create-folder`、`lark-cli docs +create`，不是 `create-folder`。
4. **高风险写操作需 `--yes`**：权限变更、删除等会要求确认，加 `--yes`。
5. **先认证后干活**：任何子 skill 操作前，认证/身份/scope 问题先查 `lark-shared`（`lark-cli skills read lark-shared`）。
6. **别臆造参数**：`--help` 看 flag，`lark-cli schema <path>` 看结构化入参（如 `lark-cli schema drive.permission.members.create`）。

## open_id / chat_id 别混用（易错）

- `ou_` 开头是**用户 open_id**——分享文档、改权限时 `member_type: openid` 填它。
- `oc_` 开头是**会话 ID（chat_id）**——给某人/群发消息时用。
- 权限/分享一律用 `ou_`；拿 open_id：`lark-cli contact +search-user --query "<姓名或邮箱>"`（详见 lark-contact）。

## 身份 user vs bot

- `--as user`：访问用户自己的资源（云盘、日历、邮箱等），需 `lark-cli auth login` 授权。默认多数场景用 user。
- `--as bot`：应用身份，看不到用户个人资源，创建的资源归 bot。仅在明确需要应用身份时用。

---

## 路由决策树

```
飞书请求
├─ 认证/登录/身份/scope/权限报错 ......... lark-shared（所有操作的前置）
├─ 找人(姓名/邮箱→open_id，或反查) ....... lark-contact
│
├─ 云文档正文(docx/wiki 文档) 读写 ....... lark-doc
├─ 纯 Markdown 文件 读写/patch/diff ...... lark-markdown
├─ 电子表格(sheets)数据/图表/公式 ........ lark-sheets
├─ 多维表格(base/bitable) ................ lark-base
├─ 幻灯片(slides) ........................ lark-slides
├─ 画板(whiteboard) ...................... lark-whiteboard
├─ 云盘文件(上传下载/文件夹/移动/删除/
│   权限/评论/导入本地文件) .............. lark-drive
├─ 知识库(wiki 空间/节点/成员) ........... lark-wiki
│
├─ 即时消息/群聊/卡片/文件下载 ........... lark-im
├─ 邮件(起草/收发/搜索/规则) ............. lark-mail
├─ 日历日程/会议室(未来的安排) ........... lark-calendar
│
├─ 待办【先分辨来源】
│   ├─ 妙记里的待办 ...................... lark-minutes
│   ├─ 审批待办 .......................... lark-approval
│   └─ 普通任务待办 ...................... lark-task
│
├─ 会议【按状态/已知 token 分辨】
│   ├─ 已结束会议搜索/纪要/参会人 ........ lark-vc
│   ├─ 进行中会议(入会/会中事件/发言) .... lark-vc-agent
│   ├─ 已有 note_id 直查纪要 ............. lark-note
│   └─ 已有 minute_token/音视频文件 ...... lark-minutes
│
├─ 审批(处理/查询/发起) .................. lark-approval
├─ 任务(创建/清单/分配) .................. lark-task
├─ OKR(目标/关键结果/进展) ............... lark-okr
├─ 考勤打卡记录 .......................... lark-attendance
│
├─ 妙搭应用开发/部署(spark/miaoda) ....... lark-apps
├─ 实时事件监听(NDJSON 流) ............... lark-event
├─ 会议纪要整理工作流(周报/回顾) ......... lark-workflow-meeting-summary
├─ 日程待办摘要工作流(早报/standup) ...... lark-workflow-standup-report
│
├─ 现有能力都不覆盖，要挖原生 OpenAPI .... lark-openapi-explorer
└─ 要把飞书 API 封装成新的可复用 skill ... lark-skill-maker
```

## 易混淆边界速查

- **文档三分**：正文编辑→`lark-doc`；纯 `.md` 文件→`lark-markdown`；导入/权限/评论/搜索→`lark-drive`。文档内嵌的表格/Base/画板，先用 lark-doc 提 token 再切对应 skill。
- **待办三分**：妙记待办→`lark-minutes`；审批待办→`lark-approval`；任务待办→`lark-task`。三者不同源，别混。
- **会议四分**：已结束→`lark-vc`；进行中→`lark-vc-agent`；有 note_id→`lark-note`；有 minute_token/本地音视频→`lark-minutes`；未来日程→`lark-calendar`。
- **通讯录**：只做 姓名/邮箱 ↔ open_id 解析；部门树/组织架构走 `lark-openapi-explorer`。
- **URL 路由看路径不看域名**：`doubao.com` 的 /docx/ /wiki/ /sheets/ /base/ /slides/ 也按路径路由到对应 skill，不回退网页抓取。

---

## 27 个子 skill 明细（含读取路径）

每个 skill 有两种读法：
- **首选**（版本匹配、本地实时）：`lark-cli skills read <name>`，深入参考再 `lark-cli skills read <name> <ref路径>`
- **离线索引**（可选，可能与 CLI 版本略有漂移）：本目录下 `lark-skill/<name>/SKILL.md`。如 `lark-skill/` 不存在，先按上文指引从 `https://github.com/larksuite/cli` 拉取

| skill | 负责 | 不负责/路由出去 |
|---|---|---|
| **lark-shared** | 认证登录、user/bot 身份、业务域授权(--domain)、缺 scope、撤权、_notice 处理 | 所有操作的前置基础 |
| **lark-contact** | 姓名/邮箱→open_id，或 open_id 反查姓名/部门/邮箱/状态 | 发消息→im；排日程→calendar；部门树→openapi-explorer |
| **lark-doc** | 云文档(docx/wiki)正文读写、图片附件插入/下载、思维笔记 | 评论→drive；表格/Base 数据→sheets/base |
| **lark-markdown** | 原生 .md 文件 创建/读取/patch/diff/比较 | 导入为在线文档→drive；文件管理→drive |
| **lark-sheets** | 电子表格 建表/读写单元格/图表/透视表/条件格式/公式/财务建模 | 按名搜表→drive |
| **lark-base** | 多维表格 建表/字段/记录/视图/公式lookup/表单/仪表盘/workflow/角色 | 导入→drive；认证→shared |
| **lark-slides** | 幻灯片 创建/读取/页面增删改 | 文档→doc；独立画板→whiteboard；文件→drive |
| **lark-whiteboard** | 画板 查看/导出图片/编辑 | 文档→doc；内嵌表格→sheets/base |
| **lark-drive** | 云盘 上传下载/文件夹/复制移动删除/元数据/权限/评论/版本/本地文件导入 | 正文→doc；表格→sheets；Base→base；wiki节点→wiki；md→markdown |
| **lark-wiki** | 知识库 空间/成员/节点层级/组织文档 | 上传文件→drive(用--wiki-token)；内容编辑→doc/sheets/base |
| **lark-im** | 即时消息 收发/回复/搜索/群成员/建群/加急/交互卡片/卡片回调/Feed置顶 | — |
| **lark-mail** | 邮箱 起草/发送/回复/转发/搜索/文件夹/标签/收信规则/模板 | 非邮件意图不用 |
| **lark-calendar** | 日历 查看/搜索/创建/更新日程、参会人、忙闲、推荐时段、预定会议室 | 过去会议→vc；待办→task |
| **lark-minutes** | 妙记 搜索/基础信息/音视频上传下载/产物读写/改标题/换说话人；本地音视频转纪要 | 会议关联→vc；有note_id→note；任务→task |
| **lark-note** | 已知 note_id 查纪要详情、关联文档 token、读 unified 逐字稿 | meeting_id→vc；minute_token→minutes；标题搜→drive/doc |
| **lark-vc** | 视频会议 已结束会议搜索、纪要(总结/待办/章节/逐字稿)、参会人快照 | 未来→calendar；入会/会中→vc-agent |
| **lark-vc-agent** | 会中能力 机器人入会/离会、读会中事件、发会中消息/表情、发现进行中会议 | 已结束会议产物→vc |
| **lark-approval** | 审批 待办/已办/实例查询、搜索定义、发起原生审批、同意/拒绝/转交/退回/撤回/催办/加签/抄送 | 非审批待办→task；建定义走客户端；三方定义走 create_link |
| **lark-task** | 任务 创建/状态/子任务/清单/分配/附件/任务智能体 | 妙记待办→minutes；审批待办→approval |
| **lark-okr** | OKR 周期/目标/关键结果/对齐/量化指标/进展记录 | 待办→task；日程→calendar |
| **lark-attendance** | 查询自己的考勤打卡记录 | — |
| **lark-apps** | 妙搭(Spark/Miaoda)应用 创建/HTML发布/本地&云端开发/部署/日志监控/环境变量/DB/文件 | 云盘上传→drive；文档→doc；幻灯片→slides |
| **lark-event** | 实时事件监听/订阅/消费(NDJSON 流)，覆盖 IM/Task/VC/Minutes/Whiteboard 等 | — |
| **lark-openapi-explorer** | 从官方文档挖未被 CLI 封装的原生 OpenAPI 接口 | 现有 skill/命令能满足时不用 |
| **lark-workflow-meeting-summary** | 汇总时间范围内会议纪要，生成结构化报告(会议周报/回顾) | 复用 vc/note/doc |
| **lark-workflow-standup-report** | 编排 calendar+agenda 与 task，生成日程与未完成任务摘要(早报/standup) | 复用 calendar/task |
| **lark-skill-maker** | 把飞书 API 操作封装成可复用的新 lark skill（包装原子 API 或编排多步流程） | 日常调用飞书能力用上面各 skill，不用本 skill |

## 典型流程示例

分享文档给某人并开编辑权限：

```bash
# 1) 找人拿 open_id（同名给候选，别擅自选）
lark-cli contact +search-user --query "张三" --has-chatted

# 2) 读权限命令的确切用法与入参结构
lark-cli skills read lark-drive references/lark-drive-permission-guide.md
lark-cli schema drive.permission.members.create

# 3) 执行（高风险写，带 --yes；params/data 用 JSON）
lark-cli drive permission.members create \
  --params '{"token":"<docToken>","type":"docx","need_notification":true}' \
  --data '{"member_type":"openid","member_id":"<open_id>","perm":"edit"}' --yes
```
