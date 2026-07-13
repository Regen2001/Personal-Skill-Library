# lark-cli-use

飞书/Lark 能力的**路由总机 skill**——适用于任何本地已安装 [lark-cli](https://github.com/larksuite) 的 AI agent 或命令行环境。

## 这个 skill 解决什么问题

飞书 lark-cli 的能力被拆成 27 个细分子 skill（云文档、表格、云盘、审批、任务、会议……）。挨个记住"哪个需求该用哪个 skill、边界在哪"容易出错、也占用大量上下文。本 skill 充当**唯一入口与决策层**：

1. 先读本 skill 的 `SKILL.md`，按「路由决策树」和「易混淆边界速查」选定目标子 skill；
2. 再用 `lark-cli skills read <子skill名> [参考文件路径]` 取该子 skill 的确切命令用法；
3. 然后执行 `lark-cli <子命令> ...`。

把"选错 skill / 猜错命令"的失误挡在动手之前，同时只在需要时才加载细节文档。

## 运行前提

- 本机已安装 `lark-cli`，且已完成认证（`lark-cli auth status` 可查当前授权账号）。
- lark-cli **本地直接调用**，无需 SSH、无代理层。

## 目录结构

```
lark-cli-use/
├── SKILL.md          # 路由总机：决策树、边界速查、27 子 skill 明细表、ID 约定、典型流程
├── README.md         # 本文件
└── lark-skill/       # 27 个子 skill 的离线副本（各含 SKILL.md 与 references/）
    ├── lark-shared/
    ├── lark-doc/
    ├── lark-drive/
    └── ...
```

## 用法要点（详见 SKILL.md「铁律」）

- **命令语法以 CLI 为准**：`lark-cli skills read <name> [ref]` 是权威、版本匹配的用法来源；`lark-skill/` 里的副本作离线索引，可能随 CLI 升级而与最新版略有漂移。
- **子命令带 `+` 前缀**：如 `lark-cli drive +create-folder`。
- **高风险写操作**（改权限、删除等）需加 `--yes`。
- **认证/身份/scope 问题**先查 `lark-shared`：`lark-cli skills read lark-shared`。
- **别臆造参数**：`lark-cli <cmd> --help` 看 flag，`lark-cli schema <path>` 看结构化入参。

## 致谢与许可

- 路由总机（`SKILL.md`）为本仓库原创内容。
- `lark-skill/` 目录下的 27 个子 skill 源自 lark-cli 官方随附的 skill 文档，版权归其原作者所有；此处仅作离线索引，请遵循其相应许可。
