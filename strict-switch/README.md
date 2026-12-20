# dsh-docx-format-strict

**dsh-docx-format 的「严格公文格式」组件行**——插件页「包含的组件」里那一行自带的启用开关，就是严格档字体的持久开关。

> 本包是主插件 `dsh-docx-format` 的依赖，随主包自动安装，不需要单独安装。
> 它自己不注册工具、不写提示词、不排版；真正的排版逻辑全部在主包 `dsh-docx-format` 里。

## 它做什么

| 开关状态 | 字体档 | 标题 | 正文 | 黑体标题 | 楷体副标题 |
| --- | --- | --- | --- | --- | --- |
| **关闭（默认）** | 普通档 | 方正小标宋简体 | 仿宋 | 黑体 | 楷体 |
| **开启** | 严格档（GBK / GB2312） | 方正小标宋_GBK | 仿宋_GB2312 | 方正黑体_GBK | 楷体_GB2312 |

两档的版式（页边距、行距、缩进、表格、附件等）完全相同，只有字体不同。

严格档还有一个好处：方正小标宋_GBK 的嵌入许可是 **可编辑嵌入**（`fsType=0x0004`），
导出 PDF 后标题文字可以选中、搜索；普通档的方正小标宋简体只允许只读嵌入（`fsType=0x0002`），
Word 导出 PDF 时标题中文会被位图化（屏幕和打印正常，但不可选中/搜索）。需要可复制的 PDF 时请打开这个开关。

## 怎么切换

- **持久开关**：DSH 插件页 → `dsh-docx-format` → 「包含的组件」→ 「严格公文格式」那一行右侧的开关。
  打开 = 严格档，关闭 = 普通档。这颗开关写的是 Loader 里该组件的启用态，**重启后仍然保持**。
- **临时开关**：在当前对话里说「严格公文格式」或「严格公文」，只对本次会话生效；重启或换会话后恢复为开关状态。
- **默认值**：关闭（普通档）。

## 为什么是独立的一个包

DSH 的组件行（patch 里的 `EntryOptions`）没有单独的标题/描述字段，宿主是从**被引用包自己的** `locale/*.json` 的 `meta.*` 读的。
如果和主插件共用同一个包，两行会显示同一个标题，分不开；所以单独拆成一个只含组件行的包：

```
strict-switch/
├── package.json        # name: dsh-docx-format-strict
├── lib/index.js        # 一个空的 apply()：只负责「存在 + 可启停」
├── locale/zh.json      # 组件行标题与描述（中文）
├── locale/en.json      # 同上（英文）
└── README.md           # 本文件
```

主插件通过 `pluginManager.listPlugins()` 读这一行的启用态（`id === 'docx-format-strict'`），
再决定用哪一档字体。所以即使本包加载异常，主插件的排版功能照常工作，只是严格档只剩「会话里说请求词」这条临时入口。

## 安装与排查

- 正常安装主包即可：`dsh plugin --profile <profile> add dsh-docx-format`（本包是其依赖）。
- 本地 `link:` 开发方式下，需要让 profile 的 `node_modules/dsh-docx-format-strict` 指向主插件目录下的 `strict-switch/`（见主包 README）。
- 插件页里找不到「严格公文格式」这一行：检查 `dsh-docx-format-strict` 是否装好（profile 的 `dependencies` 里应有它）；该行若显示「异常」，说明依赖没就位。

## 相关包

- 主插件：[`dsh-docx-format`](https://www.npmjs.com/package/dsh-docx-format) — [GitHub 仓库](https://github.com/Romebody/dsh-docx-format) — [Issue 反馈](https://github.com/Romebody/dsh-docx-format/issues)

许可证：MIT。
