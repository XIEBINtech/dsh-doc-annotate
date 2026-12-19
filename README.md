# dsh-doc-annotate · 侧栏批注

[English](README.en.md) · [MIT License](LICENSE)

在 DeepSeek Harness（DSH）的右侧栏里**直接预览、批注和修订 Markdown 与 Word 文档**。批注和改写都在侧栏完成，最后一键整理成一条指令写进输入框，由会话里的 AI 落回原文件。

![dsh-doc-annotate 图标](assets/icon-180.png)

## 功能

- **Word 原生预览，不依赖 Office / LibreOffice**：打开 `.docx` / `.docm` 时，插件在浏览器里解包，按段落、标题、列表、引用、表格和图片排版，和 Markdown 共用同一套批注界面。
- **两种批注方式**：
  - 悬停段落左侧的 `+`，写一条针对整段的意见，支持「改写 / 新增 / 疑问」类型。
  - 选中句子或表格单元格里的文字，旁边浮出「删除 / 改写 / 新增 / 疑问」；点「删除」立即划上删除线，不弹框、不打字。
- **修订模式（直接在原文改字）**：点底栏「修订」后，点段落或表格单元格即可原地编辑，像 Word / WPS 修订一样显示删除线和新文字；每条修订可接受、重编辑、丢弃，也可全部接受或全部丢弃。
- **批注编号与定位符**：段落、选区和表格单元格都会带编号或定位符（`P<n>`、`T<k>·r<i>c<j>`），发送给 AI 时能精确指到原文位置。
- **一次发送**：底栏「发送到输入框」把全部批注和修订整理成一份带原文和要求的指令，追加到输入框末尾，不会自动发送，你还能修改。
- **本地保存**：批注与修订按文件路径存在浏览器 `localStorage`，刷新或切换标签后仍在。
- **不联网、不上传**：文档只在当前 DSH 界面里解析和展示，插件自身不发起网络请求。

## 截图

> 以下截图来自真实 DSH 界面，演示文件为仓库自带、不含任何真实研究数据。

### Word 预览：标题、表格与图片

![Word 预览](assets/screenshots/01-word-preview.png)

### 逐段批注：给段落和表格写意见，按编号查看

![写批注](assets/screenshots/02-word-annotations.png)

### 修订模式：直接改字，删除线 + 新文字

![修订模式](assets/screenshots/03-word-revisions.png)

### 发送到输入框：批注和修订合并成一条指令

![发送到输入框](assets/screenshots/04-send-to-composer.png)

## 安装

需要已安装 DeepSeek Harness（桌面版或 Web 版），并确保命令行环境可找到 `git`（从 GitHub 源码安装需要）。插件未发布到 npm，直接从 GitHub 安装：

```sh
dsh plugin add github:XIEBINtech/dsh-doc-annotate
```

安装后重启 DSH（或重新加载页面）。卸载：

```sh
dsh plugin remove dsh-doc-annotate
```

本仓库的 `package.json` 已声明 `dsh.bundle` 与 `dsh.client`，也支持手动复制到 profiles 的 `dependencies` 后 `pnpm install`。

## 使用

1. 在文件树里打开 `.md` / `.markdown` / `.docx` / `.docm` 文件，右侧栏会打开「侧栏批注」预览。若当前显示的是内置查看器，可在预览标题的下拉里切到「侧栏批注」。
2. **写批注**：悬停段落点 `+`，或选中一句话 / 一个表格单元格后点浮动工具条。批注会以琥珀色编号显示在原文位置，点击编号可展开、编辑、撤销或删除。
3. **直接改字**：点底栏「修订」，点要改的段落或表格单元格，原地输入、删除、按回车分段；点空白处或按 `Esc` 保存收起。删除的文字显示为删除线，新写的文字显示为蓝色下划线。
4. **发送**：点底栏「发送到输入框」，输入框里会出现一份按位置分组的指令。检查后自己按回车发送，AI 会按定位符修改原文件。
5. 插件只是把意见和改动告诉 AI，**不会自己改写磁盘上的文件**；文件最终由会话里的 AI 修改。

完整交互说明（类型、快捷键、定位符、限制等）见 [docs/DETAIL.md](docs/DETAIL.md)。

## 支持的格式

| 文件 | 预览 | 批注 | 修订模式 |
| --- | --- | --- | --- |
| Markdown（`.md` / `.markdown`） | ✅ | ✅ | ✅ |
| Word（`.docx` / `.docm`） | ✅ | ✅ | ✅ |
| 旧版 Word `.doc` | 交给原有查看器 | — | — |
| Excel / PowerPoint / PDF | 不处理，走内置查看器 | — | — |

Word 视图只读取 `word/document.xml` 与正文引用的图片，按段落输出：不还原分页、页眉页脚、脚注、文本框、修订痕迹、复杂域代码和 SmartArt；含图段落只能整段批注。

## 开发与测试

仓库自带一个无隐私的示例 Word / Markdown 文档和测试文件：

```sh
node --check client.js
node test/docx.test.mjs
```

- `client.js`：插件全部客户端逻辑（预览注册、DOCX 解析、批注与修订状态、输入框指令生成）。
- `index.js`：插件入口（空 `apply`，仅提供运行时壳）。
- `cordis.patch.yml`：DSH 插件声明。
- `locale/`：中英文界面文案。
- `examples/`：不含真实数据的演示文档。
- `docs/DETAIL.md`：完整功能与边界说明。

## 许可

[MIT](LICENSE) © 2026 XIEBINtech
