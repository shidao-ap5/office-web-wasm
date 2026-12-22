# Office Web

一个基于 Vue 3 和 TypeScript 的浏览器办公编辑器。从千域的文档、表格和演示组件中提取，可作为独立静态前端运行。打开文件、编辑和生成下载副本均在浏览器内完成。无需 Java、数据库或 Office 文档服务。

## 本地运行

使用 Node.js 22.22 和 pnpm 10.34.5。在项目根目录执行

```sh
pnpm install --frozen-lockfile
pnpm dev
```

打开终端显示的地址。首页可新建文件，也可拖入一个不超过 20 MB 的 DOCX、XLSX 或 PPTX 文件。点击“下载副本”或按 Ctrl / ⌘ + S 获取编辑结果。浏览器开始下载后，请确认副本已保存再关闭页面。

## 本地 npm 包

运行 `pnpm pack:local` 生成两个可安装的压缩包，输出到 releases/。不执行发布操作。示例基于 Vue 3.5。

- [轻量操作栏](docs/toolbar.md) 支持文件操作、翻页缩放和功能选项卡，由已有编辑器接收事件。
- [完整编辑器](docs/editor.md) 包含操作栏、文档预览和三种编辑引擎，安装该包后无需另装轻量包。

## 组件

| 格式 | 入口 | 核心依赖 |
| --- | --- | --- |
| DOCX | src/editor/WordCanvas.vue | @docx-editor.dev/vue |
| XLSX | src/editor/WorkbookCanvas.vue | ooxml-ui、ooxml-core |
| PPTX | src/editor/PresentationCanvas.vue | pptx-vue-viewer、ooxml-core |

三个编辑器均按需加载。src/App.vue 负责演示入口，OfficePreview.vue 与 OfficeEditor.vue 分别提供独立预览和编辑，src/toolbar 提供通用操作栏。src/editor/drafts.ts 生成新文件。编辑器通过 source 接收 ArrayBuffer，通过 exportFile(name) 返回 File。表格导出前需调用 commit() 结束当前单元格输入。

## 测试与构建

```sh
pnpm test
pnpm typecheck
pnpm build
pnpm preview
```

生产构建输出到 dist/，可由普通静态网站托管。请通过 HTTP 访问。

## 当前边界

- 这是从已有编辑器提取的单人本地版本。未接入 ONLYOFFICE WASM 或旧版二进制转换。DOC、XLS 和 PPT 需先另存为新版格式。
- 没有云端保存、实时协作、业务权限、版本历史或自动恢复。下载不会自动覆盖来源文件。
- 复杂公式、特殊字体、嵌入对象和动画可能在往返编辑时变化。保留原件，并在目标办公软件中检查下载副本。
- 项目尚未对外发布，也尚未选定开源许可证。发布前需核对提取代码、图标、依赖和打包资源的授权及署名要求。
