# Office Web

**在浏览器里预览、编辑和导出 Word、Excel 与 PowerPoint 文件。**

[![Vue 3.5](https://img.shields.io/badge/Vue-3.5-087659?logo=vuedotjs&logoColor=white)](https://vuejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-6-2463AC?logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![License MITNC-1.0](https://img.shields.io/badge/License-MITNC--1.0-A33C2A)](LICENSE)
[![GitHub Stars: 1](https://img.shields.io/badge/Stars-1-F5BF42?logo=github&logoColor=white)](https://github.com/shidao-ap5/office-web-wasm/stargazers)

Office Web 是一组 Vue 3 组件，也可以独立运行。拖入本地文件，先预览，再编辑。点击 **下载副本** 或按 <kbd>Ctrl</kbd> / <kbd>⌘</kbd> + <kbd>S</kbd> 导出，原文件保持不变。演示应用在浏览器内处理文档，无需部署 Office 文档服务器。

[快速启动](#快速启动) · [功能与截图](#功能与截图) · [接入 Vue](#接入-vue) · [使用边界](#使用边界) · [许可证](#许可证)

![演示文稿编辑器，左侧为四张幻灯片缩略图，中间为城市漫步计划封面，顶部为功能区](docs/images/pptx.png)

## 快速启动

使用 Node.js 22.22 和 pnpm 10.34.5，在项目根目录运行

```sh
pnpm install --frozen-lockfile
pnpm dev
```

打开终端显示的地址，选择 **新建 Word 文档**、**新建 Excel 表格** 或 **新建 PPT 演示**。也可以把已有文件拖进首页。编辑时点击顶部文件名即可给导出副本改名，扩展名会自动保留。

## 功能与截图

| 格式 | 预览与导航 | 编辑工具 |
| --- | --- | --- |
| DOCX 文档 | 翻页、输入页码、缩放、适应宽度 | 字体与段落、标题样式、表格、图片、页眉页脚、审阅 |
| XLSX 表格 | 工作表切换、网格滚动 | 单元格格式、公式、数据筛选、图表、撤销与重做 |
| PPTX 演示 | 幻灯片跳转、缩放、全屏阅读 | 文本框、形状、幻灯片排序、切换与动画、从当前页播放 |

### Word · 编排一份图文指南

从标题、正文到路线表格，在同一页面完成排版。点击顶部 **预览** 检查当前修改，返回后继续编辑。

![Word 编辑器中的城市漫步指南，展示标题、段落、路线表格和顶部排版工具](docs/images/docx.png)

### Excel · 核对一张预算表

在工作表中编辑场次、单价和实际开支，用公式计算结余。工具栏按插入、页面布局、数据和公式等任务分组。

![Excel 编辑器中的活动预算表，展示不同项目的预算、支出、结余与执行状态](docs/images/xlsx.png)

### PowerPoint · 调整演示顺序

[首图](docs/images/pptx.png) 展示演示文稿编辑器。通过左侧缩略图切换页面，在画布中调整文字与图形，再从当前页播放。三张截图均使用虚构的示例数据。

## 接入 Vue

已有编辑器的应用可以只引入工具栏。需要完整预览与编辑能力时，安装完整包即可。

| 包 | 导出 | 文档 |
| --- | --- | --- |
| `office-web-toolbar` | `OfficeToolbar`、`PreviewControls`、`RibbonTabs`、`saveBlob` | [按钮、事件与插槽](docs/toolbar.md) |
| `office-web-editor` | `OfficePreview`、`OfficeEditor`、`createDraftFile` 及上述全部导出 | [预览、编辑与保存回调](docs/editor.md) |

两个包目前通过本地文件安装。在本仓库运行 `pnpm pack:local`，将 `releases/` 下需要的压缩包复制到目标 Vue 3.5 项目根目录，然后安装。例如，使用完整包时运行

```sh
npm install ./office-web-editor-0.2.0.tgz
```

下例接收浏览器的 `File` 对象，默认只读预览，点击 **编辑** 后进入编辑器。

```vue
<script setup lang="ts">
import { ref } from 'vue'
import { OfficeEditor, OfficePreview } from 'office-web-editor'
import 'office-web-editor/style.css'

defineProps<{ file: File }>()
const editing = ref(false)
</script>

<template>
  <div style="height: 85vh">
    <OfficeEditor v-if="editing" :file="file" closable @close="editing = false" />
    <OfficePreview v-else :file="file" editable @edit="editing = true" />
  </div>
</template>
```

默认保存会下载副本。要接入自己的文件服务，可传入异步函数 `persist(file)`。组件等待保存成功后才清除修改标记。保存失败，或等待时又输入了新内容，未保存提示会保留。

## 使用边界

- 单个文件不超过 **20 MB**。预览和编辑还会检查压缩包条目、解压大小、宏、嵌入对象和外部引用。
- 支持 DOCX、XLSX、PPTX。旧版 DOC、XLS、PPT 需先另存为新版格式。当前没有集成 ONLYOFFICE WASM 转换引擎。
- 演示应用仅支持单人本地编辑，没有云端同步、自动恢复、多人协作或版本历史。关闭前请确认副本已保存。
- 复杂公式、特殊字体、嵌入对象和动画可能在导出后变化。重要文件请保留原件，并在目标办公软件中复核。

## 开发与构建

```sh
pnpm test         # 单元测试
pnpm typecheck    # Vue 与 TypeScript 类型检查
pnpm build        # 生成 dist/ 静态站点
pnpm preview      # 在本地预览生产构建
pnpm pack:local   # 生成两个 npm 安装包，不发布
```

[演示入口](src/App.vue) · [预览组件](src/OfficePreview.vue) · [编辑组件](src/OfficeEditor.vue) · [工具栏](src/toolbar) · [打包脚本](scripts/pack.mjs)

## Star 统计

截至 2026 年 12 月 22 日，仓库获得 **1 个 Star**。顶部徽章显示本次统计值，[查看 GitHub 实时星标名单](https://github.com/shidao-ap5/office-web-wasm/stargazers)。

## 许可证

项目自有代码与文档采用 [MIT + NO CLAUDE（MITNC-1.0）](LICENSE)，标识符为 `LicenseRef-MITNC-1.0`。该协议包含针对 Anthropic 及条款所定义的其他排除方的限制，分发与衍生作品须遵守第 2 节。完整授权范围以 [LICENSE](LICENSE) 为准。

许可文本来自 [the-shop/mitnc](https://github.com/the-shop/mitnc)。第三方依赖与资源保留各自的许可证。
