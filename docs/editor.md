# office-web-editor

适用于 Vue 3.5 的浏览器文档预览和编辑组件，包含 office-web-toolbar 的全部导出。支持 DOCX、XLSX、PPTX，无需另装工具栏包。请在 Vue 3.5 项目中安装本地文件。

```sh
npm install ./office-web-editor-0.2.0.tgz
```

```vue
<script setup lang="ts">
import { ref } from 'vue'
import { OfficeEditor, OfficePreview } from 'office-web-editor'
import 'office-web-editor/style.css'

const props = defineProps<{ file: File }>()
const editing = ref(false)
</script>

<template>
  <div style="height: 85vh">
    <OfficeEditor v-if="editing" :file="props.file" closable @close="editing=false"/>
    <OfficePreview v-else :file="props.file" editable @edit="editing=true"/>
  </div>
</template>
```

- 组件需要有明确高度的容器。完整样式包含 Element Plus 基础样式。仅在浏览器端挂载组件。
- OfficePreview 接收 file、editable、downloadable、closable、snapshot，发出 ready、error(message)、edit、close。Word 和 PPT 支持分页浏览与缩放，Excel 使用工作表导航。
- OfficeEditor 接收 file、author、closable、downloadOnSave，发出 ready、error(message)、change、save(file)、close。默认下载副本，设置 :download-on-save="false" 时由宿主响应 save(file) 并自行保存。通过组件引用调用 exportFile() 可取得 Promise<File>。保存前应处理未提交的评论，替换文件前应自行处理未保存的修改。
- createDraftFile('docx', '新文档') 返回 Promise<File>，同样支持 xlsx、pptx。组件还导出 OfficeToolbar、PreviewControls、RibbonTabs 和 saveBlob。
- 上传上限为 20 MB。预览额外检查压缩包大小、内部文件数量和外部引用。复杂排版、嵌入对象和动画可能发生变化，建议保留原件。没有接入旧版二进制格式转换、云端保存和多人同步。

当前为本地测试包，尚未公开发布。项目自有代码采用 MIT + NO CLAUDE（MITNC-1.0），完整条款见包内 LICENSE。第三方依赖遵循各自的许可证。

点击顶部文件名可重命名导出副本。操作保留原文件格式，不会写回磁盘原件。
