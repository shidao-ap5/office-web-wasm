# office-web-toolbar

适用于 Vue 3.5 的文件操作栏、预览控制和功能选项卡。只依赖 Vue 和 lucide-vue-next。使用 Vue 3.5 项目，在安装包所在目录运行

```sh
npm install ./office-web-toolbar-0.2.0.tgz
```

## 在已有编辑器里使用

```vue
<script setup lang="ts">
import { ref } from 'vue'
import { OfficeToolbar, PreviewControls, RibbonTabs } from 'office-web-toolbar'
import 'office-web-toolbar/style.css'

const props = defineProps<{ file: File; pages: number; page: number; zoom: number }>()
const emit = defineEmits<{
  save: []; close: []; page: [number]; zoom: [number]; fit: []; tab: [string]
}>()
const host = ref<HTMLElement>()
const editing = ref(false)
const tab = ref('home')
const tabs = [{ id: 'home', label: '开始' }, { id: 'insert', label: '插入' }]
</script>

<template>
  <section ref="host">
    <OfficeToolbar :file="props.file" :mode="editing ? 'edit' : 'preview'"
      :fullscreen-target="host" closable editable :download-on-save="false"
      @edit="editing=true" @preview="editing=false" @save="emit('save')" @close="emit('close')"/>
    <RibbonTabs v-if="editing" kind="docx" label="文档工具" :tabs="tabs" :active="tab"
      @select="tab=$event; emit('tab', $event)"/>
    <PreviewControls v-else :page="page" :pages="pages" :zoom="zoom"
      @page="emit('page', $event)" @zoom="emit('zoom', $event)" @fit="emit('fit')"/>
    <slot :editing="editing" :tab="tab"/>
  </section>
</template>
```

## 功能和接口

- OfficeToolbar 支持 preview、edit、snapshot 模式。file 为浏览器 File。预览模式下点击下载会下载传入的文件，并发出 download(file)。传入 fullscreenTarget 可切换指定容器的全屏状态，监听 fullscreen(boolean) 和 error(error)。
- closable、editable 默认关闭，downloadable 默认开启。ready=false 禁用编辑和导出，busy=true 禁用返回及文件操作，dirty=true 显示修改提示。隐藏按钮只控制界面，文件权限需由宿主保证。
- close、edit、preview、save 由宿主响应。编辑模式下 downloadOnSave 决定按钮显示“下载副本”或“保存”，点击均发出 save，由宿主读取编辑器的最新内容。切换预览前请更新 file，避免下载原件。
- actions 插槽在文件名右侧添加操作，默认插槽位于第一行下方。设置 CSS 变量 --ow-accent 可覆盖主题色。
- PreviewControls 的 page 从 1 开始，zoom 为整数百分比。默认范围 25–300，步长 10，可通过 min、max、step 修改。page、zoom 事件返回目标值，fit 表示需要按容器宽度计算缩放。父组件负责把结果传回。
- RibbonTabs 接收 kind、label、tabs 和 active。每个选项提供 id、label 和可选的 disabled。select 返回 id。PPTX 还可传入 expanded 并监听 density 切换单双行。
- saveBlob(blob, name) 触发浏览器下载。需要完整的排版和文档操作能力时，可安装 office-web-editor，它已经导出了上述组件。

当前为本地测试包，尚未公开发布。项目自有代码采用 MIT + NO CLAUDE（MITNC-1.0），完整条款见包内 LICENSE。第三方依赖遵循各自的许可证。

编辑模式下传入 renamable 可启用名称按钮。宿主收到 rename 事件后通过 displayName 更新显示名称。
