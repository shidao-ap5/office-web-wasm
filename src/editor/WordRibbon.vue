<template>
  <div ref="root" class="word-tools" :class="{ home: tab === '开始' }" role="toolbar" :aria-label="tab" @mousedown="keepSelection">
    <template v-if="tab === '开始'">
      <Tool variant="icon" title="撤销" :disabled="!state?.canUndo" @click="run({ type: 'undo' })"><Undo2 /></Tool>
      <Tool variant="icon" title="重做" :disabled="!state?.canRedo" @click="run({ type: 'redo' })"><Redo2 /></Tool>
      <Tool variant="icon" :title="painterTitle" :pressed="painterState.active" :class="{ 'painter-locked': painterState.locked }" @click="useFormatPainter"><PaintbrushVertical /></Tool>
      <Tool variant="icon" title="清除格式" @click="run({ type: 'clearFormatting' })"><Eraser /></Tool><i />
      <Tool variant="picker" :label="family" :items="families" :current="family" @choose="run({ type: 'applyFormatting', marks: { fontFamily: $event } })">
        <template #item="{ item }"><span :style="{ fontFamily: item }">{{ item }}</span></template>
      </Tool>
      <Tool variant="picker size" :label="sizeLabel" :items="Object.keys(sizes)" :current="sizeLabel" @choose="fontSize">
        <template #item="{ item }">{{ item }}　{{ sizes[item] || '' }}</template>
      </Tool>
      <Tool variant="icon" title="增大字号" @click="run({ type: 'increaseFontSize' })"><Icon kind="grow" /></Tool>
      <Tool variant="icon" title="减小字号" @click="run({ type: 'decreaseFontSize' })"><Icon kind="shrink" /></Tool><i />
      <Tool v-for="m in marks" :key="m.key" variant="icon" :title="m.title" :pressed="format?.[m.key]" @click="run({ type: 'toggleMark', mark: m.key })">
        <component :is="m.icon" />
      </Tool>
      <Tool variant="compact" title="上标和下标" :items="['上标', '下标', '普通文本']" @choose="script"><Baseline /></Tool>

      <!-- 突出显示 -->
      <Tool split variant="compact" popup="swatch-grid" title="突出显示" @click="paint('highlight', lastHighlight)">
        <span class="paint" :style="{ '--swatch': highlight }"><img class="office-glyph" :src="ribbonIcon('突出显示')" alt="" /></span>
        <template #panel="{ close }">
          <div class="color-panel">
            <button type="button" class="panel-clear" @click="clearHighlight(); close()">无突出显示</button>
            <div class="panel-label">常用荧光标注</div>
            <div class="swatch-grid">
              <button
                v-for="(val, name) in highlightColors"
                :key="name"
                type="button"
                class="color-chip"
                :class="{ active: lastHighlight === name }"
                :style="{ background: '#' + val[0] }"
                :title="name"
                @click="paint('highlight', name); close()"
              />
            </div>
          </div>
        </template>
      </Tool>

      <!-- 字体颜色 -->
      <Tool split variant="compact" popup="swatch-grid" title="字体颜色" @click="applyTextColor(ink)">
        <span class="paint" :style="{ '--swatch': ink }"><img class="office-glyph" :src="ribbonIcon('字体颜色')" alt="" /></span>
        <template #panel="{ close }">
          <div class="color-panel">
            <button type="button" class="panel-clear" @click="applyTextColor('#000000'); close()">自动颜色（黑色）</button>
            <div class="panel-label">主题与标准色</div>
            <div class="swatch-grid wide">
              <button
                v-for="hex in TEXT_COLOR_PALETTE"
                :key="hex"
                type="button"
                class="color-chip"
                :class="{ active: ink.toUpperCase() === hex.toUpperCase() }"
                :style="{ background: hex }"
                :title="hex"
                @click="applyTextColor(hex); close()"
              />
            </div>
            <div class="custom-color-row">
              <span>自定义</span>
              <input v-model="customInkHex" type="color" aria-label="自定义字体颜色" />
              <button type="button" class="apply-mini" @click="applyTextColor(customInkHex); close()">应用</button>
            </div>
          </div>
        </template>
      </Tool><i />

      <Tool variant="picker style-picker" popup="styles" :editable="primaryStyles" @edit="editStyle" :label="styleLabel" :current="styleLabel" :items="styleOptions" @choose="style">
        <template #item="{ item }">
          <Paintbrush v-if="item === '样式管理'" />
          <span :class="['level', { heading: item.startsWith('标题 ') }]" :style="headingSize(item)">{{ item }}</span>
        </template>
      </Tool>
      <Tool v-for="a in alignments" :key="a.key" variant="icon" :title="a.title" :pressed="format?.alignment === a.key" @click="run({ type: 'setAlignment', align: a.key === 'both' ? 'justify' : a.key })">
        <component :is="a.icon" />
      </Tool>
      <Tool variant="icon" title="段落设置" @click="dialog = 'paragraph'"><Icon kind="justify" /></Tool>
      <Tool variant="compact" title="行距" :items="spacingOptions" :current="String(format?.lineSpacing?.value ?? 1)" @choose="spacing"><Icon kind="spacing" /></Tool>
      <Tool variant="icon" title="减少缩进" @click="run({ type: 'adjustIndent', direction: 'decrease' })"><IndentDecrease /></Tool>
      <Tool variant="icon" title="增加缩进" @click="run({ type: 'adjustIndent', direction: 'increase' })"><IndentIncrease /></Tool>
      <Tool variant="icon" title="复选框" @click="toggleCheckbox"><SquareCheck /></Tool>
      <Tool variant="compact" split :items="['切换项目符号', '增加缩进', '减少缩进']" @choose="listAction('bullet', $event)" title="项目符号" @click="run({ type: 'toggleList', kind: 'bullet' })"><List /></Tool>
      <Tool variant="compact" split :items="['切换数字编号', '重新编号', '继续编号', '设置起始编号', '增加缩进', '减少缩进']" @choose="listAction('ordered', $event)" title="编号" @click="run({ type: 'toggleList', kind: 'ordered' })"><ListOrdered /></Tool><i />
      <Tool label="插入" popup="quick" @opening="refreshDates" :items="quickItems" :branches="quickBranches" @branch="insertChoice" @choose="quickInsert">
        <CirclePlus style="color:#65a859" />
        <template #item="{ item }"><component :is="quickIcons[quickItems.indexOf(item)]" :size="15" />{{ item }}</template>
      </Tool>
      <Tool variant="compact" title="文字工具" :items="tidyOptions" popup="tidy" :dividers="[3, 9]" @choose="tidy">
        <Wrench /><template #item="{ item }"><WrapText :size="15" />{{ item }}</template>
      </Tool>
      <Tool variant="compact" title="查找和替换" :items="['查找和替换', '跳转到页面']" @choose="emit('navigate', $event === '跳转到页面' ? 'goto' : 'find')"><Search /></Tool>
      <Tool v-if="canDownload" variant="icon" title="打印文档" @click="emit('view', 'print')"><Printer /></Tool>
    </template>

    <template v-else-if="tab === '插入' || tab === '页面'">
      <template v-if="tab === '页面'">
        <Tool label="页边距">
          <Icon kind="margin" />
          <template #panel="{ close }">
            <WordPresets kind="margin" :items="Object.keys(margins)" :current="currentMargin || undefined" :margins="margins"
              :actions="['自定义页边距与装订线']" @select="close(); margin($event)" />
          </template>
        </Tool>
        <Tool label="纸张方向" popup="paper-options" :items="['纵向', '横向']" :current="state?.pageSetup?.orientation === 'landscape' ? '横向' : '纵向'"
          @choose="run({ type: 'setPageSetup', orientation: $event === '横向' ? 'landscape' : 'portrait' })">
          <Icon kind="orient" />
          <template #item="{ item }"><span class="mini-paper" :class="{ wide: item === '横向' }"><i /></span>{{ item }}</template>
        </Tool>
        <Tool label="纸张大小" popup="paper-options" :current="currentPaper" :items="Object.keys(papers).concat('其他纸张大小')" @choose="paper">
          <Icon kind="size" />
          <template #item="{ item }">
            <template v-if="papers[item]">
              <span class="mini-paper" :style="{ width: Math.round(34 * papers[item][0] / papers[item][1]) + 'px' }"><i /></span>
              <span>{{ item }}<small>{{ cm(papers[item][0]) }} × {{ cm(papers[item][1]) }} 厘米</small></span>
            </template>
            <template v-else><Icon kind="size" />其他纸张大小...</template>
          </template>
        </Tool>
        <Tool label="分栏" popup="paper-options" :items="columns" @choose="chooseColumns">
          <Icon kind="columns" />
          <template #item="{ item }">
            <template v-if="item !== '更多分栏设置...'">
              <span class="mini-paper"><i v-for="n in columns.indexOf(item) + 1" :key="n" /></span>{{ item }}
            </template>
            <template v-else><Icon kind="columns" />更多分栏设置...</template>
          </template>
        </Tool><i />

        <!-- 页面背景色调整 -->
        <Tool label="背景" popup="page-colors" split @click="dialog = 'page-bg'">
          <span class="bg-swatch-icon" :style="{ '--bg-swatch': pageBg ? '#' + pageBg : '#ffffff' }"><Icon kind="bg" /></span>
          <template #panel="{ close }">
            <div class="color-panel wide-bg">
              <button type="button" class="panel-clear" @click="applyPageBackground(''); close()">无背景颜色（恢复纯白）</button>
              <div class="panel-label">柔和护眼与公文纸底色</div>
              <div class="bg-presets-grid">
                <button
                  v-for="(hex, name) in backgrounds"
                  :key="name"
                  type="button"
                  class="bg-preset-btn"
                  :class="{ active: (pageBg || '') === hex }"
                  @click="applyPageBackground(hex); close()"
                >
                  <span class="swatch" :style="{ background: hex ? '#' + hex : '#ffffff' }" />
                  <span>{{ name }}</span>
                </button>
              </div>
              <div class="panel-label">标准色板</div>
              <div class="swatch-grid wide">
                <button
                  v-for="hex in PAGE_BG_PALETTE"
                  :key="hex"
                  type="button"
                  class="color-chip"
                  :class="{ active: (pageBg || '').toUpperCase() === hex.replace('#', '').toUpperCase() }"
                  :style="{ background: hex }"
                  :title="hex"
                  @click="applyPageBackground(hex.replace('#', '')); close()"
                />
              </div>
              <div class="custom-color-row">
                <span>自定义</span>
                <input v-model="customBgHex" type="color" aria-label="自定义页面背景色" />
                <input v-model="customBgHex" type="text" class="hex-input" maxlength="7" aria-label="背景色十六进制" />
                <button type="button" class="apply-mini" @click="applyPageBackground(customBgHex); close()">应用</button>
              </div>
            </div>
          </template>
        </Tool>

        <!-- 页面边框详细编辑 -->
        <Tool label="页面边框" split :items="borderQuickItems" @click="openPageBorderDialog" @choose="quickBorder">
          <Icon kind="border" />
        </Tool>

        <Tool label="水印">
          <Droplet />
          <template #panel="{ close }">
            <WordPresets kind="watermark" :items="watermarkNames" :actions="['自定义水印', '移除文档水印']" @select="close(); setStamp($event)" />
          </template>
        </Tool><i />
      </template>

      <Tool label="空白页" popup="blank" split :items="['竖向', '横向']" @click="blank('当前')" @choose="blank">
        <Icon kind="blank" /><template #item="{ item }"><Icon kind="blank" :style="{ transform: item === '横向' ? 'rotate(90deg)' : '' }" />{{ item }}</template>
      </Tool>
      <Tool v-if="tab === '插入'" label="分页" :dividers="[2]" :items="Object.keys(breaks)" @choose="run({ type: 'insertBreak', kind: breaks[$event] })"><Icon kind="page" /></Tool>
      <template v-else>
        <Tool label="目录" split :items="tocActions" @choose="toc" @click="toc('插入目录')"><Icon kind="list" /></Tool>
      </template>
      <Tool label="页眉页脚" split @click="furniture('编辑页眉')" :items="['编辑页眉', '编辑页脚', '预设经典横线页眉', '预设居中页码页脚', '页眉页脚设置', '返回正文']" @choose="furniture">
        <Icon kind="header" />
      </Tool>
      <Tool v-if="tab === '页面'" label="页眉横线" :items="Object.keys(lines)" @choose="headerLine">
        <Minus />
        <template #item="{ item }"><span class="line-sample" :style="{ borderBottom: lines[item].css }" />{{ item }}</template>
      </Tool>
      <Tool label="页码">
        <Icon kind="number" />
        <template #panel="{ close }">
          <WordPresets kind="number" :items="positions" :actions="['页码和总页数', '总页数', '页码设置']" @select="close(); furniture($event)" />
        </template>
      </Tool>

      <template v-if="tab === '插入'">
        <i />
        <Tool label="表格" grid :items="tableItems" @choose="table"><Table2 /></Tool>
        <Tool label="图片" split :items="['上传本地图片', '手绘 / 签名图片', '图片属性与裁剪设置']" @click="openPicturePicker" @choose="imageAction">
          <Icon kind="picture" accent="#f17320" />
        </Tool>
        <Tool label="形状" split :items="shapeQuickItems" @click="openShapeDialog('圆角矩形')" @choose="shapeChoice">
          <Icon kind="shape" accent="#f17320" />
        </Tool>
        <Tool label="文本框" split @click="run({ type: 'insertTextBox' })" :items="['插入文本框']" @choose="run({ type: 'insertTextBox' })"><Icon kind="textbox" /></Tool><i />
        <Tool label="流程图" @click="openDiagramDialog('流程图')"><Icon kind="flow" /></Tool>
        <Tool label="思维导图" @click="openDiagramDialog('思维导图')"><Icon kind="mind" /></Tool><i />
        <Tool label="符号" @click="openSymbolDialog"><Omega /></Tool>
        <Tool label="公式" split :items="formulaQuickItems" @click="openFormulaDialog" @choose="formulaQuickChoice">
          <Icon kind="formula" />
        </Tool><i />
        <Tool label="链接" @click="link"><Link /></Tool>
        <Tool label="书签" @click="dialog = 'bookmark'"><Bookmark /></Tool><i />
        <Tool label="控件" :items="Object.keys(controls)" @choose="run({ type: 'insertContentControl', subtype: controls[$event] })"><PanelTopOpen /></Tool>
        <Tool label="日期" @opening="refreshDates" :items="dateOptions" @choose="insertText"><Calendar /></Tool><i />
        <Tool label="目录" split :items="tocActions" @choose="toc" @click="toc('插入目录')"><Icon kind="list" /></Tool>
        <Tool label="签名" @click="inkTitle = '签名'"><PenTool /></Tool>
        <Tool label="分隔线" :items="['实线', '虚线', '双线']" @choose="divider"><Minus /></Tool>
        <Tool label="水印">
          <Droplet />
          <template #panel="{ close }">
            <WordPresets kind="watermark" :items="watermarkNames" :actions="['自定义水印', '移除文档水印']" @select="close(); setStamp($event)" />
          </template>
        </Tool>
        <Tool label="脚注尾注" :items="['插入脚注', '插入尾注']" @choose="run({ type: 'insertNote', noteKind: $event === '插入脚注' ? 'footnote' : 'endnote' })"><Footprints /></Tool>
        <Tool label="提及" title="在正文中插入成员姓名，不发送通知" :items="members" @choose="mention" @click="mention()"><AtSign /></Tool>
        <Tool label="图表" split :items="Object.keys(charts)" @click="openChartDialog('柱形图')" @choose="openChartDialog($event as ChartKind)"><ChartColumn /></Tool>
        <Tool label="更新域" @click="run({ type: 'updateFields', scope: 'document' })"><RefreshCw /></Tool>
      </template>
    </template>

    <template v-else-if="tab === '审阅'">
      <Tool label="评论" split @click="emit('review', '新建评论')" :pressed="side === 'comments'" :items="['新建评论', '全部评论', '上一条评论', '下一条评论', '关闭侧栏']" @choose="emit('review', $event)"><MessageSquareText /></Tool><i />
      <Tool :label="mode === 'suggesting' ? '停止跟踪修订' : '开始跟踪修订'" :pressed="mode === 'suggesting'" :disabled="mode === 'viewing'" @click="review(mode === 'suggesting' ? '停止跟踪修订' : '开始跟踪修订')"><PenTool /></Tool>
      <Tool label="修订" split @click="emit('review', '查看修订')" :pressed="side === 'revisions'" :items="['提出修改', '查看修订', '接受当前修订', '拒绝当前修订']" @choose="review"><Icon kind="edit" /></Tool>
      <Tool label="修订设置" :items="['显示全部修订', '仅查看插入', '仅查看删除', '显示协作者颜色', '比较文档']" @choose="settings"><FileCog /></Tool>
      <Tool label="上一条" @click="emit('review', '上一条')"><Icon kind="previous" /></Tool>
      <Tool label="下一条" @click="emit('review', '下一条')"><Icon kind="next" /></Tool><i />
      <Tool label="限制编辑" :pressed="state?.documentProtection?.enforced" @click="protect"><Icon kind="lock" accent="#19864a" /></Tool>
      <Tool label="保护区域" :items="['保护当前段落', '取消当前段落保护']" @choose="protectRegion"><Icon kind="protect" /></Tool><i />
      <Tool label="校对" @click="emit('proof', '检查全文')"><FileSearch /></Tool>
      <Tool label="拼写检查"  :items="['检查全文', '检查当前段落']" @choose="emit('proof', $event)"><SpellCheck /></Tool>
    </template>

    <template v-else-if="tab === '视图'">
      <Tool label="大纲" :pressed="outline" @click="emit('navigate', 'headings')"><Icon kind="list" /></Tool>
      <Tool :label="single ? '单页' : '连页'" :items="['连页', '单页', '适合页宽', '跳转到页面', showName ? '隐藏文件名' : '显示文件名']" @choose="emit('view', $event)"><Icon kind="continuous" /></Tool>
      <Tool label="显示协作者颜色" :pressed="colorsOn" @click="emit('view', 'colors')"><span class="paint" style="--swatch:#ed811e"><img class="office-glyph" :src="ribbonIcon('突出显示')" alt="" /></span></Tool>
      <Tool label="标记" :pressed="state?.showParagraphMarks" @click="run({ type: 'toggleParagraphMarks' })"><ArrowLeftRight /></Tool>
      <Tool label="标尺" :pressed="rulers" @click="emit('view', 'rulers')"><Icon kind="ruler" /></Tool>
      <Tool label="多页" :pressed="multi" @click="emit('view', 'multi')"><Icon kind="pages" /></Tool>
      <Tool label="护眼模式" :pressed="soothing" @click="emit('view', 'soothing')"><Eye /></Tool>
    </template>

    <template v-else-if="tab === '效率'">
      <Tool v-if="canDownload" label="导出为PDF" @click="emit('pdf')"><FileDown /></Tool>
      <Tool v-if="canDownload" label="导出为图片" title="导出当前页为 PNG" @click="emit('image')"><ImageDown /></Tool>
      <Tool label="智能格式整理" :items="tidyOptions" @choose="tidy"><ListFilter /></Tool>
      <Tool label="校对" @click="emit('proof', '检查全文')"><FileSearch /></Tool>
      <Tool label="拼写检查"  :items="['检查全文', '检查当前段落']" @choose="emit('proof', $event)"><SpellCheck /></Tool>
      <Tool v-if="canDownload" label="提取文字" @click="extract"><FileText /></Tool>
      <Tool label="查找替换" @click="emit('navigate', 'find')"><Search /></Tool>
      <Tool label="比较文档" @click="comparison?.click()"><Files /></Tool>
    </template>

    <WordInk v-if="inkTitle" :title="inkTitle" @close="inkTitle = ''" @insert="addInk" />
    <input ref="comparison" type="file" hidden accept=".docx" @change="compareFile" />
    <input ref="picture" type="file" hidden accept="image/png,image/jpeg,image/webp,image/gif" @change="imageFile" />

    <!-- 页眉页脚详细设置 -->
    <el-dialog v-model="headerOpen" append-to-body :z-index="3350" title="页眉页脚设置" width="min(460px, 94vw)" class="word-entry">
      <form class="style-edit" @submit.prevent="saveHeader">
        <WordMeasure label="页眉顶端距离" :twips="header.top" @change="header.top = $event" />
        <WordMeasure label="页脚底端距离" :twips="header.bottom" @change="header.bottom = $event" />
        <div class="hf-preset-row">
          <span>快捷距离</span>
          <el-button size="small" @click="header.top = 720; header.bottom = 720">常规 (1.27cm)</el-button>
          <el-button size="small" @click="header.top = 1417; header.bottom = 1417">公文宽距 (2.5cm)</el-button>
        </div>
        <label><input v-model="header.first" type="checkbox" />本节首页不同</label>
        <label><input v-model="header.even" type="checkbox" />全文奇偶页不同</label>
        <div class="dialog-actions">
          <el-button @click="headerOpen = false">取消</el-button>
          <el-button type="primary" native-type="submit">应用</el-button>
        </div>
      </form>
    </el-dialog>

    <!-- 页面背景详细弹窗（主按钮点击时打开） -->
    <el-dialog v-model="pageBgDialogOpen" append-to-body :z-index="3350" title="页面背景颜色" width="min(420px, 94vw)" class="word-entry">
      <div class="color-panel modal-panel">
        <button type="button" class="panel-clear" @click="applyPageBackground(''); dialog = ''">无背景颜色（恢复纯白）</button>
        <div class="panel-label">柔和护眼与公文纸底色</div>
        <div class="bg-presets-grid">
          <button
            v-for="(hex, name) in backgrounds"
            :key="name"
            type="button"
            class="bg-preset-btn"
            :class="{ active: (pageBg || '') === hex }"
            @click="applyPageBackground(hex); dialog = ''"
          >
            <span class="swatch" :style="{ background: hex ? '#' + hex : '#ffffff' }" />
            <span>{{ name }}</span>
          </button>
        </div>
        <div class="panel-label">标准色板</div>
        <div class="swatch-grid wide">
          <button
            v-for="hex in PAGE_BG_PALETTE"
            :key="hex"
            type="button"
            class="color-chip"
            :class="{ active: (pageBg || '').toUpperCase() === hex.replace('#', '').toUpperCase() }"
            :style="{ background: hex }"
            @click="applyPageBackground(hex.replace('#', '')); dialog = ''"
          />
        </div>
        <div class="custom-color-row">
          <span>自定义色</span>
          <input v-model="customBgHex" type="color" aria-label="自定义页面背景色" />
          <input v-model="customBgHex" type="text" class="hex-input" maxlength="7" />
          <button type="button" class="apply-mini" @click="applyPageBackground(customBgHex); dialog = ''">应用</button>
        </div>
      </div>
    </el-dialog>

    <!-- @docx-editor.dev/vue 原生设置弹窗 -->
    <Teleport to="body">
      <div v-if="nativeDialogOpen" class="docx-editor word-dialog-layer">
        <DocxEditor.PageSetupDialog v-if="dialog === 'page'" open @close="dialog = ''" />
        <DocxEditor.PageNumbersDialog v-if="dialog === 'number'" open @close="dialog = ''" />
        <DocxEditor.WatermarkDialog v-if="dialog === 'watermark'" open @close="dialog = ''" />
        <DocxEditor.BookmarkDialog v-if="dialog === 'bookmark'" open @close="dialog = ''" />
        <DocxEditor.ParagraphDialog v-if="dialog === 'paragraph'" open @close="dialog = ''" />
        <DocxEditor.ImagePropertiesDialog v-if="dialog === 'image'" open @close="dialog = ''" />
      </div>
    </Teleport>

    <!-- 样式管理弹窗 -->
    <el-dialog v-model="stylesOpen" append-to-body :z-index="3350" title="样式管理" width="420px" class="word-entry">
      <form v-if="editingStyle" class="style-edit" @submit.prevent="saveStyle">
        <strong>修改「{{ editingStyle.label }}」</strong>
        <div class="sample" :style="{ fontFamily: editingStyle.family, fontSize: editingStyle.size + 'pt', fontWeight: editingStyle.bold ? 700 : 400, fontStyle: editingStyle.italic ? 'italic' : 'normal', color: editingStyle.color }">
          文档样式预览 Aa 123
        </div>
        <label>字体<select v-model="editingStyle.family"><option v-for="font in families" :key="font">{{ font }}</option></select></label>
        <label>字号（磅）<input v-model.number="editingStyle.size" type="number" step="0.5" min="1" max="400" required /></label>
        <label>颜色<input v-model="editingStyle.color" type="color" /></label>
        <div class="checks">
          <label><input v-model="editingStyle.bold" type="checkbox" />加粗</label>
          <label><input v-model="editingStyle.italic" type="checkbox" />斜体</label>
        </div>
        <small>保存后，文档中使用此样式的段落会一起更新。单独指定的文字格式仍会保留。</small>
        <div class="dialog-actions">
          <el-button @click="editingStyle = undefined">返回</el-button>
          <el-button type="primary" native-type="submit" :loading="styling">保存样式</el-button>
        </div>
      </form>
      <div v-else class="styles-panel">
        <div v-for="label in allStyles" :key="label">
          <span :style="headingSize(label)">{{ label }}</span>
          <button @click="editStyle(label)">修改</button>
          <button @click="style(label); dialog = ''">应用到选区</button>
        </div>
      </div>
    </el-dialog>

    <!-- 分类符号插入弹窗 -->
    <el-dialog v-model="symbolOpen" append-to-body :z-index="3350" title="插入符号与特殊字符" width="min(480px, 94vw)" class="word-entry">
      <div class="symbol-tabs">
        <button
          v-for="(items, cat) in SYMBOL_CATEGORIES"
          :key="cat"
          type="button"
          class="sym-tab"
          :class="{ active: symbolCategory === cat }"
          @click="symbolCategory = cat"
        >
          {{ cat }}
        </button>
      </div>
      <div class="symbols">
        <button v-for="s in SYMBOL_CATEGORIES[symbolCategory]" :key="s" @mousedown.prevent @click="insertText(s); dialog = ''">
          {{ s }}
        </button>
      </div>
    </el-dialog>

    <!-- 详情扩展弹窗：页面边框、分栏、公式、图形、流程图/思维导图 -->
    <WordPageBorderDialog
      v-if="borderDialogOpen"
      :initial="currentBorders"
      @close="borderDialogOpen = false"
      @apply="applyPageBorders"
    />
    <WordColumnDialog
      v-if="columnDialogOpen"
      :initial="currentColumns"
      @close="columnDialogOpen = false"
      @apply="applyCustomColumns"
    />
    <WordFormulaDialog
      v-if="formulaDialog"
      @close="formulaDialog = false"
      @insert="insertFormulaPayload"
    />
    <WordShapeDialog
      v-if="shapeDialogKind"
      :initial-kind="shapeDialogKind"
      @close="shapeDialogKind = undefined"
      @insert="insertShapePayload"
    />
    <WordDiagramDialog
      v-if="diagramDialog"
      :kind="diagramDialog"
      @close="diagramDialog = undefined"
      @insert="insertDiagramPayload"
    />
    <WordChartDialog
      v-if="chartDialog"
      :initial-type="chartDialog"
      @close="chartDialog = undefined"
      @insert="insertChartPayload"
    />
  </div>
</template>

<script setup lang="ts">
import { ElButton, ElDialog } from 'element-plus';
import WordPresets from './WordPresets.vue';
import { wordDates, watermarkNames, watermarkPreset } from './wordPresets';
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue';
import { DocxEditor, type NavigationTabValue } from '@docx-editor.dev/vue';
import type { Editor, EditorCommand } from '@docx-editor.dev/core';
import { ElMessage, ElMessageBox } from 'element-plus';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  ArrowLeftRight,
  AtSign,
  Baseline,
  Bold,
  Bookmark,
  Calendar,
  ChartColumn,
  CirclePlus,
  Droplet,
  Eraser,
  Eye,
  FileCog,
  FileDown,
  FileSearch,
  FileText,
  Files,
  Footprints,
  ImageDown,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link,
  List,
  ListFilter,
  ListOrdered,
  MessageSquareText,
  Minus,
  Omega,
  Paintbrush,
  PaintbrushVertical,
  PanelTopOpen,
  PenTool,
  Printer,
  Redo2,
  RefreshCw,
  Search,
  SpellCheck,
  Square,
  SquareCheck,
  Strikethrough,
  Table2,
  TextCursorInput,
  Underline,
  Undo2,
  WrapText,
  Wrench
} from 'lucide-vue-next';
import { updateWordStyle, resetCharacterStyle, type WordStyleSettings } from './wordStyles';
import { saveBlob } from '../toolbar/save';
import WordMeasure from './WordMeasure.vue';
import WordInk from './WordInk.vue';
import WordPageBorderDialog from './WordPageBorderDialog.vue';
import WordColumnDialog from './WordColumnDialog.vue';
import WordFormulaDialog from './WordFormulaDialog.vue';
import WordShapeDialog from './WordShapeDialog.vue';
import WordDiagramDialog from './WordDiagramDialog.vue';
import WordChartDialog from './WordChartDialog.vue';
import { tidyOptions, tidyParagraphs } from './wordTidy';
import { createWordPainter, type WordPainterController, type WordPainterState } from './wordPainter';
import Tool from './WordTool.vue';
import Icon from './WordIcon.vue';
import { ribbonIcon } from './officeRibbonIcon';
import {
  layoutChange,
  readPageVisualConfig,
  type ColumnConfig,
  type PageBorderConfig
} from './wordLayout';
import {
  insertCustomChart,
  insertCustomDiagram,
  insertCustomShape,
  insertPicture,
  type ChartKind,
  type CustomChartOptions,
  type CustomDiagramOptions,
  type CustomShapeOptions,
  type ShapeKind
} from './wordInsert';
import { FORMULA_PRESETS } from './wordFormula';

const props = withDefaults(
  defineProps<{
    tab: string;
    name: string;
    rulers: boolean;
    soothing: boolean;
    engine: Editor;
    outline: boolean;
    colorsOn: boolean;
    showName?: boolean;
    single: boolean;
    multi: boolean;
    side: string;
    mode: string;
    members: string[];
    revision: number;
    pageBg: string;
    state?: ReturnType<Editor['snapshot']>;
    canDownload?: boolean;
  }>(),
  { canDownload: false }
);

const root = ref<HTMLElement>();

const emit = defineEmits<{
  pdf: [];
  navigate: [NavigationTabValue];
  measure: [];
  view: [string];
  image: [];
  review: [string];
  proof: [string];
  refresh: [];
  'page-bg': [hex: string];
}>();

const dialog = ref('');
const painterState = ref<WordPainterState>({ mode: 'off', level: 'none', active: false, locked: false });
const painterTitle = computed(() => {
  if (painterState.value.mode === 'locked') return '格式刷已锁定（按 Esc 取消）';
  if (painterState.value.mode === 'once') return '格式刷已开启（应用一次，按 Esc 取消）';
  return '格式刷（双击锁定）';
});
let painter: WordPainterController | undefined;
let stopPainterState: (() => void) | undefined;

function bindPainter(engine?: Editor) {
  stopPainterState?.();
  stopPainterState = undefined;
  painter?.dispose();
  painter = undefined;
  if (!engine) return;
  painter = createWordPainter(engine, () => root.value?.closest<HTMLElement>('.word-canvas') ?? null);
  stopPainterState = painter.subscribe(state => {
    painterState.value = state;
  });
  painterState.value = painter.state();
}

function useFormatPainter() {
  if (!painter) return;
  if (!painter.press()) {
    ElMessage.warning('请先将光标放在要复制格式的正文中');
    return;
  }
  emit('refresh');
}
const inkTitle = ref('');
const formulaDialog = ref(false);
const borderDialogOpen = ref(false);
const columnDialogOpen = ref(false);
const shapeDialogKind = ref<ShapeKind>();
const diagramDialog = ref<'流程图' | '思维导图'>();
const chartDialog = ref<ChartKind>();
const savedSelection = shallowRef<ReturnType<Editor['getSelectionRange']>>(null);
const currentBorders = shallowRef<PageBorderConfig | null>(null);
const currentColumns = ref<ColumnConfig>({ count: 1, spaceTwips: 720, separator: false });

const quickItems = [
  '表格',
  '图片',
  '形状',
  '文本框',
  '目录',
  '链接',
  '页码',
  '签名',
  '绘图',
  '符号',
  '分隔线',
  '水印',
  '日期',
  '空白页',
  '分页',
  '控件',
  '书签',
  '公式',
  '脚注尾注',
  '提及'
];
const quickIcons = [
  Table2,
  ImageDown,
  Square,
  TextCursorInput,
  List,
  Link,
  FileText,
  PenTool,
  Paintbrush,
  Omega,
  Minus,
  Droplet,
  Calendar,
  FileText,
  Files,
  PanelTopOpen,
  Bookmark,
  Baseline,
  Footprints,
  AtSign
];

const spacingOptions = ['1', '1.25', '1.5', '1.75', '2', '2.5', '3', '其他(M)...'];
const lastHighlight = ref('黄色');
const picture = ref<HTMLInputElement>();

const nativeDialogOpen = computed(() =>
  ['page', 'number', 'watermark', 'bookmark', 'paragraph', 'image'].includes(dialog.value)
);
const pageBgDialogOpen = computed({
  get: () => dialog.value === 'page-bg',
  set: v => {
    if (!v && dialog.value === 'page-bg') dialog.value = '';
  }
});
const stylesOpen = computed({
  get: () => dialog.value === 'styles',
  set: v => {
    if (!v) dialog.value = '';
  }
});
const symbolOpen = computed({
  get: () => dialog.value === 'symbols',
  set: v => {
    if (!v) dialog.value = '';
  }
});

const SYMBOL_CATEGORIES: Record<string, string[]> = {
  常用符号: Array.from('✓✔☑☐✗★☆●○■□▲△◆◇©®™§※•·—…【】《》'),
  数学符号: Array.from('±×÷≈≠≤≥∞∑∏√∫∂∇∈∉∩∪⊂⊆∝∠⊥πΩ'),
  希腊字母: Array.from('αβγδεζηθικλμνξοπρστυφχψωΔΘΛΞΠΣΦΨΩ'),
  箭头与序号: Array.from('→←↑↓↔⇒⇐⇔①②③④⑤⑥⑦⑧⑨⑩ⅠⅡⅢⅣⅤ'),
  单位与货币: Array.from('℃℉°‰‱¥￥$€£¢㎡㎥㎏㎞')
};
const symbolCategory = ref<keyof typeof SYMBOL_CATEGORIES>('常用符号');

const marks = [
  { key: 'bold', title: '加粗', icon: Bold },
  { key: 'italic', title: '斜体', icon: Italic },
  { key: 'underline', title: '下划线', icon: Underline },
  { key: 'strike', title: '删除线', icon: Strikethrough }
] as const;
const alignments = [
  { key: 'left', title: '左对齐', icon: AlignLeft },
  { key: 'center', title: '居中', icon: AlignCenter },
  { key: 'right', title: '右对齐', icon: AlignRight },
  { key: 'both', title: '两端对齐', icon: AlignJustify }
] as const;

const sizes: Record<string, number> = {
  初号: 42,
  小初: 36,
  一号: 26,
  小一: 24,
  二号: 22,
  小二: 18,
  三号: 16,
  小三: 15,
  四号: 14,
  小四: 12,
  五号: 10.5,
  小五: 9,
  六号: 7.5,
  小六: 6.5,
  七号: 5.5,
  八号: 5,
  自定义: 0
};

const highlightColors: Record<string, [string, string]> = {
  黄色: ['FFFF00', 'yellow'],
  绿色: ['00FF00', 'green'],
  青色: ['00FFFF', 'cyan'],
  粉色: ['FF00FF', 'magenta'],
  蓝色: ['0000FF', 'blue'],
  红色: ['FF0000', 'red'],
  深蓝: ['000080', 'darkBlue'],
  深绿: ['008000', 'darkGreen'],
  深红: ['800000', 'darkRed'],
  灰色: ['C0C0C0', 'lightGray']
};

const TEXT_COLOR_PALETTE = [
  '#000000', '#1F2937', '#4B5563', '#6B7280', '#9CA3AF', '#D1D5DB', '#F3F4F6', '#FFFFFF',
  '#B91C1C', '#DC2626', '#EA580C', '#D97706', '#16A34A', '#0D9488', '#2563EB', '#4F46E5',
  '#7F1D1D', '#991B1B', '#9A3412', '#854D0E', '#14532D', '#134E4A', '#1E3A8A', '#312E81',
  '#FCA5A5', '#FDBA74', '#FDE047', '#86EFAC', '#5EEAD4', '#93C5FD', '#C4B5FD', '#F9A8D4'
];

const ink = ref('#2563eb');
const customInkHex = ref('#2563eb');
const highlight = ref('#ffff00');

const backgrounds: Record<string, string> = {
  纯白默认: '',
  护眼浅绿: 'E4F2DF',
  象牙米黄: 'FFF6DA',
  淡天青蓝: 'E7F2FF',
  柔暖米白: 'FFFDF6',
  浅灰宣纸: 'F4F5F7',
  樱花淡粉: 'FDECEF',
  薄荷淡青: 'E2F6F0'
};

const PAGE_BG_PALETTE = [
  '#FFFFFF', '#F8FAFC', '#F1F5F9', '#E2E8F0', '#FEF9C3', '#FEF3C7', '#FFEDD5', '#FFE4E6',
  '#DCFCE7', '#D1FAE5', '#CCFBF1', '#E0F2FE', '#DBEAFE', '#E0E7FF', '#EDE9FE', '#FCE7F3'
];
const customBgHex = ref('#E4F2DF');

const borderQuickItems = ['细实线方框', '双线公文框', '阴影边框', '虚线边框', '无边框', '页面边框详细设置...'];

const papers: Record<string, [number, number]> = {
  A4: [11906, 16838],
  A3: [16838, 23811],
  '5号信封': [6180, 7313],
  '6号信封': [6746, 12983],
  '7号信封': [9128, 12926],
  '9号信封': [12926, 18312],
  A5: [8391, 11906],
  B5: [9978, 14173],
  Letter: [12240, 15840],
  Legal: [12240, 20160]
};
const positions = ['页眉左侧', '页眉中间', '页眉右侧', '页脚左侧', '页脚中间', '页脚右侧'];
const numbers = ['插入页码', '页码和总页数', '页眉页码', '总页数', '页码设置'];
// [top, bottom, left, right] in twips (1cm ≈ 567 twips)
const margins: Record<string, [number, number, number, number]> = {
  普通: [1440, 1440, 1800, 1800],
  窄: [720, 720, 720, 720],
  适中: [1440, 1440, 1080, 1080],
  宽: [1440, 1440, 2880, 2880],
  公文标准: [2098, 1984, 1588, 1474]
};
const columns = ['一栏', '两栏', '三栏', '四栏', '更多分栏设置...'];

const cm = (twips: number) => Number((twips * 2.54 / 1440).toFixed(2));

const currentMargin = computed(() => {
  const m = props.state?.pageSetup?.marginsTwips;
  return (
    m &&
    Object.keys(margins).find(k => {
      const [t, b, l, r] = margins[k];
      return (
        Math.abs(m.top - t) < 10 &&
        Math.abs(m.bottom - b) < 10 &&
        Math.abs(m.left - l) < 10 &&
        Math.abs(m.right - r) < 10
      );
    })
  );
});

const currentPaper = computed(() => {
  const setup = props.state?.pageSetup;
  if (!setup) return undefined;
  const { pageWidthTwips: w, pageHeightTwips: h } = setup;
  return Object.keys(papers).find(
    k => Math.abs(papers[k][0] - Math.min(w, h)) < 4 && Math.abs(papers[k][1] - Math.max(w, h)) < 4
  );
});

const headerOpen = ref(false);
const header = ref({ top: 720, bottom: 720, first: false, even: false, sectionIndex: 0 });
const lines: Record<string, { style: string; size: number; css: string }> = {
  无横线: { style: 'nil', size: 0, css: 'none' },
  细实线: { style: 'single', size: 4, css: '1px solid' },
  粗实线: { style: 'single', size: 12, css: '3px solid' },
  双线: { style: 'double', size: 6, css: '4px double' },
  虚线: { style: 'dashed', size: 6, css: '1px dashed' },
  点线: { style: 'dotted', size: 6, css: '1px dotted' }
};

function openHeaderSettings() {
  const info = props.engine.getHeaderFooterState();
  header.value = {
    top: info?.headerDistanceTwips ?? 720,
    bottom: info?.footerDistanceTwips ?? 720,
    first: !!info?.titlePage,
    even: !!info?.evenAndOddHeaders,
    sectionIndex: info?.sectionIndex ?? 0
  };
  headerOpen.value = true;
}

function headerLine(label: string) {
  if (props.mode !== 'editing' || props.state?.documentProtection?.enforced) {
    return ElMessage.warning('请切换到可编辑的文档');
  }
  if (props.engine.getHeaderFooterState()?.editing !== 'header' && !run({ type: 'editHeaderFooter', position: 'header' })) {
    return;
  }
  const info = props.engine.getHeaderFooterState();
  if (!info?.partName || info.editing !== 'header') return ElMessage.warning('请先打开要修改的页眉');
  if (info.inherited) return ElMessage.warning('当前页眉与前一节相同，请先在来源节调整横线');
  void layout({ header: info.partName, style: lines[label].style, size: lines[label].size });
}

function saveHeader() {
  const { top, bottom, first, even, sectionIndex } = header.value;
  const height = props.engine.getPageSetup()?.pageHeightTwips ?? 16838;
  if (top + bottom >= height) return ElMessage.warning('页眉、页脚距离之和应小于纸张高度');
  if (
    run({
      type: 'setHeaderFooterOptions',
      headerDistanceTwips: top,
      footerDistanceTwips: bottom,
      titlePage: first,
      evenAndOddHeaders: even,
      sectionIndex
    })
  ) {
    headerOpen.value = false;
  }
}

async function applyPageBackground(raw: string) {
  const hex = raw.replace(/^#/, '').toUpperCase();
  try {
    await layoutChange(props.engine, { background: hex });
    emit('page-bg', hex);
    emit('refresh');
    if (hex) customBgHex.value = `#${hex}`;
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

async function openPageBorderDialog() {
  try {
    const bytes = await props.engine.save();
    currentBorders.value = readPageVisualConfig(bytes).borders;
  } catch {
    currentBorders.value = null;
  }
  borderDialogOpen.value = true;
}

async function applyPageBorders(config: PageBorderConfig | null, scope: 'document' | 'section') {
  try {
    await layoutChange(props.engine, { pgBorders: config, scope });
    borderDialogOpen.value = false;
    emit('refresh');
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

function quickBorder(choice: string) {
  if (choice === '页面边框详细设置...') {
    void openPageBorderDialog();
    return;
  }
  if (choice === '无边框') {
    void applyPageBorders(null, 'document');
    return;
  }
  const makeEdge = (val: string, sz: number, color: string) => ({ val, sz, color, space: 24 });
  const presetMap: Record<string, PageBorderConfig> = {
    细实线方框: {
      offsetFrom: 'page',
      display: 'allPages',
      zOrder: 'front',
      shadow: false,
      top: makeEdge('single', 6, '1E5FC7'),
      bottom: makeEdge('single', 6, '1E5FC7'),
      left: makeEdge('single', 6, '1E5FC7'),
      right: makeEdge('single', 6, '1E5FC7')
    },
    双线公文框: {
      offsetFrom: 'page',
      display: 'allPages',
      zOrder: 'front',
      shadow: false,
      top: makeEdge('double', 12, '1F2937'),
      bottom: makeEdge('double', 12, '1F2937'),
      left: makeEdge('double', 12, '1F2937'),
      right: makeEdge('double', 12, '1F2937')
    },
    阴影边框: {
      offsetFrom: 'page',
      display: 'allPages',
      zOrder: 'front',
      shadow: true,
      top: makeEdge('single', 12, '000000'),
      bottom: makeEdge('single', 12, '000000'),
      left: makeEdge('single', 12, '000000'),
      right: makeEdge('single', 12, '000000')
    },
    虚线边框: {
      offsetFrom: 'page',
      display: 'allPages',
      zOrder: 'front',
      shadow: false,
      top: makeEdge('dashed', 8, '2563EB'),
      bottom: makeEdge('dashed', 8, '2563EB'),
      left: makeEdge('dashed', 8, '2563EB'),
      right: makeEdge('dashed', 8, '2563EB')
    }
  };
  const cfg = presetMap[choice];
  if (cfg) void applyPageBorders(cfg, 'document');
}

async function chooseColumns(choice: string) {
  if (choice === '更多分栏设置...') {
    try {
      const bytes = await props.engine.save();
      currentColumns.value = readPageVisualConfig(bytes).columns;
    } catch {
      currentColumns.value = { count: 1, spaceTwips: 720, separator: false };
    }
    columnDialogOpen.value = true;
    return;
  }
  const idx = columns.indexOf(choice);
  if (idx >= 0) void layout({ columns: idx + 1 });
}

async function applyCustomColumns(cfg: ColumnConfig) {
  try {
    await layoutChange(props.engine, {
      columns: cfg.count,
      spaceTwips: cfg.spaceTwips,
      separator: cfg.separator
    });
    columnDialogOpen.value = false;
    emit('refresh');
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

const comparison = ref<HTMLInputElement>();
async function compareFile(event: Event) {
  const input = event.target as HTMLInputElement;
  const file = input.files?.[0];
  input.value = '';
  if (!file) return;
  if (!/\.docx$/i.test(file.name) || !file.size || file.size > 20 * 1024 * 1024) {
    return ElMessage.warning('请选择 20 MB 以内的 DOCX 文档');
  }
  const editor = props.engine;
  const rev = editor.getDocumentHandle().revision;
  if (
    !(await ElMessageBox.confirm('将所选文档和当前正文的差异写入修订，已有修订保留。继续吗？', '比较文档', {
      customClass: 'word-prompt'
    }).catch(() => false))
  ) {
    return;
  }
  try {
    const revised = new Uint8Array(await file.arrayBuffer());
    if (editor !== props.engine || editor.getDocumentHandle().revision !== rev) {
      return ElMessage.warning('正文已改变，请重新比较');
    }
    const result = editor.exec({ type: 'compareDocuments', revised, keepOriginalRevisions: true });
    if (!result.ok || !result.compareDocuments?.ok) {
      return ElMessage.warning('当前文档不支持写入对比修订，请使用历史版本对比内容');
    }
    if (!result.compareDocuments.changed) return ElMessage.info('未检测到差异');
    emit('refresh');
    emit('review', '查看修订');
  } catch {
    ElMessage.warning('无法读取对比文档');
  }
}

const breaks: Record<string, 'page' | 'section' | 'sectionContinuous' | 'line'> = {
  分页符: 'page',
  换行符: 'line',
  下一页分节符: 'section',
  连续分节符: 'sectionContinuous'
};
const controls: Record<string, 'plainText' | 'richText' | 'date' | 'dropdown' | 'comboBox'> = {
  纯文本: 'plainText',
  富文本: 'richText',
  日期: 'date',
  下拉列表: 'dropdown',
  组合框: 'comboBox'
};
const charts: Record<string, 'columnClustered' | 'barClustered' | 'pie' | 'line'> = {
  柱形图: 'columnClustered',
  条形图: 'barClustered',
  饼图: 'pie',
  折线图: 'line'
};

const dateOptions = ref(wordDates(new Date()));
function refreshDates() { dateOptions.value = wordDates(new Date()); }

function setStamp(text: string) {
  if (text === '自定义水印') dialog.value = 'watermark';
  else run({ type: 'setWatermark', watermark: watermarkNames.includes(text) ? watermarkPreset(text) : null });
}

const format = computed(() => props.state?.formatting);
const family = computed(() => format.value?.fontFamily || '宋体');
import { localFamilies, chineseFamilies } from './officeFonts';
const documentFamilies = shallowRef<string[]>([]);
const families = computed(() => [...new Set([...chineseFamilies, ...localFamilies.value, ...documentFamilies.value])]);
const styles = shallowRef<{ label: string; id: string }[]>([]);

function loadStyles() {
  documentFamilies.value = Array.from(
    new Set(['宋体', '黑体', '微软雅黑', '楷体', '仿宋', '等线', 'Times New Roman', 'Arial', ...props.engine.getAvailableFonts()])
  );
  styles.value = props.engine
    .getDocumentStyles()
    .filter(s => s.type === 'paragraph' && !s.hidden)
    .map(s => ({
      id: s.styleId,
      label: s.name.replace(/^normal$/i, '正文').replace(/^(?:heading|标题)\s*(\d+)$/i, '标题 $1')
    }));
}

watch(() => props.engine, loadStyles, { immediate: true });
watch(() => props.engine, bindPainter, { immediate: true });
watch(() => props.state?.formatPainter, () => painter?.refresh(), { deep: true });
watch(() => props.tab, t => {
  if (t === '开始') loadStyles();
});

const styleLabel = computed(() => styles.value.find(s => s.id === format.value?.styleId)?.label || '正文');
const sizeLabel = computed(
  () => Object.keys(sizes).find(key => sizes[key] === (format.value?.fontSizePt ?? 10.5)) || String(format.value?.fontSizePt)
);

onMounted(() => {
  painter?.refresh();
  emit('measure');
  requestAnimationFrame(() => emit('measure'));
  void document.fonts?.ready.then(() => emit('measure'));
});

onBeforeUnmount(() => {
  stopPainterState?.();
  stopPainterState = undefined;
  painter?.dispose();
  painter = undefined;
});

function keepSelection(event: MouseEvent) {
  if (event.target instanceof Element && event.target.closest('button')) event.preventDefault();
}

function run(command: EditorCommand) {
  const result = props.engine.exec(command);
  if (!result.ok) ElMessage.warning('当前选区无法执行此操作，请检查光标位置和编辑模式');
  emit('refresh');
  return result.ok;
}

async function ask(title: string, message: string, value = '') {
  const result = await ElMessageBox.prompt(message, title, {
    customClass: 'word-prompt',
    inputValue: value,
    confirmButtonText: '确定',
    cancelButtonText: '取消'
  }).catch(() => null);
  return result?.value?.trim();
}

async function fontSize(label: string) {
  const pt = sizes[label] || Number(await ask('字号', '输入磅值（1 至 400）'));
  if (!pt) return;
  if (pt < 1 || pt > 400) return ElMessage.warning('字号超出范围');
  run({ type: 'applyFormatting', marks: { fontSizePt: pt } });
}

function script(action: string) {
  run({ type: 'applyFormatting', marks: { superscript: action === '上标', subscript: action === '下标' } });
}

function paint(kind: string, label: string) {
  if (kind !== 'highlight') return;
  const [hex, name] = highlightColors[label] || highlightColors['黄色'];
  lastHighlight.value = label;
  if (run({ type: 'applyFormatting', marks: { highlight: name } })) highlight.value = '#' + hex;
}

function clearHighlight() {
  if (run({ type: 'applyFormatting', marks: { highlight: 'none' } })) highlight.value = '#ffffff';
}

function applyTextColor(hexWithHash: string) {
  const hex = hexWithHash.replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(hex)) return;
  if (run({ type: 'applyFormatting', marks: { color: { kind: 'hex', value: hex } } })) {
    ink.value = '#' + hex;
    customInkHex.value = '#' + hex;
  }
}

const primaryStyles = ['正文', '标题 1', '标题 2', '标题 3', '标题 4'];
const allStyles = computed(() => Array.from(new Set([...primaryStyles, ...styles.value.map(s => s.label)])));
const styleOptions = [...primaryStyles, '默认段落字体', '样式管理'];
const editingStyle = ref<WordStyleSettings>();
const styling = ref(false);

function headingSize(label: string) {
  const n = Number(label.match(/^标题 (\d+)$/)?.[1]);
  return n ? { fontSize: ([14, 23, 20, 19, 16][n] || 14) + 'px', fontWeight: 600 } : {};
}

function styleSettings(label: string): WordStyleSettings {
  const id = styles.value.find(s => s.label === label)?.id;
  const preview = props.engine.getDocumentStyles().find(s => s.styleId === id)?.preview;
  const level = primaryStyles.indexOf(label);
  const hex = preview?.color?.replace(/^#/, '');
  return {
    id: id || (level > 0 ? 'Heading' + level : 'Normal'),
    label,
    family: preview?.fontFamily || (level > 0 ? '黑体' : '宋体'),
    size: preview?.fontSizePt ?? ([10.5, 18, 16, 14, 12][level] || 10.5),
    bold: preview?.bold ?? level > 0,
    italic: preview?.italic ?? false,
    color: hex && /^[a-f0-9]{6}$/i.test(hex) ? '#' + hex : '#000000'
  };
}

function editStyle(label: string) {
  editingStyle.value = styleSettings(label);
  dialog.value = 'styles';
}

async function saveStyle() {
  if (!editingStyle.value || styling.value) return;
  styling.value = true;
  try {
    await updateWordStyle(props.engine, { ...editingStyle.value });
    loadStyles();
    emit('refresh');
    editingStyle.value = undefined;
  } catch (error) {
    ElMessage.warning((error as Error).message);
  } finally {
    styling.value = false;
  }
}

async function style(label: string) {
  if (label === '样式管理') {
    editingStyle.value = undefined;
    dialog.value = 'styles';
    return;
  }
  try {
    if (label === '默认段落字体') {
      await resetCharacterStyle(props.engine);
      emit('refresh');
      return;
    }
    loadStyles();
    const settings = styleSettings(label);
    if (!styles.value.some(s => s.id === settings.id)) {
      await updateWordStyle(props.engine, settings);
      loadStyles();
    }
    run({ type: 'setParagraphStyle', styleId: settings.id });
  } catch (error) {
    ElMessage.warning((error as Error).message);
  }
}

function spacing(value: string) {
  if (value === '其他(M)...') dialog.value = 'paragraph';
  else run({ type: 'setLineSpacing', rule: 'multiple', value: parseFloat(value) });
}

function tidy(value: string) {
  tidyParagraphs(props.engine, value);
}

async function addInk(file: File) {
  try {
    await insertPicture(props.engine, file, savedSelection.value);
    inkTitle.value = '';
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

async function mention(name?: string) {
  const member = name || (await ask('提及', '输入成员姓名，仅插入文字，不发送通知'));
  if (member) insertText('@' + member + ' ');
}

function divider(value: string) {
  insertText((value === '实线' ? '─' : value === '虚线' ? '┄' : '═').repeat(28));
}

async function listAction(kind: 'bullet' | 'ordered', value: string) {
  if (value === '重新编号') return run({ type: 'restartListNumbering' });
  if (value === '继续编号') return run({ type: 'continueListNumbering' });
  if (value === '设置起始编号') {
    const input = await ask('设置起始编号', '输入 1 至 9999 的整数', '1');
    if (!input) return;
    if (!/^[1-9]\d{0,3}$/.test(input)) return ElMessage.info('编号应为 1 至 9999 的整数');
    return run({ type: 'restartListNumbering', startAt: Number(input) });
  }
  if (value.endsWith('缩进')) {
    return run({ type: 'adjustIndent', direction: value.startsWith('增加') ? 'increase' : 'decrease' });
  }
  run({ type: 'toggleList', kind });
}

const tocActions = ['插入目录', '更新目录', '删除目录'];
function toc(value: string) {
  if (value === '更新目录') return run({ type: 'refreshToc' });
  if (value === '删除目录') return run({ type: 'removeToc' });
  return run({ type: 'insertToc' });
}

const shapeQuickItems = [
  '矩形',
  '圆角矩形',
  '椭圆',
  '菱形',
  '三角形',
  '右箭头',
  '双向箭头',
  '五角星',
  '对话气泡',
  '打开图形详细编辑器...'
];

const formulaQuickItems = [
  '一元二次求根公式',
  '勾股定理',
  '定积分与牛顿-莱布尼茨',
  '样本均值与标准差',
  '同比增长率',
  '打开公式编辑器...'
];

function rememberCurrentSelection() {
  savedSelection.value = props.engine.getSelectionRange() ?? savedSelection.value;
}

function openPicturePicker() {
  rememberCurrentSelection();
  picture.value?.click();
}

function openSymbolDialog() {
  rememberCurrentSelection();
  dialog.value = 'symbols';
}

function openFormulaDialog() {
  rememberCurrentSelection();
  formulaDialog.value = true;
}

function openShapeDialog(kind: ShapeKind) {
  rememberCurrentSelection();
  shapeDialogKind.value = kind;
}

function openDiagramDialog(kind: '流程图' | '思维导图') {
  rememberCurrentSelection();
  diagramDialog.value = kind;
}

function openChartDialog(kind: ChartKind) {
  rememberCurrentSelection();
  chartDialog.value = kind;
}

function shapeChoice(choice: string) {
  if (choice === '打开图形详细编辑器...') {
    openShapeDialog('圆角矩形');
    return;
  }
  openShapeDialog(choice as ShapeKind);
}

async function insertShapePayload(opts: CustomShapeOptions) {
  try {
    await insertCustomShape(props.engine, opts, savedSelection.value);
    shapeDialogKind.value = undefined;
    emit('refresh');
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

async function insertDiagramPayload(opts: CustomDiagramOptions) {
  try {
    await insertCustomDiagram(props.engine, opts, savedSelection.value);
    diagramDialog.value = undefined;
    emit('refresh');
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

async function insertChartPayload(opts: CustomChartOptions) {
  try {
    await insertCustomChart(props.engine, opts, savedSelection.value);
    chartDialog.value = undefined;
    emit('refresh');
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

function formulaQuickChoice(choice: string) {
  if (choice === '打开公式编辑器...') {
    openFormulaDialog();
    return;
  }
  const preset = FORMULA_PRESETS.find(item => item.name === choice);
  if (preset) void insertFormulaPayload({ linear: preset.linear, oMathXml: preset.oMathXml });
}

async function insertFormulaPayload(payload: { linear: string; oMathXml?: string }) {
  if (!props.engine.getSelectionRange() && savedSelection.value) {
    props.engine.exec({ type: 'setSelection', range: savedSelection.value });
  }
  if (!payload.oMathXml) {
    insertText(payload.linear);
    formulaDialog.value = false;
    return;
  }
  const head = props.engine.getSelectionRange()?.head ?? savedSelection.value?.head;
  const rows = props.engine.getParagraphs();
  const idx = head ? rows.findIndex(r => r.blockId === head.blockId) : -1;
  if (idx < 0) {
    insertText(payload.linear);
    formulaDialog.value = false;
    return;
  }
  try {
    await layoutChange(props.engine, {
      oMathXml: payload.oMathXml,
      paragraphIndex: idx,
      fallbackText: payload.linear
    });
    formulaDialog.value = false;
    emit('refresh');
  } catch {
    insertText(payload.linear);
    formulaDialog.value = false;
  }
}

function imageAction(choice: string) {
  if (choice === '上传本地图片') {
    openPicturePicker();
  } else if (choice === '手绘 / 签名图片') {
    rememberCurrentSelection();
    inkTitle.value = '手绘插图';
  } else if (choice === '图片属性与裁剪设置') {
    if (!props.state?.image) {
      return ElMessage.info('请先在正文中单击选中一张图片，再设置属性');
    }
    dialog.value = 'image';
  }
}

const quickBranches = computed<Record<string, string[]>>(() => ({
  表格: tableItems.value,
  形状: shapeQuickItems,
  目录: tocActions,
  页码: numbers,
  符号: ['更多符号', '✓', '×', '→', '★', '℃', '±', '≤', '≥'],
  分隔线: ['实线', '虚线', '双线'],
  水印: ['设置文档水印', '移除文档水印'],
  日期: dateOptions.value,
  空白页: ['竖向', '横向'],
  分页: Object.keys(breaks),
  控件: Object.keys(controls),
  脚注尾注: ['插入脚注', '插入尾注'],
  公式: formulaQuickItems,
  提及: props.members
}));

function insertChoice(group: string, value: string) {
  switch (group) {
    case '表格':
      return table(value);
    case '形状':
      return shapeChoice(value);
    case '目录':
      return toc(value);
    case '页码':
      return furniture(value);
    case '分隔线':
      return divider(value);
    case '水印':
      if (value === '移除文档水印') return run({ type: 'setWatermark', watermark: null });
      dialog.value = 'watermark';
      return;
    case '符号':
      if (value === '更多符号') {
        dialog.value = 'symbols';
        return;
      }
      return insertText(value);
    case '日期':
      return insertText(value);
    case '空白页':
      return blank(value);
    case '分页':
      return run({ type: 'insertBreak', kind: breaks[value] });
    case '控件':
      return run({ type: 'insertContentControl', subtype: controls[value] });
    case '脚注尾注':
      return run({ type: 'insertNote', noteKind: value === '插入脚注' ? 'footnote' : 'endnote' });
    case '公式':
      return formulaQuickChoice(value);
    case '提及':
      return mention(value);
  }
}

function quickInsert(value: string) {
  if (value === '形状') openShapeDialog('圆角矩形');
  if (value === '文本框') run({ type: 'insertTextBox' });
  if (value === '目录') run({ type: 'insertToc' });
  if (value === '页码') dialog.value = 'number';
  if (value === '签名' || value === '绘图') inkTitle.value = value;
  if (value === '符号') openSymbolDialog();
  if (value === '分隔线') divider('实线');
  if (value === '水印') dialog.value = 'watermark';
  if (value === '空白页') blank('当前');
  if (value === '控件') run({ type: 'insertContentControl', subtype: 'plainText' });
  if (value === '书签') dialog.value = 'bookmark';
  if (value === '公式') openFormulaDialog();
  if (value === '脚注尾注') run({ type: 'insertNote', noteKind: 'footnote' });
  if (value === '提及') void mention();
  if (value === '表格') void table('自定义行列');
  if (value === '图片') openPicturePicker();
  if (value === '链接') void link();
  if (value === '日期') insertText(dateOptions.value[0]);
  if (value === '分页') run({ type: 'insertBreak', kind: 'page' });
}

function margin(label: string) {
  if (!margins[label]) {
    dialog.value = 'page';
    return;
  }
  const [t, b, l, r] = margins[label];
  run({ type: 'setPageSetup', marginTop: t, marginBottom: b, marginLeft: l, marginRight: r });
}

function paper(label: string) {
  if (!papers[label]) {
    dialog.value = 'page';
    return;
  }
  const [x, y] = papers[label];
  const horizontal = props.engine.getPageSetup()?.orientation === 'landscape';
  run({ type: 'setPageSetup', pageWidth: horizontal ? y : x, pageHeight: horizontal ? x : y });
}

async function layout(change: Parameters<typeof layoutChange>[1]) {
  try {
    await layoutChange(props.engine, change);
    emit('refresh');
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

function protectRegion(value: string) {
  const head = props.engine.getSelectionRange()?.head;
  if (!head) return ElMessage.info('请将光标放在要保护的正文段落中');
  void layout({ protectParagraph: props.engine.getParagraphText(head.blockId)?.text ?? '', unlock: value.startsWith('取消') });
}

async function protect() {
  const protection = props.state?.documentProtection;
  if (protection?.password) return ElMessage.info('请使用原软件解除密码保护');
  const text = protection?.enforced
    ? '解除当前文档的编辑限制？'
    : '限制后仅允许填写表单，保存后对打开此文件的成员生效。继续吗？';
  if (await ElMessageBox.confirm(text, '限制编辑', { customClass: 'word-prompt' }).catch(() => false)) {
    run({ type: 'toggleDocumentProtection' });
  }
}

function blank(action: string) {
  const e = props.engine;
  const head = e.getSelectionRange()?.head;
  if (!head) return ElMessage.info('请先放置光标');
  if (!run({ type: 'setSelection', range: { anchor: head, head } })) return;
  const separate = action !== '当前';
  const kind = separate ? 'section' : 'page';
  if (!run({ type: 'insertBreak', kind }) || !separate) return;
  const start = e.getSelectionRange()?.head;
  if (start && run({ type: 'insertBreak', kind }) && run({ type: 'setSelection', range: { anchor: start, head: start } })) {
    run({ type: 'setPageSetup', scope: 'section', orientation: action === '横向' ? 'landscape' : 'portrait' });
  }
}

function insertChinesePageXOfY() {
  const cmds: EditorCommand[] = [
    { type: 'insertText', text: '第 ' },
    { type: 'insertPageField', field: 'PAGE' },
    { type: 'insertText', text: ' 页 共 ' },
    { type: 'insertPageField', field: 'NUMPAGES' },
    { type: 'insertText', text: ' 页' }
  ];
  for (const cmd of cmds) {
    if (!run(cmd)) break;
  }
}

function furniture(action: string) {
  if (positions.includes(action)) {
    const position = action.startsWith('页眉') ? 'header' : 'footer';
    const align = action.endsWith('左侧') ? 'left' : action.endsWith('右侧') ? 'right' : 'center';
    if (run({ type: 'editHeaderFooter', position }) && run({ type: 'setAlignment', align })) {
      run({ type: 'insertPageField', field: 'PAGE' });
    }
  } else if (action === '页码设置') {
    dialog.value = 'number';
  } else if (action === '页眉页脚设置') {
    openHeaderSettings();
  } else if (action === '返回正文') {
    run({ type: 'exitHeaderFooter' });
  } else if (action === '预设经典横线页眉') {
    if (run({ type: 'editHeaderFooter', position: 'header' })) {
      insertText(`${props.name.replace(/\.docx$/i, '')}　|　${new Date().toLocaleDateString('sv-SE')}`);
      headerLine('细实线');
    }
  } else if (action === '预设居中页码页脚') {
    if (run({ type: 'editHeaderFooter', position: 'footer' })) {
      run({ type: 'setAlignment', align: 'center' });
      insertChinesePageXOfY();
    }
  } else if (action.startsWith('编辑')) {
    run({ type: 'editHeaderFooter', position: action === '编辑页眉' ? 'header' : 'footer' });
  } else if (run({ type: 'editHeaderFooter', position: action === '页眉页码' ? 'header' : 'footer' })) {
    if (action === '页码和总页数') insertChinesePageXOfY();
    else run({ type: 'insertPageField', field: action === '总页数' ? 'NUMPAGES' : 'PAGE' });
  }
}

function toggleCheckbox() {
  const editor = props.engine;
  const head = editor.getSelectionRange()?.head;
  if (!head) return ElMessage.info('请先将光标放到一个段落中');
  const row = editor.getParagraphText(head.blockId);
  if (!row) return;
  const first = row.text.charAt(0);
  if (first === '☐' || first === '☑') {
    run({ type: 'replaceMatch', match: { blockId: head.blockId, start: 0, length: 1, expectedText: first }, text: first === '☐' ? '☑' : '☐' });
  } else {
    const start = { blockId: head.blockId, offset: 0 };
    if (run({ type: 'setSelection', range: { anchor: start, head: start } })) insertText('☐ ');
  }
}

function insertText(text: string) {
  run({ type: 'insertText', text });
}

const tableItems = computed(() => [
  '自定义行列',
  ...(props.state?.table ? ['上方插入行', '下方插入行', '左侧插入列', '右侧插入列', '合并单元格', '删除当前行', '删除当前列'] : [])
]);

async function table(label: string) {
  if (label === '上方插入行' || label === '下方插入行') return run({ type: 'insertRow', where: label.startsWith('上') ? 'above' : 'below' });
  if (label === '左侧插入列' || label === '右侧插入列') return run({ type: 'insertColumn', where: label.startsWith('左') ? 'left' : 'right' });
  if (label === '合并单元格') return run({ type: 'mergeCells' });
  if (label === '删除当前行') return run({ type: 'deleteRow' });
  if (label === '删除当前列') return run({ type: 'deleteColumn' });
  const input = label === '自定义行列' ? await ask('插入表格', '行 × 列，最多 50 行、20 列', '3 × 3') : label;
  if (!input) return;
  const m = input.match(/^(\d+)\s*[xX×*,，]\s*(\d+)$/);
  if (!m || +m[1] < 1 || +m[1] > 50 || +m[2] < 1 || +m[2] > 20) return ElMessage.warning('请输入有效的行数和列数');
  run({ type: 'insertTable', rows: +m[1], cols: +m[2] });
}

async function imageFile() {
  const input = picture.value;
  const file = input?.files?.[0];
  if (!input || !file) return;
  input.value = '';
  try {
    await insertPicture(props.engine, file, savedSelection.value);
  } catch (e) {
    ElMessage.warning((e as Error).message);
  }
}

async function link() {
  const href = await ask('插入链接', '输入网页地址或 mailto 邮件地址', 'https://');
  if (!href) return;
  if (!URL.canParse(href) || !/^https?:\/\/|^mailto:/i.test(href)) return ElMessage.warning('请输入有效的链接地址');
  run({ type: 'insertHyperlink', href, ...(props.state?.selectionCollapsed ? { text: href } : {}) });
}

function review(action: string) {
  emit('review', action);
}

function settings(action: string) {
  if (action === '显示协作者颜色') return emit('view', 'colors');
  if (action === '比较文档') return comparison.value?.click();
  emit('review', action);
}

function extract() {
  if (!props.canDownload) return;
  const body = props.engine.getParagraphs().map(p => p.acceptedText).join('\n');
  saveBlob(new Blob([body], { type: 'text/plain;charset=utf-8' }), props.name.replace(/\.docx$/i, '') + '.txt');
}

defineExpose({ headerLine, openHeaderSettings });
</script>

<style scoped>
.word-tools {
  box-sizing: border-box;
  width: max-content;
  min-width: 0;
  height: 42px;
  display: flex;
  align-items: center;
  justify-content: flex-start;
  gap: 3px;
  padding: 0 6px;
  color: #202020;
  background: white;
  white-space: nowrap;
}
.word-tools.home {
  gap: 1px;
  padding: 0 3px;
}
.word-tools > i {
  width: 1px;
  height: 16px;
  background: #e1e1e1;
  flex: none;
  margin: 0 -2px;
}
.home > i {
  margin: 0;
}
.word-dialog-layer {
  position: fixed;
  inset: 0;
  z-index: 3350;
  pointer-events: none;
}
.word-dialog-layer :deep(> *) {
  pointer-events: auto;
}
.word-dialog-layer :deep(.docx-dialog-overlay) {
  z-index: 3350;
}
.paint {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 16px;
  height: 18px;
  position: relative;
}
.paint .office-glyph {
  display: block;
  width: 16px;
  height: 16px;
}
.paint:after {
  content: '';
  position: absolute;
  left: 0;
  bottom: -2px;
  width: 16px;
  height: 3px;
  background: var(--swatch);
  border: 1px solid #666;
  border-radius: 3px;
}
.bg-swatch-icon {
  position: relative;
  display: inline-flex;
  align-items: center;
}
.bg-swatch-icon:after {
  content: '';
  position: absolute;
  left: 1px;
  bottom: -2px;
  width: 14px;
  height: 3px;
  background: var(--bg-swatch);
  border: 1px solid #94a3b8;
  border-radius: 2px;
}
.mini-paper {
  display: inline-flex;
  box-sizing: border-box;
  flex: none;
  width: 26px;
  height: 34px;
  padding: 4px;
  border: 1px solid #a5abb5;
  border-radius: 2px;
  background: #fff;
  gap: 2px;
}
.mini-paper i {
  flex: 1;
  background: repeating-linear-gradient(#7895b8 0 1px, transparent 1px 4px);
}
.mini-paper.wide {
  width: 34px;
  height: 24px;
}
.mini-paper.numbered {
  width: 32px;
  padding: 2px 0;
  align-items: flex-end;
  justify-content: center;
  font-size: 10px;
  color: #2164d9;
  background: linear-gradient(white 70%, #e7f0ff 70%);
}
.mini-paper.top {
  align-items: flex-start;
  background: linear-gradient(#e7f0ff 30%, white 30%);
}
.mini-paper + span small {
  display: block;
  font-size: 12px;
  color: #757c88;
  margin-top: 4px;
}
.line-sample {
  width: 86px;
  color: #424954;
}
.swatch {
  display: inline-block;
  width: 15px;
  height: 15px;
  border: 1px solid #ccc;
  margin-right: 8px;
  border-radius: 3px;
}
.color-panel {
  display: grid;
  gap: 8px;
  padding: 4px;
  min-width: 210px;
}
.color-panel.wide-bg {
  min-width: 256px;
}
.color-panel.modal-panel {
  padding: 2px;
}
.panel-clear {
  height: 30px;
  padding: 0 10px;
  border: 1px solid #e2e8f0;
  border-radius: 5px;
  background: #f8fafc;
  color: #334155;
  font-size: 12.5px;
  text-align: left;
  cursor: pointer;
}
.panel-clear:hover {
  background: #eff6ff;
  border-color: #93c5fd;
  color: #154ec1;
}
.panel-label {
  font-size: 11.5px;
  color: #64748b;
  margin-top: 2px;
}
.bg-presets-grid {
  display: grid;
  grid-template-columns: repeat(2, 1fr);
  gap: 5px;
}
.bg-preset-btn {
  display: flex;
  align-items: center;
  height: 30px;
  padding: 0 8px;
  border: 1px solid #e2e8f0;
  border-radius: 5px;
  background: #fff;
  font-size: 12px;
  cursor: pointer;
}
.bg-preset-btn.active,
.bg-preset-btn:hover {
  border-color: #2064e3;
  background: #eff6ff;
}
.swatch-grid {
  display: grid;
  grid-template-columns: repeat(5, 1fr);
  gap: 5px;
}
.swatch-grid.wide {
  grid-template-columns: repeat(8, 1fr);
}
.color-chip {
  width: 22px;
  height: 22px;
  border-radius: 4px;
  border: 1px solid #cbd5e1;
  cursor: pointer;
}
.color-chip.active,
.color-chip:hover {
  outline: 2px solid #2064e3;
  outline-offset: 1px;
}
.custom-color-row {
  display: flex;
  align-items: center;
  gap: 6px;
  padding-top: 4px;
  border-top: 1px solid #e5e7eb;
  font-size: 12px;
}
.custom-color-row input[type='color'] {
  width: 28px;
  height: 24px;
  padding: 1px;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
}
.hex-input {
  width: 72px;
  height: 24px;
  padding: 0 6px;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  font: 12px ui-monospace, monospace;
}
.apply-mini {
  margin-left: auto;
  height: 24px;
  padding: 0 10px;
  border: 0;
  border-radius: 4px;
  background: #2064e3;
  color: #fff;
  font-size: 12px;
  cursor: pointer;
}
.symbol-tabs {
  display: flex;
  gap: 6px;
  flex-wrap: wrap;
  margin-bottom: 10px;
}
.sym-tab {
  padding: 4px 10px;
  border: 1px solid #e2e8f0;
  border-radius: 5px;
  background: #f8fafc;
  font-size: 12px;
  cursor: pointer;
}
.sym-tab.active {
  background: #eff6ff;
  border-color: #2064e3;
  color: #154ec1;
  font-weight: 600;
}
.symbols {
  display: grid;
  grid-template-columns: repeat(9, 1fr);
}
.symbols button {
  height: 36px;
  background: white;
  border: 0;
  font-size: 18px;
  cursor: pointer;
  border-radius: 4px;
}
.symbols button:hover {
  background: #eef4ff;
  color: #1761dd;
}
.styles-panel {
  display: grid;
  max-height: 55vh;
  overflow: auto;
}
.style-edit {
  display: grid;
  gap: 14px;
}
.hf-preset-row {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-wrap: wrap;
  font-size: 12.5px;
  color: #475569;
}
.dialog-actions {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
}
.style-edit label,
.checks,
.styles-panel > div {
  display: flex;
  align-items: center;
  gap: 10px;
}
.style-edit select,
.style-edit input[type='number'] {
  border-radius: 5px;
  border: 1px solid #ddd;
  height: 32px;
  padding: 0 6px;
  min-width: 0;
  flex: 1;
}
.style-edit .sample {
  padding: 14px;
  border: 1px solid #ddd;
  max-height: 110px;
  overflow: auto;
}
.styles-panel > div > span {
  flex: 1;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
}
.styles-panel button {
  padding: 10px;
  background: white;
  border: 0;
  border-bottom: 1px solid #eee;
  cursor: pointer;
  color: #1963cc;
}
.styles-panel button span {
  color: #222;
}
.styles-panel button:hover {
  background: #f4f6fb;
}
</style>

<style>
.el-overlay:has(.word-entry),
.word-dialog-layer {
  z-index: 3350 !important;
}
</style>
