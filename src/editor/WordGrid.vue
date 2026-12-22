<template>
  <div class="table-picker" @mouseleave="cell=0">
    <div>{{cell ? rows+' 行 × '+cols+' 列' : '插入表格'}}</div>
    <div class="cells">
      <button v-for="i in 100" :key="i" type="button" :aria-label="label(i)"
        :class="{lit:i<=rows*10 && (i-1)%10<cols}" @mouseenter="cell=i" @focus="cell=i"
        @click="emit('pick',label(i))"/>
    </div>
  </div>
</template>
<script setup lang="ts">
import {computed,ref} from 'vue';
const emit=defineEmits<{pick:[value:string]}>();
const cell=ref(0);
const rows=computed(()=>Math.ceil(cell.value/10));
const cols=computed(()=>(cell.value-1)%10+1);
const label=(i:number)=>Math.ceil(i/10)+' × '+((i-1)%10+1);
</script>
<style scoped>
.table-picker {padding:4px 5px 12px;color:#444;font:13px/1.6 system-ui;border-bottom:1px solid #eee}
.cells {display:grid;grid-template-columns:repeat(10,18px);gap:4px;margin-top:8px}
.cells button {width:18px;height:18px;padding:0;border:1px solid #c8cbd1;background:#fff;border-radius:3px;cursor:pointer}
.cells .lit {background:#edf4ff;border-color:#3376f3}
</style>
