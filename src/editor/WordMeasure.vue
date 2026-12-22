<template>
  <label>
    {{label}}
    <input type="number" min="0" step="0.01" :aria-label="label" :value="value"
      @change="change" @keydown.enter.prevent="($event.target as HTMLInputElement).blur()"/>
    <select v-model="unit" :aria-label="label+'单位'">
      <option v-for="(_,name) in units" :key="name">{{name}}</option>
    </select>
  </label>
</template>
<script setup lang="ts">
import {computed,ref} from 'vue';
const props=defineProps<{label:string;twips:number}>();
const emit=defineEmits<{change:[number]}>();
const units={厘米:1440/2.54,毫米:1440/25.4,英寸:1440,磅:20};
const unit=ref<keyof typeof units>('厘米');
const value=computed(()=>Number((props.twips/units[unit.value]).toFixed(2)));
function change(event:Event){
 const input=event.target as HTMLInputElement;
 const n=input.valueAsNumber;
 input.value=String(value.value);
 if(Number.isFinite(n)&&n>=0)emit('change',Math.round(n*units[unit.value]));
}
</script>
<style scoped>
label{display:flex;align-items:center;gap:6px;white-space:nowrap;font-size:14px}
input{flex:1;min-width:0;width:85px;height:32px;box-sizing:border-box;border:1px solid #c8c8c8;border-radius:6px;padding:0 6px 0 12px;font:inherit;color:inherit}
input:focus{outline:1px solid #2367df}
select{font:inherit;color:inherit;background:transparent;border:0}
</style>
