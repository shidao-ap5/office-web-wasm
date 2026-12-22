<template>
  <svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true" style="stroke-width:1.6">
    <path :d="paths[kind][0]"/>
    <path v-if="paths[kind][1]" :d="paths[kind][1]" :stroke="accent || '#246bfa'"/>
  </svg>
</template>
<script setup lang="ts">
const file='M3 17V3q0-1 1-1h7l5 5v10q0 1-1 1H4q-1 0-1-1ZM11 2v5h5';
const sheet='M3 2h14v16H3Z';
const paths={
 blank:[file],
 page:['M2 2v5h16V2M2 18v-5h16v5','M2 10h16'],
 number:[file,'M7 13h6m-6 3h6m-3.8-5-.7 7m3.7-7-.7 7'],
 header:[sheet,'M5.5 4.5h9v2h-9zM5.5 13.5h9v2h-9z'],
 margin:[sheet,'M3 6h14M3 14h14M7 2v16M13 2v16'],
 orient:['M5 14H2V2h9v5','M6 8h12v10H6zM14 2q3 0 3 3m-2-1 2 2 2-2'],
 size:['M7 6h6l5 5v7H7zM13 6v5h5','M7 2h10M7 1v2m10-2v2M3 6v12M2 6h2M2 18h2'],
 columns:['M2 3h5M2 8h5M2 13h5M2 18h5M13 3h5M13 8h5M13 13h5M13 18h5','M10 2v16'],
 bg:[sheet,'M6 9l5-5M6 15l8-8M11 16l3-3'],
 border:[sheet,'M5 5h10v10H5z'],
 list:['M7 4h11M7 10h11M7 16h11','M2 4h2M2 10h2M2 16h2'],
 picture:['M10 18H3q-1 0-1-1V3q0-1 1-1h14q1 0 1 1v10M6 5a1.5 1.5 0 1 0 0 3 1.5 1.5 0 1 0 0-3','M6 18l7-8 5 6v2Z'],
 shape:['M2 2h11v11H2z','M15 16a5.5 5.5 0 1 0-6 0H7v2h11v-2z'],
 textbox:['M5 2h10M5 18h10M2 5v10M18 5v10M6 14l4-9 4 9m-6-3h4','M2 2h.6M2 18h.6M17.5 2h.6M17.5 18h.6'],
 flow:['M2 5l5-3 5 3-5 3zM2 10v5h5M14 5h3v4M10 12h8v6h-8z'],
 mind:['M2 8h5v5H2zM13 2h5v5h-5zM13 13h5v5h-5zM7 10h3V5h3m-3 5v5h3'],
 formula:['M2 14l2 3L8 3h10M10 10l6 6m0-6-6 6'],
 edit:['M6 18H3V2h8l5 5v2M11 2v5h5','M8 18v-3l7-7 3 3-7 7zm5-8 3 3'],
 lock:['M6 18H3V2h8l5 5v2M11 2v5h5','M9 13h9v5H9zM11 13v-2a2.5 2.5 0 0 1 5 0v2'],
 protect:['M2 6V2h4m3 0h3m3 0h3v4M2 9v3m0 3v3h4m3 0h1','M14 9l4 1v4q0 2-4 4-4-2-4-4v-4z'],
 continuous:['M3 2v16m14-16v16M3 10h14M9 3l1 2 1-2zM9 17l1-2 1 2z'],
 pages:['M2 2h4l2 2v14H2zM12 2h4l2 2v14h-6zM4.5 8h1m-1 4h1m9-4h1m-1 4h1'],
 ruler:['M1 7h18v8H1zM5 7v4M10 7v3M15 7v4M2 3h16'],
 spacing:['M10 4h8M10 10h8M10 16h8','M4 3v14m-2-2 2 2 2-2M2 5l2-2 2 2'],
 grow:['M1 17 7 3l6 14M4 12h6','M13 5h6m-3-3v6'],
 shrink:['M1 17 7 3l6 14M4 12h6','M13 5h6'],
 previous:['M3 14h14L10 6z'],next:['M3 6h14l-7 8z'],
 justify:['M2 3v14M18 3v14M6 11h8M6 16h8','M8 3 6 5l2 2m4-4 2 2-2 2']
};
defineProps<{kind:keyof typeof paths;accent?:string}>();
</script>
