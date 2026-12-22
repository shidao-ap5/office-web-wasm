export function memberColor(name: string) {
  const palette = ['#3472ce','#c0602a','#188466','#9660b8','#c24e76','#007f9b'];
  const code = Array.from(name).reduce((sum,char)=>(sum*31+char.charCodeAt(0))>>>0,0);
  return palette[code % palette.length];
}
