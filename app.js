const C=window.APP_CONFIG;
async function api(action,data={}){
  const r=await fetch(C.API_URL,{method:"POST",headers:{"Content-Type":"text/plain;charset=utf-8"},body:JSON.stringify({action,...data})});
  return r.json();
}
function esc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function show(el,msg,cls){el.innerHTML=`<div class="msg ${cls}">${msg}</div>`}
