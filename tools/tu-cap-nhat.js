/* Tự cập nhật: trang tự kiểm tra bản mới trên GitHub (mỗi 30 giây và mỗi khi quay lại tab).
   Có bản mới thì nạp lại ngay khi bạn không đang gõ/thao tác; trang đang chạy việc (window.__ban=true) thì chờ chạy xong. */
(function(){
  if(!/^https?:/.test(location.protocol))return;
  var urls=[location.pathname];
  document.querySelectorAll('script[src],link[rel=stylesheet][href]').forEach(function(e){var u=new URL(e.src||e.href,location.href);if(u.origin===location.origin)urls.push(u.pathname+u.search)});
  ['worker.js'].forEach(function(w){if(document.documentElement.innerHTML.indexOf("'"+w+"'")>=0||document.documentElement.innerHTML.indexOf('"'+w+'"')>=0)urls.push(new URL(w,location.href).pathname)});
  var goc=null,cho=false,lanCuoi=Date.now();
  ['keydown','pointerdown','input'].forEach(function(t){addEventListener(t,function(){lanCuoi=Date.now()},true)});
  function bam(s){var h=0;for(var i=0;i<s.length;i++)h=(h*31+s.charCodeAt(i))|0;return h}
  function doc(){return Promise.all(urls.map(function(u){return fetch(u,{cache:'reload'}).then(function(r){return r.ok?r.text():''}).catch(function(){return ''})})).then(function(a){return a.map(bam).join(',')})}
  function bao(t){var d=document.getElementById('tuCapNhat');if(!d){d=document.createElement('div');d.id='tuCapNhat';d.style.cssText='position:fixed;right:16px;bottom:16px;z-index:99999;background:#1d6f42;color:#fff;padding:10px 14px;border-radius:10px;font:600 13px system-ui;box-shadow:0 6px 20px #0006;cursor:pointer';d.onclick=function(){location.reload()};document.body.appendChild(d)}d.textContent=t}
  function thu(){
    var b=false;try{b=window.__ban||(window.__banFn&&window.__banFn())}catch(_){}
    if(b){setTimeout(thu,3000);return}
    if(Date.now()-lanCuoi<8000){setTimeout(thu,3000);return}
    location.reload();
  }
  function kiem(){doc().then(function(h){if(goc===null){goc=h;return}if(h!==goc&&!cho){cho=true;bao('⟳ Có bản mới — đang cập nhật… (bấm để cập nhật ngay)');setTimeout(thu,1500)}})}
  kiem();setInterval(kiem,30000);
  document.addEventListener('visibilitychange',function(){if(!document.hidden)kiem()});
})();
