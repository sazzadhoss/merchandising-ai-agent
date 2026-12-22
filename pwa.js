// Merchandising AI Agent PWA: service worker + Android install prompt
(function(){
  if("serviceWorker" in navigator){
    window.addEventListener("load",function(){
      navigator.serviceWorker.register("service-worker.js").catch(function(){});
    });
  }
  var deferred=null;
  var btn=document.createElement("button");
  btn.id="pwa-install"; btn.type="button"; btn.textContent="📲 Install App";
  btn.setAttribute("aria-label","Install Merchandising AI Agent app");
  btn.style.cssText="display:none;position:fixed;right:16px;bottom:16px;z-index:9999;background:#f97316;color:#fff;border:0;border-radius:999px;padding:14px 20px;font:700 16px system-ui,sans-serif;box-shadow:0 8px 24px rgba(0,0,0,.45);cursor:pointer;min-height:52px";
  document.addEventListener("DOMContentLoaded",function(){document.body.appendChild(btn);});
  window.addEventListener("beforeinstallprompt",function(e){
    e.preventDefault(); deferred=e; btn.style.display="block";
  });
  btn.addEventListener("click",function(){
    if(!deferred)return;
    deferred.prompt();
    deferred.userChoice.then(function(){deferred=null;btn.style.display="none";});
  });
  window.addEventListener("appinstalled",function(){deferred=null;btn.style.display="none";});
})();
