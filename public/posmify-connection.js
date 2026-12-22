/* Add this script to the Vercel-served POSMIFY page, before </body>. */
(() => {
  if (!('serviceWorker' in navigator) || !window.isSecureContext) return;
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js', {scope:'/'}).catch(err => console.warn('POSMIFY SW:',err));
  });
  // Only informational; do not auto-submit forms or repeat payment/approval RPCs.
  const banner=document.createElement('div');
  banner.setAttribute('role','status');
  banner.style.cssText='display:none;position:fixed;bottom:12px;left:12px;right:12px;z-index:99999;background:#123b5d;color:#fff;border-radius:10px;padding:12px;text-align:center;font:14px system-ui';
  banner.textContent='Koneksi terputus. Data yang belum dikirim jangan di-submit ulang sebelum status diperiksa.';
  document.addEventListener('DOMContentLoaded',()=>document.body.appendChild(banner));
  const update=()=>{banner.style.display=navigator.onLine?'none':'block'};
  window.addEventListener('offline',update);
  window.addEventListener('online',update);
})();
