// Usage ping (~/dev/usage, 2026-12-06). One beacon to /__used on the first
// real tap or key press of a page view. The usage report counts these instead
// of page loads, because on a public site scanners and headless crawlers load
// pages (and their scripts) exactly as a person does, but never touch them.
// /__used needs no handler: Cloudflare logs the request whatever answers it.
(() => {
  const once = () => {
    removeEventListener('pointerdown', once, true);
    removeEventListener('keydown', once, true);
    try { navigator.sendBeacon('/__used'); } catch { /* very old browser: uncounted */ }
  };
  addEventListener('pointerdown', once, true);
  addEventListener('keydown', once, true);
})();
