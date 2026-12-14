(function () { var t = 'light', r = ''; try { t = localStorage.getItem('household-finances-theme') || 'light'; r = localStorage.getItem('household-finances-rail') || ''; } catch (e) {}
  if (t !== 'auto') document.documentElement.setAttribute('data-theme', t);
  if (r === 'open') document.documentElement.classList.add('rail-open'); })();
