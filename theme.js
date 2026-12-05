(function () { var t = 'light'; try { t = localStorage.getItem('household-finances-theme') || 'light'; } catch (e) {}
  if (t !== 'auto') document.documentElement.setAttribute('data-theme', t); })();
