// Face ID lock: a privacy screen for this device only. It hides the page until Face ID (or Windows Hello,
// a fingerprint, or the device PIN) is passed. It does not encrypt anything, and each device is set up on its own.
// It uses a passkey that only lives in this device's keychain; nothing is sent to any server.
(() => {
  const KEY = 'household-finances-lock';          // the passkey's ID, saved on this device
  const SEEN = 'household-finances-unlocked';     // when the app was last open and unlocked (this session only)
  const GRACE = 2 * 60 * 1000;                    // ask again after 2 minutes away
  const root = document.documentElement;
  const NAME = /iPhone|iPad|iPod|Macintosh/.test(navigator.userAgent) ? 'Face ID lock' : 'device lock';
  const lockId = () => { try { return localStorage.getItem(KEY); } catch { return null; } };
  const rand = () => crypto.getRandomValues(new Uint8Array(32));
  const id = lockId();

  const css = document.createElement('style');
  css.textContent = '.hf-locked body>:not(#hf-lock){visibility:hidden!important}' +
    '#hf-lock{position:fixed;inset:0;z-index:9999;display:flex;flex-direction:column;gap:18px;' +
    'align-items:center;justify-content:center;background:var(--bg,#fff);color:var(--fg,#111);padding:24px;text-align:center}' +
    '#hf-lock p{margin:0;font-size:13px;opacity:.75;min-height:1em}';
  document.head.append(css);

  const screen = document.createElement('div');
  screen.id = 'hf-lock';
  screen.innerHTML = '<h2>Household Finances is locked</h2>' +
    '<button type="button" class="btn primary">Unlock</button><p role="status"></p>' +
    '<button type="button" class="link-btn">Can’t unlock? Sign out</button>';
  const [unlockBtn, resetBtn] = screen.querySelectorAll('button');
  const msg = screen.querySelector('p');

  const lock = () => { root.classList.add('hf-locked'); msg.textContent = ''; if (!screen.isConnected) document.body.append(screen); };
  const unlock = () => { root.classList.remove('hf-locked'); screen.remove(); sessionStorage.setItem(SEEN, Date.now()); };
  const recent = () => Date.now() - Number(sessionStorage.getItem(SEEN) || 0) < GRACE;

  // Ask the device to confirm it's you, with the passkey saved when the lock was turned on
  const verify = () => navigator.credentials.get({ publicKey: {
    challenge: rand(), userVerification: 'required', timeout: 60000,
    allowCredentials: [{ type: 'public-key', id: Uint8Array.from(atob(lockId()), c => c.charCodeAt(0)) }]
  } });

  unlockBtn.onclick = async () => {
    try { await verify(); unlock(); }
    catch { msg.textContent = 'Not unlocked. Tap Unlock to try again.'; }
  };

  // Signing out wipes the figures saved on this device, so it is safe to remove the lock at the same time.
  // You then need your Microsoft password to get back in.
  resetBtn.onclick = () => {
    try { localStorage.removeItem(KEY); } catch {}
    const so = document.getElementById('signout-btn');
    if (so && !so.hidden) so.click(); else location.reload();
  };

  async function turnOn() {
    try {
      const cred = await navigator.credentials.create({ publicKey: {
        challenge: rand(), rp: { name: 'Household Finances' },
        user: { id: rand(), name: 'Household Finances lock', displayName: 'Household Finances lock' },
        pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
        authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'preferred' },
        timeout: 60000
      } });
      localStorage.setItem(KEY, btoa(String.fromCharCode(...new Uint8Array(cred.rawId))));
      sessionStorage.setItem(SEEN, Date.now());
      location.reload();
    } catch (e) { alert('The ' + NAME + ' was not turned on. ' + (e && e.message ? e.message : '')); }
  }

  // Turning it off needs Face ID too, so someone holding your unlocked phone can't just switch it off
  async function turnOff() {
    try { await verify(); } catch { alert('The ' + NAME + ' is still on, because it wasn’t confirmed that it’s you.'); return; }
    localStorage.removeItem(KEY); sessionStorage.removeItem(SEEN); location.reload();
  }

  if (id && !recent()) lock();

  document.addEventListener('visibilitychange', () => {
    if (!lockId()) return;
    if (document.hidden) {
      if (!root.classList.contains('hf-locked')) sessionStorage.setItem(SEEN, Date.now());
      lock();                                      // hides the figures in the app switcher
    } else if (recent()) unlock();
  });

  // "Turn on / off Face ID lock" link at the bottom of the page
  document.addEventListener('DOMContentLoaded', () => {
    if (!window.PublicKeyCredential) return;
    const foot = document.querySelector('footer'); if (!foot) return;
    const sep = document.createElement('span'); sep.setAttribute('aria-hidden', 'true'); sep.textContent = '·';
    const link = document.createElement('button');
    link.type = 'button'; link.className = 'link-btn';
    link.textContent = id ? 'Turn off ' + NAME : 'Turn on ' + NAME;
    link.onclick = id ? turnOff : turnOn;
    foot.append(sep, link);
  });
})();
