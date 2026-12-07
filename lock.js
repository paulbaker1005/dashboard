// Face ID lock: a privacy screen for each device. It hides the page until Face ID (or Windows Hello,
// a fingerprint, or the device PIN) is passed. It does not encrypt anything.
// It's on by default: a device without the lock shows a "Set up Face ID" screen first. Each device needs this
// once, because the passkey lives only in that device's keychain; nothing is sent to any server.
// Devices that can't do Face ID / Windows Hello at all are let through without a lock.
(() => {
  const KEY = 'household-finances-lock';          // the passkey's ID, saved on this device
  const OFF = 'household-finances-lock-off';      // set when the lock was turned off on purpose (needs Face ID)
  const SEEN = 'household-finances-unlocked';     // when the app was last open and unlocked (this session only)
  const GRACE = 2 * 60 * 1000;                    // ask again after 2 minutes away
  const root = document.documentElement;
  const APPLE = /iPhone|iPad|iPod|Macintosh/.test(navigator.userAgent);
  const NAME = APPLE ? 'Face ID' : /Windows/.test(navigator.userAgent) ? 'Windows Hello' : 'your screen lock';  // what the device asks for
  const LOCK = APPLE ? 'Face ID lock' : 'device lock';                                                          // what the footer link calls it
  const get = k => { try { return localStorage.getItem(k); } catch { return null; } };
  const rand = () => crypto.getRandomValues(new Uint8Array(32));
  const id = get(KEY);
  const supported = !!(window.PublicKeyCredential && navigator.credentials && window.crypto && crypto.getRandomValues);
  const wantSetup = supported && !id && !get(OFF);

  const css = document.createElement('style');
  css.textContent = '.hf-locked body>:not(#hf-lock){visibility:hidden!important}' +
    '#hf-lock{position:fixed;inset:0;z-index:9999;display:flex;flex-direction:column;gap:18px;' +
    'align-items:center;justify-content:center;background:var(--bg,#fff);color:var(--fg,#111);padding:24px;text-align:center}' +
    '#hf-lock p{margin:0;font-size:13px;opacity:.75;min-height:1em;max-width:340px}';
  document.head.append(css);

  const screen = document.createElement('div');
  screen.id = 'hf-lock';
  screen.innerHTML = wantSetup
    ? '<h2>Protect Household Finances with ' + NAME + '</h2>' +
      '<p>Each phone or computer needs this once. After that, the dashboard asks for ' + NAME + ' when you open it.</p>' +
      '<button type="button" class="btn primary">Use my existing passkey</button>' +
      '<button type="button" class="btn">Create a new passkey</button><p role="status"></p>' +
      '<p>Made one before on this device, or in your iCloud Keychain? Use it. Otherwise create one.</p>'
    : '<h2>Household Finances is locked</h2>' +
      '<button type="button" class="btn primary">Unlock</button><p role="status"></p>' +
      '<button type="button" class="link-btn">Can’t unlock? Sign out</button>';
  const [mainBtn, resetBtn] = screen.querySelectorAll('button');   // on the setup screen, resetBtn is "Create a new passkey"
  const msg = screen.querySelector('p[role=status]');

  const lock = () => { root.classList.add('hf-locked'); msg.textContent = ''; if (!screen.isConnected) document.body.append(screen); };
  const unlock = () => { root.classList.remove('hf-locked'); screen.remove(); sessionStorage.setItem(SEEN, Date.now()); };
  const recent = () => Date.now() - Number(sessionStorage.getItem(SEEN) || 0) < GRACE;

  // Ask the device to confirm it's you, with any passkey it has for this dashboard. (Not one particular passkey:
  // iCloud Keychain syncs them between devices and a newer one can replace an older one.)
  const verify = () => navigator.credentials.get({ publicKey: { challenge: rand(), userVerification: 'required', timeout: 60000 } });

  async function turnOn() {
    try {
      const cred = await navigator.credentials.create({ publicKey: {
        challenge: rand(), rp: { name: 'Household Finances' },
        // the same user ID every time, so making a new passkey replaces the old one instead of piling up copies
        user: { id: new TextEncoder().encode('household-finances-lock'), name: 'Household Finances lock', displayName: 'Household Finances lock' },
        pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
        authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'preferred' },
        timeout: 60000
      } });
      saveAndReload(cred);
    } catch (e) {
      if (screen.isConnected) msg.textContent = NAME[0].toUpperCase() + NAME.slice(1) + ' wasn’t set up. Tap the button to try again.';
      else alert('The ' + LOCK + ' was not turned on. ' + (e && e.message ? e.message : ''));
    }
  }

  function saveAndReload(cred) {
    localStorage.setItem(KEY, btoa(String.fromCharCode(...new Uint8Array(cred.rawId))));
    localStorage.removeItem(OFF);
    sessionStorage.setItem(SEEN, Date.now());
    location.reload();
  }

  // Reuse a passkey made earlier for this dashboard (for example before signing out): the device lists
  // the ones it has for this site, Face ID confirms, and the page remembers which one it was
  async function useExisting() {
    try {
      saveAndReload(await verify());
    } catch { msg.textContent = 'No passkey was used. Try again, or tap Create a new passkey.'; }
  }

  // Turning it off needs Face ID too, so someone holding your unlocked phone can't just switch it off
  async function turnOff() {
    try { await verify(); } catch { alert('The ' + LOCK + ' is still on, because it wasn’t confirmed that it’s you.'); return; }
    localStorage.removeItem(KEY); localStorage.setItem(OFF, '1'); sessionStorage.removeItem(SEEN); location.reload();
  }

  if (wantSetup) {
    mainBtn.onclick = useExisting;
    resetBtn.onclick = turnOn;
    lock();
    // a device with no Face ID / Windows Hello / fingerprint can't have the lock: let it through
    if (PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable) {
      PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable().then(ok => { if (!ok) unlock(); }, () => unlock());
    }
  } else {
    mainBtn.onclick = async () => {
      try { await verify(); unlock(); }
      catch { msg.textContent = 'Not unlocked. Tap Unlock to try again.'; }
    };
    // Signing out wipes the figures saved on this device, so it is safe to remove the lock at the same time.
    // You then need your Microsoft password to get back in (and you'll be asked to set up the lock again).
    if (resetBtn) resetBtn.onclick = () => {
      try { localStorage.removeItem(KEY); } catch {}
      const so = document.getElementById('signout-btn');
      if (so && !so.hidden) so.click(); else location.reload();
    };
    if (id && !recent()) lock();
  }

  document.addEventListener('visibilitychange', () => {
    if (!get(KEY)) return;
    if (document.hidden) {
      if (!root.classList.contains('hf-locked')) sessionStorage.setItem(SEEN, Date.now());
      lock();                                      // hides the figures in the app switcher
    } else if (recent()) unlock();
  });

  // "Turn on / off Face ID lock" link at the bottom of the page
  document.addEventListener('DOMContentLoaded', () => {
    if (!supported) return;
    const foot = document.querySelector('footer'); if (!foot) return;
    const sep = document.createElement('span'); sep.setAttribute('aria-hidden', 'true'); sep.textContent = '·';
    const link = document.createElement('button');
    link.type = 'button'; link.className = 'link-btn';
    link.textContent = (id ? 'Turn off ' : 'Turn on ') + LOCK;
    link.onclick = id ? turnOff : turnOn;
    foot.append(sep, link);
  });
})();
