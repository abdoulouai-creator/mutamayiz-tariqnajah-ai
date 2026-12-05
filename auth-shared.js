// Shared Auth Helper: tries Netlify Function first, falls back to local check when offline / file://
window.TNAuthShared = {
  hash(str) {
    let h1 = 0x811c9dc5, h2 = 0x9e3779b9;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 ^= ch; h1 = Math.imul(h1, 0x01000193);
      h2 ^= ch + i; h2 = Math.imul(h2, 0x85ebca6b);
    }
    return (h1 >>> 0).toString(16).padStart(8, '0') + (h2 >>> 0).toString(16).padStart(8, '0');
  },
  async verifyRemote(code, appScope) {
    if (window.location.protocol === 'file:') return null;
    try {
      const resp = await fetch('/.netlify/functions/verify-access', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ code, appScope })
      });
      if (!resp.ok) return null;
      return await resp.json();
    } catch (_) {
      return null;
    }
  }
};
