/**
 * Jembatan HTML (GitHub Pages) -> API Apps Script.
 * Meniru google.script.run, jadi kode di HTML tidak perlu diubah.
 */
(function () {
  // Ganti dengan URL Web App Apps Script kamu (yang berakhiran /exec).
  const API_URL = 'https://script.google.com/macros/s/AKfycbw73R_F9vGrCCBMN9qsePuoNr525HNTAS4pYXyicHh28_RFDM4eJi6rkuL0wZ7n4KOq/exec';

  async function request(action, args) {
    let result;
    try {
      // Tanpa header Content-Type supaya tidak kena preflight CORS.
      const response = await fetch(API_URL, {
        method: 'POST',
        body: JSON.stringify({ action: action, args: args })
      });
      result = await response.json();
    } catch (e) {
      throw new Error('Server tidak bisa dihubungi. Cek API_URL, deployment, dan koneksi internet.');
    }
    if (!result.ok) throw new Error(result.error);
    return result.data;
  }

  function runner(onSuccess, onFailure) {
    return new Proxy({}, {
      get: function (_, name) {
        if (name === 'withSuccessHandler') return fn => runner(fn, onFailure);
        if (name === 'withFailureHandler') return fn => runner(onSuccess, fn);
        return (...args) => { request(name, args).then(onSuccess, onFailure); };
      }
    });
  }

  window.google = window.google || {};
  window.google.script = { run: runner(() => {}, err => console.error(err)) };
})();
