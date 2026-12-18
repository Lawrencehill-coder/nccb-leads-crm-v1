// NCCB Affiliate Referral Portal: public settings only. No PINs, keys or client data belong here.
// AFFILIATE_API_URL is the /exec URL of the "NCCB Affiliate Portal" Apps Script web app.
window.NCCB_AFFILIATE = {
  AFFILIATE_API_URL: 'https://script.google.com/macros/s/AKfycbxr_ONBx5BPypPnQtu7ZLgvqxjXdOUwv7_YtCSIv7Kt0d-5e7C2Vr7K3jkfQKD4ijhSrw/exec',
  ORG_PHONE: '(214) 710-1234'
};

// Shared call helper. text/plain avoids a CORS preflight that Apps Script cannot answer.
window.nccbAffApi = function (payload) {
  var url = window.NCCB_AFFILIATE.AFFILIATE_API_URL;
  if (!url) return Promise.resolve({ ok: false, error: 'The referral service is not connected yet. Please contact NCCB at ' + window.NCCB_AFFILIATE.ORG_PHONE + '.' });
  return fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(payload) })
    .then(function (r) { return r.json(); })
    .catch(function () { return { ok: false, error: 'We could not reach the referral service. Please check your connection and try again.' }; });
};
