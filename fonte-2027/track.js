// Analytics: pushes events to dataLayer. GTM forwards them to GA4 and Google Ads.
window.dataLayer = window.dataLayer || [];
window.cascoTrack = function (event, params) {
  window.dataLayer.push(Object.assign({ event: event }, params || {}));
};

document.addEventListener('click', function (e) {
  var b = e.target.closest && e.target.closest('button.copy[data-copy]');
  if (b) {
    var v = b.dataset.copy || '';
    window.cascoTrack('contact_click', {
      contact_type: v.indexOf('@') !== -1 ? 'email_copy' : (v.charAt(0) === '+' ? 'whatsapp_copy' : 'endereco_copy')
    });
    return;
  }
  var a = e.target.closest && e.target.closest('a[href]');
  if (!a) return;
  var href = a.getAttribute('href') || '';
  var where = a.dataset.cta ||
    (a.closest('footer') ? 'rodape' : (a.closest('section[id]') || {}).id || 'outro');
  if (href.indexOf('wa.me/') !== -1) {
    var payload = { cta_location: where };
    if (a.dataset.srv) payload.servico = a.dataset.srv;
    window.cascoTrack('whatsapp_click', payload);
  } else if (href.indexOf('mailto:') === 0) {
    window.cascoTrack('contact_click', { contact_type: 'email_link' });
  } else if (/\.exe($|\?)/.test(href)) {
    window.cascoTrack('agent_download', { cta_location: where });
  }
}, true);

// Delegated warm-glass cursor highlight on all .plate and details cards (static & dynamic)
document.addEventListener('pointermove', function (e) {
  if (e.pointerType === 'touch') return;
  var card = e.target.closest && e.target.closest('.plate, details');
  if (!card) return;
  var r = card.getBoundingClientRect();
  if (r.width > 0) {
    card.style.setProperty('--x', ((e.clientX - r.left) / r.width * 100).toFixed(1) + '%');
  }
}, { passive: true });
