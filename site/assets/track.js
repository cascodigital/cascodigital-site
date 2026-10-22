// Analytics: pushes events to the dataLayer. GTM reads them from there and forwards them to GA4 and Google Ads.
// Events:
//   whatsapp_click  -> any wa.me link (cta_location = the link's data-cta or the page area)
//   generate_lead   -> contact form submission (form_name)
//   agent_download  -> click on the remote-support agent download (existing customer, NOT a conversion)
//   tool_used       -> use of the diagnostics page tools (tool_name)
//   contact_click   -> mailto link and Contact copy buttons (contact_type: email_link, email_copy,
//                      whatsapp_copy, endereco_copy). NOT an Ads conversion
// Parameter values ('rodape', 'outro', 'endereco_copy', ...) are reported to GA4 as-is; do not rename.
window.dataLayer = window.dataLayer || [];
window.cascoTrack = function (event, params) {
  window.dataLayer.push(Object.assign({ event: event }, params || {}));
};

document.addEventListener('click', function (e) {
  var b = e.target.closest && e.target.closest('button.copy[data-copy]');
  if (b) {
    var v = b.dataset.copy;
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
    window.cascoTrack('whatsapp_click', { cta_location: where });
  } else if (href.indexOf('mailto:') === 0) {
    window.cascoTrack('contact_click', { contact_type: 'email_link' });
  } else if (/\.exe($|\?)/.test(href)) {
    window.cascoTrack('agent_download', { cta_location: where });
  }
}, true);
