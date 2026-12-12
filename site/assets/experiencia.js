(function () {
  // 3D hero glass carapace tilt + scroll parallax
  var hero = document.querySelector('.hero');
  var art = document.querySelector('.art');
  var reduced = window.matchMedia('(prefers-reduced-motion: reduce)');
  if (hero && art) {
    hero.addEventListener('pointermove', function (e) {
      if (reduced.matches || e.pointerType === 'touch') return;
      var r = hero.getBoundingClientRect();
      art.style.setProperty('--ax', (((e.clientX - r.left) / r.width - 0.5) * 12).toFixed(2) + 'deg');
      art.style.setProperty('--ay', ((0.5 - (e.clientY - r.top) / r.height) * 10).toFixed(2) + 'deg');
    }, { passive: true });
    hero.addEventListener('pointerleave', function () {
      art.style.removeProperty('--ax');
      art.style.removeProperty('--ay');
    });
    window.addEventListener('scroll', function () {
      if (!reduced.matches && window.scrollY < 900) {
        art.style.setProperty('--shift', Math.min(36, window.scrollY * 0.09).toFixed(1) + 'px');
      }
    }, { passive: true });
  }

  // Before / After office lens
  var desk = document.querySelector('#desk');
  var range = document.querySelector('#deskRange');
  if (desk && range) {
    var items = [
      ['monitor', 'Webmail', 'Outlook', 'E-mail'],
      ['cabinet', 'Pasta do servidor', 'SharePoint', 'Equipe'],
      ['drive', 'Arquivos locais', 'OneDrive', 'Pessoal']
    ];
    [['beforeScene', false], ['afterScene', true]].forEach(function (pair) {
      var scene = document.getElementById(pair[0]);
      var migrating = pair[1];
      if (!scene) return;
      scene.replaceChildren();
      items.forEach(function (entry) {
        var item = document.createElement('div');
        item.className = 'object';
        var stage = document.createElement('div');
        stage.className = 'objectStage';
        var model = document.createElement('div');
        model.className = 'model ' + entry[0];
        model.append(document.createElement('b'));
        stage.append(model);
        var meta = document.createElement('div');
        meta.className = 'objectMeta';
        var label = document.createElement('strong');
        label.textContent = migrating ? entry[2] : entry[1];
        var caption = document.createElement('small');
        caption.textContent = entry[3];
        meta.append(label, caption);
        item.append(stage, meta);
        scene.append(item);
      });
    });
    desk.setAttribute('aria-description', items.map(function (i) { return i[1] + ' passa para ' + i[2]; }).join('. '));
    var pct = document.querySelector('#deskPct');
    var reveal = function () {
      var pos = Number(range.value);
      desk.style.setProperty('--pos', pos + '%');
      if (pct) pct.textContent = pos + '% migrado';
      range.setAttribute('aria-valuetext', pos + ' por cento migrado para o Microsoft 365');
    };
    range.addEventListener('input', reveal);
    reveal();
  }

  // 3-question pre-quote -> review -> WhatsApp (single generate_lead conversion, no duplicate whatsapp_click)
  var quote = document.querySelector('#quote');
  var review = document.querySelector('#quoteReview');
  var message = document.querySelector('#quoteText');
  var send = document.querySelector('#quoteSend');
  var edit = document.querySelector('#quoteEdit');
  if (quote && review && message && send && edit) {
    var syncSendState = function () {
      send.disabled = !message.value.trim();
    };
    quote.addEventListener('submit', function (e) {
      e.preventDefault();
      var data = new FormData(quote);
      message.value = [
        'Olá, Casco Digital! Quero um orçamento para migrar para o Microsoft 365.',
        '• Origem do e-mail: ' + data.get('mail'),
        '• Caixas de e-mail: ' + data.get('boxes'),
        '• Arquivos: ' + data.get('files')
      ].join('\n');
      syncSendState();
      quote.hidden = true;
      review.hidden = false;
      message.focus();
    });
    message.addEventListener('input', syncSendState);
    send.addEventListener('click', function () {
      var txt = message.value.trim();
      if (!txt) return;
      if (window.cascoTrack) window.cascoTrack('generate_lead', { form_name: 'pre_orcamento' });
      window.open('https://wa.me/5551992413388?text=' + encodeURIComponent(txt), '_blank', 'noopener');
    });
    edit.addEventListener('click', function () {
      review.hidden = true;
      quote.hidden = false;
      quote.elements.mail.focus();
    });
  }

  // Copy buttons inline feedback
  var copyStatus = document.getElementById('copyMsg');
  document.querySelectorAll('button.copy[data-copy]').forEach(function (btn) {
    btn.addEventListener('click', async function () {
      var orig = btn.textContent;
      try {
        await navigator.clipboard.writeText(btn.dataset.copy);
        btn.textContent = 'Copiado ✓';
        if (copyStatus) copyStatus.textContent = btn.dataset.copy + ' copiado.';
      } catch (_) {
        if (copyStatus) copyStatus.textContent = btn.dataset.copy;
      }
      setTimeout(function () { btn.textContent = orig; }, 1600);
    });
  });
})();
