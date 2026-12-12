function detectMailProvider(host) {
  const h = (host || '').toLowerCase();
  if (/(?:^|\.)mail\.protection\.outlook\.com$/.test(h)) return 'Microsoft 365';
  if (/(?:^|\.)(?:aspmx\.l\.google\.com|smtp\.google\.com|aspmx\d*\.googlemail\.com)$/.test(h)) return 'Google Workspace';
  if (/locaweb\.com\.br$/.test(h)) return 'Locaweb';
  if (/kinghost\.net$/.test(h)) return 'KingHost';
  if (/hostgator\.com(?:\.br)?$|websitewelcome\.com$/.test(h)) return 'HostGator';
  if (/titan\.email$|hostinger\./.test(h)) return 'Hostinger / Titan';
  if (/umbler\.com$/.test(h)) return 'Umbler';
  if (/zoho\.com$/.test(h)) return 'Zoho Mail';
  return host;
}

function renderMailMap(node, data) {
  const { name, mxValues, spfInfo, dmarcInfo, score, verdict, level, impact } = data;
  const rawHosts = mxValues
    .map(line => line.trim().split(/\s+/).pop().replace(/\.$/, ''))
    .filter(Boolean);
  const providers = [...new Set(rawHosts.map(detectMailProvider))];
  const isNullMx = mxValues.includes('0 .');

  const spfPolicies = spfInfo.count === 1 && spfInfo.value
    ? spfInfo.value.split(/\s+/).slice(1).filter(t => /^\+?(?:include:|ip[46]:|a(?:$|[:/])|mx(?:$|[:/]))/i.test(t))
    : [];
  const spfLabel = spfInfo.count > 1
    ? 'Políticas conflitantes'
    : (spfPolicies.map(x => x.replace(/^\+?(?:include:|ip[46]:)/i, '')).join(' · ') || (spfInfo.value ? 'Política personalizada' : 'Sem SPF publicado'));

  const dmarcFlowLabel = dmarcInfo.count > 1
    ? 'Políticas conflitantes'
    : ({ reject: 'Bloquear fraudes (reject)', quarantine: 'Enviar a quarentena', none: 'Apenas monitorar (none)' }[dmarcInfo.mode] || 'Sem proteção DMARC');

  const nodes = [
    [
      'Entrada · MX',
      providers.join(' · ') || (isNullMx ? 'Domínio não recebe e-mail' : 'Sem servidor MX publicado'),
      'Onde os e-mails da empresa chegam hoje.'
    ],
    [
      'Envio autorizado · SPF',
      spfLabel,
      'Servidores autorizados a enviar em nome do domínio.'
    ],
    [
      'Escudo anti-fraude · DMARC',
      dmarcFlowLabel,
      'O que Gmail, Outlook e clientes fazem com e-mail falso.'
    ]
  ];

  node.replaceChildren();

  // Score + Verdict top bar
  const top = document.createElement('div');
  top.className = 'scoreHead';
  const left = document.createElement('div');
  const eye = document.createElement('span');
  eye.className = 'eyebrow';
  eye.textContent = 'Raio-X · ' + name;
  const title = document.createElement('h3');
  title.textContent = verdict;
  left.append(eye, title);

  const right = document.createElement('div');
  right.className = 'scorePill ' + level;
  const num = document.createElement('strong');
  num.textContent = score + '/100';
  const sub = document.createElement('small');
  sub.textContent = 'Proteção';
  right.append(num, sub);
  top.append(left, right);

  const barWrap = document.createElement('div');
  barWrap.className = 'scoreTrack';
  const bar = document.createElement('div');
  bar.className = 'scoreFill ' + level;
  bar.style.width = score + '%';
  barWrap.append(bar);

  const flow = document.createElement('div');
  flow.className = 'mapFlow';
  for (const values of nodes) {
    const box = document.createElement('div');
    ['small', 'strong', 'p'].forEach((tag, i) => {
      const el = document.createElement(tag);
      el.textContent = values[i];
      box.append(el);
    });
    flow.append(box);
  }

  const imp = document.createElement('div');
  imp.className = 'impactNote ' + level;
  imp.textContent = impact;

  node.append(top, barWrap, flow, imp);
  node.hidden = false;
  return { providers, isM365: providers.length === 1 && providers[0] === 'Microsoft 365' };
}
