function benchmarkCPU() {
    return new Promise(resolve => {
        setTimeout(() => {
            const start = performance.now();
            let count = 0;
            for (let n = 2; n < 50000; n++) {
                let prime = true;
                for (let i = 2; i * i <= n; i++) {
                    if (n % i === 0) { prime = false; break; }
                }
                if (prime) count++;
            }
            const ms = Math.round(performance.now() - start);
            resolve({ ms, primes: count });
        }, 10);
    });
}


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

const byId = id => document.getElementById(id);

for (const id of ['guardian', 'pc']) {
  byId(id).onclick = () => {
    for (const [button, panel] of [['guardian', 'g'], ['pc', 'p']]) {
      byId(button).setAttribute('aria-pressed', String(button === id));
      byId(panel).hidden = button !== id;
    }
    const advice = byId('advice');
    if (advice) advice.dataset.cta = 'diagnostico_' + id;
  };
}

function detailCard(parent, title, badgeText, badgeKind, value, note) {
  const item = document.createElement('article');
  item.className = 'plate detailPlate';

  const head = document.createElement('div');
  head.className = 'cardHead';
  const h3 = document.createElement('h3');
  h3.textContent = title;
  const badge = document.createElement('span');
  badge.className = 'badge ' + badgeKind;
  badge.textContent = badgeText;
  head.append(h3, badge);

  const code = document.createElement('code');
  code.textContent = value;
  const p = document.createElement('p');
  p.textContent = note;

  item.append(head, code, p);
  parent.append(item);
}

function attachActionToolbar(container, summaryLines, ctaConfig) {
  let bar = container.nextElementSibling;
  if (!bar || !bar.classList.contains('resultActions')) {
    bar = document.createElement('div');
    bar.className = 'buttons resultActions';
    container.after(bar);
  }
  bar.replaceChildren();

  if (ctaConfig) {
    const wa = document.createElement('a');
    wa.className = 'btn gold';
    wa.target = '_blank';
    wa.rel = 'noopener';
    wa.dataset.cta = ctaConfig.cta;
    wa.href = 'https://wa.me/5551992413388?text=' + encodeURIComponent(ctaConfig.message);
    wa.textContent = ctaConfig.label + ' ↗';
    bar.append(wa);

    if (ctaConfig.quoteLink) {
      const q = document.createElement('a');
      q.className = 'btn';
      q.href = '/#orcamento';
      q.textContent = 'Montar pré-orçamento →';
      bar.append(q);
    }
  }

  const copyBtn = document.createElement('button');
  copyBtn.className = 'btn';
  copyBtn.type = 'button';
  copyBtn.textContent = 'Copiar relatório';
  const fullText = summaryLines.join('\n\n');
  copyBtn.onclick = async () => {
    try {
      await navigator.clipboard.writeText(fullText);
      copyBtn.textContent = 'Relatório copiado ✓';
      setTimeout(() => { copyBtn.textContent = 'Copiar relatório'; }, 1800);
    } catch {
      const area = document.createElement('textarea');
      area.readOnly = true;
      area.value = fullText;
      copyBtn.replaceWith(area);
      area.select();
    }
  };
  bar.append(copyBtn);
}

async function dnsRecords(name, kind, type) {
  const params = new URLSearchParams({ name, type: kind });
  const response = await fetch('https://cloudflare-dns.com/dns-query?' + params, {
    headers: { Accept: 'application/dns-json' },
    signal: AbortSignal.timeout(10000)
  });
  if (!response.ok) throw Error('O resolvedor DNS está temporariamente indisponível.');
  const data = await response.json();
  if (data.Status === 3) return { missing: true, values: [] };
  if (data.Status !== 0) throw Error('Não foi possível concluir a consulta DNS para este domínio.');
  return {
    values: (data.Answer || [])
      .filter(x => x.type === type)
      .map(x => x.data.replace(/^"|"$/g, '').replace(/"\s*"/g, ''))
  };
}

function evaluateSpf(spfValues) {
  if (!spfValues.length) {
    return {
      count: 0, value: '', penalty: 40, badge: 'Ausente', kind: 'bad',
      note: 'Sem SPF publicado. Qualquer servidor externo pode disparar e-mails fingindo ser o seu domínio.'
    };
  }
  if (spfValues.length > 1) {
    return {
      count: spfValues.length, value: spfValues.join('\n'), penalty: 25, badge: 'Duplicado', kind: 'bad',
      note: 'Há mais de um registro SPF publicado, o que invalida a verificação nos provedores. Deve existir apenas um.'
    };
  }
  const val = spfValues[0];
  const end = val.trim().split(/\s+/).pop().toLowerCase();
  if (end === '+all' || end === 'all') {
    return {
      count: 1, value: val, penalty: 50, badge: 'Perigoso (+all)', kind: 'bad',
      note: 'O sufixo +all autoriza qualquer servidor da internet a enviar e-mails em nome da sua empresa. Corrija imediatamente.'
    };
  }
  if (end === '?all') {
    return {
      count: 1, value: val, penalty: 30, badge: 'Fraco (?all)', kind: 'warn',
      note: 'Política neutra: não bloqueia remetentes falsos. Recomendado migrar para -all.'
    };
  }
  if (end === '~all') {
    return {
      count: 1, value: val, penalty: 12, badge: 'Softfail (~all)', kind: 'warn',
      note: 'Marca remetentes fora da lista como suspeitos, mas ainda aceita entrega. O padrão mais rígido é -all.'
    };
  }
  if (end === '-all') {
    return {
      count: 1, value: val, penalty: 0, badge: 'Protegido (-all)', kind: 'ok',
      note: 'Servidores fora da lista autorizada são recusados. Configuração correta.'
    };
  }
  return {
    count: 1, value: val, penalty: 20, badge: 'Incompleto', kind: 'warn',
    note: 'O registro SPF não declara regra final (-all ou ~all).'
  };
}

function evaluateDmarc(dmarcValues) {
  if (!dmarcValues.length) {
    return {
      count: 0, value: '', mode: '', penalty: 35, badge: 'Ausente', kind: 'bad',
      note: 'Sem DMARC em _dmarc. Golpistas podem enviar boletos ou cobranças falsas usando seu domínio sem bloqueio.'
    };
  }
  if (dmarcValues.length > 1) {
    return {
      count: dmarcValues.length, value: dmarcValues.join('\n'), mode: '', penalty: 25, badge: 'Duplicado', kind: 'bad',
      note: 'Múltiplos registros DMARC encontrados. Unifique em uma única política.'
    };
  }
  const val = dmarcValues[0];
  const mode = val.match(/(?:^|;)\s*p\s*=\s*(none|quarantine|reject)\s*(?:;|$)/i)?.[1]?.toLowerCase() || '';
  if (mode === 'reject') {
    return {
      count: 1, value: val, mode, penalty: 0, badge: 'Máximo (reject)', kind: 'ok',
      note: 'Padrão máximo: e-mails falsificados que falham no alinhamento são bloqueados antes de chegar ao destinatário.'
    };
  }
  if (mode === 'quarantine') {
    return {
      count: 1, value: val, mode, penalty: 6, badge: 'Quarentena', kind: 'ok',
      note: 'Boa proteção: mensagens suspeitas vão direto para o spam/quarentena. Pode evoluir para p=reject.'
    };
  }
  if (mode === 'none') {
    return {
      count: 1, value: val, mode, penalty: 18, badge: 'Só monitora (none)', kind: 'warn',
      note: 'Modo apenas de observação: registra falhas, mas ainda deixa e-mails falsificados chegarem à caixa de entrada.'
    };
  }
  return {
    count: 1, value: val, mode: '', penalty: 20, badge: 'Incompleto', kind: 'warn',
    note: 'Registro DMARC encontrado, mas sem política p=reject ou p=quarantine válida.'
  };
}

byId('dns').onsubmit = async e => {
  e.preventDefault();
  const rawInput = byId('domain').value.trim().toLowerCase()
    .replace(/^https?:\/\//, '')
    .replace(/^[^@]+@/, '')
    .split('/')[0]
    .replace(/\.$/, '');
  byId('domain').value = rawInput;

  const cards = byId('dnsCards');
  const status = byId('dnsStatus');
  const mapNode = byId('mailMap');
  const button = e.currentTarget.querySelector('button');

  mapNode.hidden = true;
  if (cards.nextElementSibling?.classList.contains('resultActions')) cards.nextElementSibling.remove();
  cards.replaceChildren();

  if (rawInput.length > 253 || !/^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z][a-z0-9-]+$/i.test(rawInput)) {
    status.textContent = 'Informe apenas o domínio da empresa — por exemplo: empresa.com.br';
    return;
  }

  button.disabled = true;
  status.textContent = 'Consultando registros públicos de ' + rawInput + '…';
  if (window.cascoTrack) window.cascoTrack('tool_used', { tool_name: 'guardian' });

  try {
    const [txt, policy, mx] = await Promise.all([
      dnsRecords(rawInput, 'TXT', 16),
      dnsRecords('_dmarc.' + rawInput, 'TXT', 16),
      dnsRecords(rawInput, 'MX', 15)
    ]);
    if (txt.missing && mx.missing) throw Error('Domínio não encontrado no DNS público. Confira a grafia.');

    const spf = txt.values.filter(x => /^v=spf1(?:\s|$)/i.test(x));
    const dmarc = policy.values.filter(x => /^v=DMARC1(?:\s*;|$)/i.test(x));

    const spfInfo = evaluateSpf(spf);
    const dmarcInfo = evaluateDmarc(dmarc);
    const hasMx = mx.values.length > 0 && !mx.values.includes('0 .');
    const score = Math.max(0, Math.min(100, 100 - spfInfo.penalty - dmarcInfo.penalty - (hasMx ? 0 : 15)));

    let level = 'bad', verdict = 'Risco crítico de falsificação (spoofing)', impact = 'Qualquer terceiro pode disparar boletos, propostas ou cobranças falsas usando o nome de ' + rawInput + ' sem bloqueio automático. Na migração para o Microsoft 365, a Casco entrega SPF, DKIM e DMARC fechados.';
    if (score >= 90) {
      level = 'ok';
      verdict = 'Domínio bem protegido contra fraude';
      impact = 'Os controles públicos de autenticação (SPF e DMARC) estão ativos e dificultam o envio de e-mails falsos em nome de ' + rawInput + '.';
    } else if (score >= 70) {
      level = 'warn';
      verdict = 'Proteção parcial — há brechas abertas';
      impact = 'O domínio já tem base configurada, mas políticas brandas (~all ou p=none) ainda permitem que mensagens falsificadas passem para clientes e fornecedores.';
    } else if (score >= 45) {
      level = 'warn';
      verdict = 'Segurança baixa — ação recomendada';
      impact = 'Faltam travas essenciais de autenticação em ' + rawInput + '. Isso aumenta tanto o risco de fraude em seu nome quanto a chance dos seus próprios e-mails caírem no spam.';
    }

    const mxRoute = renderMailMap(mapNode, {
      name: rawInput, mxValues: mx.values, spfInfo, dmarcInfo, score, verdict, level, impact
    });

    detailCard(cards, 'SPF · Envio', spfInfo.badge, spfInfo.kind, spfInfo.value || 'Sem registro v=spf1', spfInfo.note);
    detailCard(cards, 'DMARC · Alinhamento', dmarcInfo.badge, dmarcInfo.kind, dmarcInfo.value || 'Sem registro em _dmarc.' + rawInput, dmarcInfo.note);
    detailCard(
      cards,
      'MX · Recebimento',
      hasMx ? (mxRoute.providers.join(' · ') || mx.values.length + ' servidor(es)') : (mx.values.includes('0 .') ? 'Bloqueado (Null MX)' : 'Ausente'),
      hasMx ? 'ok' : 'bad',
      mx.values.join('\n') || 'Sem registro MX',
      hasMx
        ? (mxRoute.isM365 ? 'Recebimento já aponta para o Exchange Online (Microsoft 365).' : 'Recebimento atual fora do Microsoft 365 (' + mxRoute.providers.join(', ') + ').')
        : 'Nenhum servidor de entrada configurado para receber e-mails corporativos.'
    );

    status.textContent = 'Auditoria concluída para ' + rawInput + '.';

    let cta = null;
    if (!mxRoute.isM365) {
      const originLabel = mxRoute.providers[0] || 'hospedagem atual';
      cta = {
        cta: 'diagnostico_guardian',
        label: 'Migrar ' + rawInput + ' para o 365',
        quoteLink: true,
        message: `Olá, Casco Digital! Testei o domínio ${rawInput} no Diagnóstico (nota ${score}/100, e-mail hoje em ${originLabel}) e quero avaliar a migração para o Microsoft 365.`
      };
    } else if (score < 95) {
      cta = {
        cta: 'diagnostico_guardian',
        label: 'Blindar SPF/DMARC deste domínio',
        quoteLink: false,
        message: `Olá, Casco Digital! Testei o domínio ${rawInput} no Diagnóstico (nota ${score}/100 no Microsoft 365) e gostaria de ajustar SPF/DKIM/DMARC.`
      };
    }

    attachActionToolbar(
      cards,
      [
        `Diagnóstico de e-mail — ${rawInput} (${score}/100: ${verdict})`,
        impact,
        ...Array.from(cards.children, x => x.innerText)
      ],
      cta
    );
  } catch (error) {
    status.textContent = error.name === 'TimeoutError'
      ? 'A consulta DNS demorou demais. Tente novamente em instantes.'
      : (error.message === 'Failed to fetch' ? 'Não foi possível consultar o resolvedor DNS agora.' : error.message);
  } finally {
    button.disabled = false;
  }
};

// ── PC INSPECTOR ──────────────────────────────────────────────────────────
async function measureRam() {
  const gb = navigator.deviceMemory || null;
  let highEnd = false;
  if (gb && gb >= 8) {
    const chunk = 256 * 1024 * 1024;
    const hold = [];
    let total = 0;
    try {
      for (let i = 0; i < 16; i++) {
        hold.push(new ArrayBuffer(chunk));
        total += chunk;
      }
      highEnd = total >= 4 * 1024 * 1024 * 1024;
    } catch {}
    hold.length = 0;
  }
  return { gb, highEnd };
}

async function measureDisk() {
  if (!navigator.storage?.getDirectory) return { supported: false, mbps: 0 };
  const dir = await navigator.storage.getDirectory();
  const name = 'casco-' + crypto.randomUUID();
  const file = await dir.getFileHandle(name, { create: true });
  try {
    const size = 16 * 1024 * 1024;
    const data = new Uint8Array(size);
    for (let i = 0; i < size; i += 4096) data[i] = i & 255;
    const stream = await file.createWritable();
    const start = performance.now();
    await stream.write(data);
    await stream.close();
    const secs = Math.max(0.005, (performance.now() - start) / 1000);
    return { supported: true, mbps: Math.round(16 / secs) };
  } finally {
    try { await dir.removeEntry(name); } catch {}
  }
}

function measureGpu() {
  try {
    const gl = document.createElement('canvas').getContext('webgl');
    if (!gl) return { supported: false, renderer: 'WebGL indisponível', tier: 'low' };
    const ext = gl.getExtension('WEBGL_debug_renderer_info');
    const renderer = (ext ? gl.getParameter(ext.UNMASKED_RENDERER_WEBGL) : gl.getParameter(gl.RENDERER)) || 'Adaptador padrão';
    gl.getExtension('WEBGL_lose_context')?.loseContext();
    const r = renderer.toLowerCase();
    let tier = 'low';
    if (/rtx|rx\s?[6789]|arc\s?a|quadro|apple m[234]\s?(pro|max)/.test(r)) tier = 'high';
    else if (/gtx|rx\s?5|vega|radeon|iris.*?(xe|plus)|apple m/.test(r)) tier = 'mid';
    return { supported: true, renderer, tier };
  } catch {
    return { supported: false, renderer: 'Indisponível', tier: 'low' };
  }
}

byId('run').onclick = async e => {
  const button = e.currentTarget;
  const cards = byId('pcCards');
  const status = byId('pcStatus');
  const overview = byId('pcOverview');

  button.disabled = true;
  overview.hidden = true;
  cards.replaceChildren();
  if (cards.nextElementSibling?.classList.contains('resultActions')) cards.nextElementSibling.remove();
  if (window.cascoTrack) window.cascoTrack('tool_used', { tool_name: 'pc_inspector' });

  try {
    status.textContent = '1/4 · Medindo velocidade do processador…';
    const cpu = await benchmarkCPU();
    const cpuScore = cpu.ms < 80 ? 40 : cpu.ms < 150 ? 33 : cpu.ms < 250 ? 25 : cpu.ms < 400 ? 15 : 5;
    const cpuMeta = cpu.ms < 80
      ? ['Rápido', 'ok', 'Processador ágil para Outlook, Teams, planilhas grandes e várias abas abertas ao mesmo tempo.']
      : cpu.ms < 150
      ? ['Adequado', 'ok', 'Atende bem à rotina de escritório no Microsoft 365 sem travamentos em uso normal.']
      : cpu.ms < 260
      ? ['Moderado', 'warn', 'Funciona para tarefas leves, mas pode sentir lentidão em videochamadas no Teams com muitas abas.']
      : ['Defasado', 'bad', 'Processador lento para os aplicativos atuais; tende a engasgar em reuniões, navegador e Office.'];

    status.textContent = '2/4 · Verificando memória RAM exposta pelo navegador…';
    const ram = await measureRam();
    const ramScore = !ram.gb ? 15 : ram.highEnd ? 30 : ram.gb >= 8 ? 22 : ram.gb >= 4 ? 5 : 0;
    const ramMeta = !ram.gb
      ? ['Não informada', 'warn', 'Indisponível neste navegador', 'Firefox e Safari ocultam a memória por privacidade. No Edge, Chrome ou Vivaldi o valor aparece.']
      : ram.highEnd
      ? ['16 GB+', 'ok', '16 GB ou mais detectados', 'Folga excelente para trabalhar com Outlook, Teams, OneDrive e dezenas de abas sem engasgos.']
      : ram.gb >= 8
      ? ['8 GB · limite', 'warn', '≈ 8 GB detectados', 'Funciona hoje, mas fica no limite com Teams + navegador + Excel abertos juntos. 16 GB é o ideal.']
      : ['Insuficiente', 'bad', `≈ ${ram.gb} GB detectados`, 'Pouca memória para o escritório moderno: o Windows passa a usar o disco como apoio e trava constantemente.'];

    status.textContent = '3/4 · Testando escrita de armazenamento…';
    let disk = { supported: false, mbps: 0 };
    try { disk = await measureDisk(); } catch {}
    const diskScore = !disk.supported ? 12 : disk.mbps >= 150 ? 20 : 0;
    const diskMeta = !disk.supported
      ? ['Não medido', 'warn', 'Indisponível neste modo', 'O navegador bloqueou o teste temporário de escrita (comum em janela anônima).']
      : disk.mbps >= 150
      ? ['SSD confirmado', 'ok', `${disk.mbps} MB/s em escrita local`, 'Armazenamento rápido: Windows, Outlook e arquivos sincronizados do SharePoint abrem sem demora.']
      : ['Gargalo · HDD', 'bad', `${disk.mbps} MB/s — perfil de HD mecânico`, 'Principal causa de lentidão em escritórios. Trocar HD mecânico por SSD transforma o computador.'];

    status.textContent = '4/4 · Identificando adaptador de vídeo…';
    const gpu = measureGpu();
    const gpuScore = !gpu.supported ? 5 : gpu.tier === 'high' ? 10 : gpu.tier === 'mid' ? 8 : 5;
    const gpuMeta = !gpu.supported
      ? ['Básico', 'warn', 'Não foi possível ler o adaptador gráfico WebGL nesta sessão.']
      : gpu.tier === 'high'
      ? ['Dedicada / Pro', 'ok', ' Sobra de desempenho para múltiplos monitores 4K, vídeo e uso pesado.']
      : gpu.tier === 'mid'
      ? ['Integrada moderna', 'ok', 'Atende tranquilamente dois monitores, chamadas de vídeo no Teams e pacote Office.']
      : ['Integrada básica', 'ok', 'Suficiente para rotina administrativa, webmail, Outlook e documentos.'];

    const total = Math.min(100, cpuScore + ramScore + diskScore + gpuScore);
    const bottlenecks = [];
    if (disk.supported && disk.mbps < 150) bottlenecks.push('armazenamento lento (HD mecânico)');
    if (ram.gb && ram.gb < 8) bottlenecks.push('memória RAM abaixo de 8 GB');
    if (cpuScore <= 15) bottlenecks.push('processador antigo');

    let level = 'ok', verdict = 'Equipamento pronto para o escritório no 365', impact = 'Este computador tem fôlego para rodar Outlook, OneDrive/SharePoint, Teams e navegador sem segurar o trabalho da equipe.';
    let cta = null;

    if (total < 55 || cpuScore <= 15) {
      level = 'bad';
      verdict = cpuScore <= 15 ? 'Equipamento defasado — planejar substituição' : 'Gargalo severo de produtividade';
      impact = 'Gargalos medidos: ' + (bottlenecks.join(', ') || 'desempenho geral baixo') + '. Quando o processador já está muito antigo, investir em peças isoladas costuma não compensar.';
      cta = {
        cta: 'diagnostico_pc',
        label: 'Tirar dúvida sobre este PC',
        quoteLink: false,
        message: `Olá, Casco Digital! Rodei o PC Inspector (nota ${total}/100 — ${verdict.toLowerCase()}) e gostaria de uma orientação.`
      };
    } else if (total < 80 || bottlenecks.length) {
      level = 'warn';
      verdict = 'Funcional, mas com gargalo fácil de corrigir';
      impact = bottlenecks.length
        ? 'O processador ainda dá conta, mas o teste encontrou ' + bottlenecks.join(' e ') + '. Um upgrade pontual de SSD ou RAM resolve a maior parte da lentidão.'
        : 'Equipamento intermediário: atende bem hoje, mas vale considerar 16 GB de RAM se o uso de Teams e planilhas crescer.';
      cta = {
        cta: 'diagnostico_pc',
        label: 'Avaliar upgrade com a Casco',
        quoteLink: false,
        message: `Olá, Casco Digital! Rodei o PC Inspector (nota ${total}/100) e queria avaliar ajuste neste computador.`
      };
    }

    // Render PC Overview card
    overview.replaceChildren();
    const top = document.createElement('div');
    top.className = 'scoreHead';
    const left = document.createElement('div');
    const eye = document.createElement('span');
    eye.className = 'eyebrow';
    eye.textContent = 'Índice de produtividade';
    const h3 = document.createElement('h3');
    h3.textContent = verdict;
    left.append(eye, h3);

    const right = document.createElement('div');
    right.className = 'scorePill ' + level;
    const num = document.createElement('strong');
    num.textContent = total + '/100';
    const sub = document.createElement('small');
    sub.textContent = 'Este PC';
    right.append(num, sub);
    top.append(left, right);

    const track = document.createElement('div');
    track.className = 'scoreTrack';
    const fill = document.createElement('div');
    fill.className = 'scoreFill ' + level;
    fill.style.width = total + '%';
    track.append(fill);

    const imp = document.createElement('div');
    imp.className = 'impactNote ' + level;
    imp.textContent = impact;
    overview.append(top, track, imp);
    overview.hidden = false;

    detailCard(cards, 'Processador', cpuMeta[0], cpuMeta[1], `${cpu.ms} ms no teste matemático (${cpu.primes.toLocaleString('pt-BR')} primos)`, cpuMeta[2]);
    detailCard(cards, 'Memória RAM', ramMeta[0], ramMeta[1], ramMeta[2], ramMeta[3]);
    detailCard(cards, 'Armazenamento', diskMeta[0], diskMeta[1], diskMeta[2], diskMeta[3]);
    detailCard(cards, 'Gráficos', gpuMeta[0], gpuMeta[1], gpu.renderer, gpuMeta[2].trim());

    status.textContent = 'Diagnóstico local concluído neste navegador.';
    attachActionToolbar(
      cards,
      [
        `PC Inspector — ${total}/100 (${verdict})`,
        impact,
        ...Array.from(cards.children, x => x.innerText)
      ],
      cta
    );
  } finally {
    button.disabled = false;
    button.textContent = 'Testar novamente ↻';
  }
};
