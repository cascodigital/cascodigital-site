from pathlib import Path
from bs4 import BeautifulSoup as Soup
from urllib.parse import quote
import shutil

root = Path(__file__).resolve().parent
repo = Path.home() / 'ai/skills/skcas/site-versoes/6-migracao-365-no-ar-ate-2026-12-12'

def read_soup(p):
    return Soup(p.read_text(), 'html.parser')

original = read_soup(repo / 'site/index.html')
diag_orig = read_soup(repo / 'site/diagnostico.html')
s404_orig = read_soup(repo / 'site/404.html')
su_orig = read_soup(repo / 'suporte/index.html')

SITE_URL = 'https://cascodigital.com.br/'
SUPPORT_URL = 'https://cascodigital.com.br/suporte/'  # Central no Pages (fora do .46) desde 14/12/2026
AGENT_URL = 'https://static.cascodigital.com.br/suporte_casco.exe'  # R2 casco-assets (Cloudflare), nao o .46
WA_URL = 'https://wa.me/5551992413388'
WA_SVG = '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M17.6 14.3c-.3-.2-1.8-.9-2.1-1-.3-.1-.5-.2-.7.2-.2.3-.8 1-1 1.2-.2.2-.4.2-.7.1-.3-.2-1.3-.5-2.5-1.5-.9-.8-1.5-1.8-1.7-2.1-.2-.3 0-.5.1-.6.1-.1.3-.4.4-.5.1-.2.2-.3.3-.5.1-.2 0-.4 0-.5 0-.1-.7-1.7-.9-2.3-.2-.6-.5-.5-.7-.5h-.6c-.2 0-.5.1-.8.4-.3.3-1.1 1-1.1 2.5s1.1 2.9 1.3 3.1c.2.2 2.2 3.3 5.3 4.6.7.3 1.3.5 1.7.6.7.2 1.4.2 1.9.1.6-.1 1.8-.7 2-1.4.2-.7.2-1.3.2-1.4-.1-.2-.3-.3-.6-.4zM12 2C6.5 2 2 6.5 2 12c0 1.8.5 3.5 1.3 5L2 22l5.1-1.3c1.4.8 3.1 1.2 4.9 1.2 5.5 0 10-4.5 10-10S17.5 2 12 2zm0 18.2c-1.6 0-3.2-.4-4.5-1.2l-.3-.2-3 .8.8-2.9-.2-.3c-.9-1.4-1.3-3-1.3-4.6 0-4.6 3.7-8.3 8.3-8.3 4.6 0 8.3 3.7 8.3 8.3s-3.5 8.4-8.1 8.4z"/></svg>'

GTM_HEAD = str(original.head.find('script'))
GTM_BODY = str(original.body.noscript)
CSS_TEXT = (root / 'vidro-full.css').read_text()

# Ensure clean assets in site/ and suporte/
for sub in ['site', 'suporte']:
    d = root / sub
    (d / 'assets/fonts').mkdir(parents=True, exist_ok=True)
    shutil.copy2(repo / sub / 'assets/fonts/Inter.woff2', d / 'assets/fonts/Inter.woff2')
    (d / 'assets/vidro.css').write_text(CSS_TEXT)
    shutil.copy2(root / 'track.js', d / 'assets/track.js')
    shutil.copy2(root / 'brand-kit/casco-id-simbolo.svg', d / 'assets/favicon.svg')
    shutil.copy2(root / 'brand-kit/favicon.ico', d / 'favicon.ico')
    shutil.copy2(root / 'brand-kit/apple-touch-icon.png', d / 'apple-touch-icon.png')

shutil.copy2(root / 'casco-source.webp', root / 'site/assets/casco.webp')
shutil.copy2(root / 'brand-kit/casco-id-og-1200x630.jpg', root / 'site/assets/og-image.jpg')
shutil.copy2(root / 'experiencia.js', root / 'site/assets/experiencia.js')
shutil.copy2(root / '_worker.js', root / 'site/_worker.js')
shutil.copy2(repo / 'site/robots.txt', root / 'site/robots.txt')
shutil.copy2(repo / 'site/sitemap.xml', root / 'site/sitemap.xml')

# Benchmark CPU extracted cleanly from current diagnostico.html
pcsource = diag_orig.find_all('script')[-1].string
cpu_fn = pcsource[pcsource.index('function benchmarkCPU'):pcsource.index('async function benchmarkRAM')]
(root / 'site/assets/diagnostico.js').write_text(
    cpu_fn + '\n' + (root / 'map.js').read_text() + '\n' + (root / 'lab.js').read_text()
)

def nav_html(base):
    return (
        f'<header>'
        f'<a class="brand" href="{base}"><i></i>Casco Digital</a>'
        f'<nav aria-label="Principal">'
        f'<a href="{base}#servicos">Serviços</a>'
        f'<a href="{base}diagnostico">Diagnóstico</a>'
        f'<a href="{SUPPORT_URL}">Suporte</a>'
        f'<a class="btn" href="{base}#contato">Fale com a Casco ↗</a>'
        f'</nav>'
        f'</header>'
    )

def foot_html(base):
    return (
        f'<footer>'
        f'<a class="brand" href="{base}"><i></i>Casco Digital</a>'
        f'<span>Porto Alegre · RS · desde 2025</span>'
        f'<a href="{base}diagnostico">Diagnóstico</a>'
        f'<a href="{SUPPORT_URL}">Suporte remoto</a>'
        f'<a href="{AGENT_URL}" download data-cta="rodape">Baixar agente ↓</a>'
        f'<a href="https://github.com/cascodigital/bananaphone" target="_blank" rel="noopener">BananaPhone ↗</a>'
        f'<a href="https://github.com/cascodigital/m365-admin-toolkit" target="_blank" rel="noopener">Scripts M365 ↗</a>'
        f'</footer>'
    )

def head_tags(src_soup, asset_prefix='/assets/', preload_hero=False):
    kept = []
    for t in src_soup.head.find_all(recursive=False):
        if t.name == 'meta':
            if t.get('name') == 'theme-color':
                kept.append('<meta name="theme-color" content="#101211"/>')
            else:
                kept.append(str(t))
        elif t.name == 'title':
            kept.append(str(t))
        elif t.name == 'link':
            rels = t.get('rel', [])
            if 'canonical' in rels:
                kept.append(str(t))
        elif t.name == 'script' and t.get('type') == 'application/ld+json':
            kept.append(str(t))
    icon_prefix = '/' if asset_prefix.startswith('/') else ''
    kept.append(f'<link rel="icon" type="image/svg+xml" href="{asset_prefix}favicon.svg?v=2027"/>')
    kept.append(f'<link rel="icon" href="{icon_prefix}favicon.ico?v=2027" sizes="any"/>')
    kept.append(f'<link rel="apple-touch-icon" href="{icon_prefix}apple-touch-icon.png?v=2027"/>')
    kept.append(f'<link rel="preload" as="font" href="{asset_prefix}fonts/Inter.woff2" type="font/woff2" crossorigin/>')
    if preload_hero:
        kept.append(f'<link rel="preload" as="image" href="{asset_prefix}casco.webp" type="image/webp" fetchpriority="high"/>')
    kept.append(f'<link rel="stylesheet" href="{asset_prefix}vidro.css"/>')
    kept.append(GTM_HEAD)
    kept.append(f'<script src="{asset_prefix}track.js"></script>')
    return ''.join(kept)


import re
# Voz: "a Casco" como sujeito, nunca primeira pessoa do plural (site-casco.md). Fatos: so o que e verdade.
TEXT_FIXES = [
    ('Copiamos o histórico por IMAP e trocamos o DNS na virada.', 'A Casco copia o histórico por IMAP e troca o DNS na virada.'),
    ('Ajudamos a escolher o plano certo para não pagar a mais.', 'A Casco ajuda a escolher o plano certo para você não pagar a mais.'),
    ('Preciso comprar as licenças com vocês?', 'Preciso comprar as licenças com a Casco?'),
    ('Se aparecer algo novo, combinamos um ajuste pontual à parte.', 'Se aparecer algo novo, a Casco faz um ajuste pontual, combinado à parte.'),
    ('Consultamos SPF, DMARC e MX em tempo real no DNS público da Cloudflare e avaliamos o nível de proteção contra fraude.', 'O Raio-X consulta SPF, DMARC e MX em tempo real no DNS público da Cloudflare e avalia o nível de proteção contra fraude.'),
    ('Mais de 15 anos cuidando de e-mail, servidores e arquivos de escritórios. Quem faz o levantamento é quem executa a migração',
     'Quem atende trabalha com e-mail, servidores e arquivos de escritórios desde 2012. A Casco nasceu em 2025, e quem faz o levantamento é quem executa a migração'),
    ('Casco Digital — consultoria em M365 e infraestrutura', 'Casco Digital — migração de e-mail e arquivos para o Microsoft 365'),
    # 14/12/2026 — Eduardo: "escritorio" segmentava so contabilidade/advocacia; a Casco atende qualquer negocio
    ('para escritórios e pequenas empresas', 'para pequenas empresas, clínicas, consultórios e escritórios'),
    ('E-mail e arquivos do escritório no Microsoft 365', 'E-mail e arquivos da sua empresa no Microsoft 365'),
    ('<h1>Seu escritório<br/>no <em>365.</em></h1>', '<h1>Sua empresa<br/>no <em>365.</em></h1>'),
    ('às pastas espalhadas no escritório,', 'às pastas espalhadas pela empresa,'),
    ('A pasta do escritório que hoje mora', 'A pasta da empresa que hoje mora'),
    ('<h2>O escritório, <em>antes e depois.</em></h2>', '<h2>A empresa, <em>antes e depois.</em></h2>'),
    ('Origem · escritório atual', 'Origem · como está hoje'),
    ('Servidor ou pasta na rede do escritório', 'Servidor ou pasta na rede da empresa'),
    ('arquivos de escritórios desde 2012', 'arquivos de empresas, clínicas e escritórios desde 2012'),
    ('A estrutura de pastas do escritório recriada', 'A estrutura de pastas da empresa recriada'),
    ('As dúvidas que todo escritório tem antes', 'As dúvidas que toda empresa tem antes'),
    ('O escritório fica sem e-mail durante a migração?', 'A equipe fica sem e-mail durante a migração?'),
    ('Para o escritório ter uma pasta só,', 'Para a empresa ter uma pasta só,'),
    ('os computadores do escritório ainda dão conta', 'os computadores da empresa ainda dão conta'),
    ('se os PCs do escritório estão segurando', 'se os PCs da empresa estão segurando'),
    ('adaptador de vídeo para uso no escritório.', 'adaptador de vídeo para o uso do dia a dia.'),
    ('a partir de Porto Alegre para escritórios em todo o Brasil.', 'a partir de Porto Alegre para empresas, clínicas, consultórios e escritórios em todo o Brasil.'),
]
KNOWS = '"knowsAbout": ["Microsoft 365","Exchange Online","SharePoint","OneDrive","Migração de e-mail","SPF, DKIM e DMARC"],'
OFFERS = """"hasOfferCatalog": {
    "@type": "OfferCatalog",
    "name": "Serviços",
    "itemListElement": [
      { "@type": "Offer", "itemOffered": { "@type": "Service", "name": "Migração de e-mail para o Microsoft 365" } },
      { "@type": "Offer", "itemOffered": { "@type": "Service", "name": "Migração de arquivos para SharePoint e OneDrive" } },
      { "@type": "Offer", "itemOffered": { "@type": "Service", "name": "Migração entre ambientes Microsoft 365" } },
      { "@type": "Offer", "itemOffered": { "@type": "Service", "name": "Proteção do domínio de e-mail (MFA, SPF, DKIM, DMARC)" } }
    ]
  },"""

def write_page(dest, src_soup, nav_base, body_html, asset_prefix='/assets/', preload_hero=False, floating_wa=None):
    wa_btn = ''
    if floating_wa:
        wa_btn = (
            f'<a class="wa-float" data-cta="botao_flutuante" href="{WA_URL}?text={quote(floating_wa)}" '
            f'target="_blank" rel="noopener" aria-label="Conversar pelo WhatsApp">{WA_SVG}</a>'
        )
    html = (
        '<!doctype html><html lang="pt-BR"><head>'
        + head_tags(src_soup, asset_prefix=asset_prefix, preload_hero=preload_hero)
        + '</head><body>'
        + GTM_BODY
        + nav_html(nav_base)
        + body_html
        + foot_html(nav_base)
        + wa_btn
        + '</body></html>\n'
    )
    for a, b in TEXT_FIXES:
        html = html.replace(a, b)
    html = re.sub(r'"knowsAbout": \[.*?\],', KNOWS, html, flags=re.S)
    html = re.sub(r'"hasOfferCatalog": \{.*?\n  \},', OFFERS, html, flags=re.S)
    dest.write_text(html)

def intro_block(kicker, title, lead, orb_kind):
    return (
        f'<section class="intro">'
        f'<div><span class="eyebrow">{kicker}</span><h1>{title}</h1><p>{lead}</p></div>'
        f'<div aria-hidden="true" class="orb {orb_kind}"><b></b><i></i><span></span></div>'
        f'</section>'
    )

# ── 1) HOME (site/index.html) ──────────────────────────────────────────────
services_details = []
for row in original.select('.srv-row'):
    srv_name = row['data-srv']
    title = row.select_one('.srv-title').get_text(' ', strip=True)
    desc = row.select_one('.srv-desc').get_text(' ', strip=True)
    wa_link = f'{WA_URL}?text={quote("Olá, Casco Digital! Tenho interesse em " + srv_name + ".")}'
    services_details.append(
        f'<details><summary>{title}</summary><p>{desc}</p>'
        f'<a class="subtle svc" data-cta="servico" data-srv="{srv_name}" href="{wa_link}" target="_blank" rel="noopener">Consultar este item ↗</a>'
        f'</details>'
    )

faq_details = []
for row in original.select('#stack .spec-row'):
    q = row.h4.get_text(' ', strip=True)
    a = row.p.get_text(' ', strip=True)
    faq_details.append(f'<details><summary>{q}</summary><p>{a}</p></details>')

steps_articles = []
for row in original.select('#about .spec-row'):
    st = row.h4.get_text(' ', strip=True)
    sp = row.p.get_text(' ', strip=True)
    steps_articles.append(f'<article><h3>{st}</h3><p>{sp}</p></article>')

pillars_cards = []
for el, icon, title in zip(
    original.select('.pillar'),
    ['✉', '▱', '⇄'],
    ['E-mail da hospedagem', 'Arquivos na nuvem', 'Entre ambientes 365']
):
    desc = el.p.get_text(' ', strip=True)
    pillars_cards.append(
        f'<article class="plate"><span aria-hidden="true" class="icon">{icon}</span><h3>{title}</h3><p>{desc}</p></article>'
    )

home_body = f'''<main>
<span id="home"></span>
<section class="hero" id="inicio">
  <div class="copy">
    <div class="eyebrow">Migração para Microsoft 365</div>
    <h1>Seu escritório<br/>no <em>365.</em></h1>
    <p>E-mail e arquivos no mesmo lugar. A Casco migra todo o seu histórico fora do expediente, com preço fechado antes de começar.</p>
    <div class="buttons">
      <a class="btn gold" href="#orcamento">Montar pré-orçamento ↗</a>
      <a class="subtle" href="#antes-depois">Ver antes e depois ↓</a>
    </div>
  </div>
  <div class="art">
    <img src="/assets/casco.webp" alt="Escultura de um casco em vidro fumê iluminado por junções de âmbar"/>
  </div>
</section>

<div class="strip">
  <small>AMBIENTE MICROSOFT 365 · PROJETO FECHADO</small>
  <span>Exchange</span><span>SharePoint</span><span>OneDrive</span>
</div>

<span id="pillars"></span>
<section class="section" id="servicos">
  <div class="heading">
    <h2>Um lugar para <em>tudo.</em></h2>
    <p>Do e-mail da hospedagem às pastas espalhadas no escritório, cada origem tem seu caminho até o Microsoft 365.</p>
  </div>
  <div class="cards">{''.join(pillars_cards)}</div>
</section>

{(root / 'experiencias.html').read_text()}

<span id="about"></span>
<section class="section pair" id="processo">
  <div class="pair-side">
    <h2>Da conversa<br/>até a <em>virada.</em></h2>
    <p>Mais de 15 anos cuidando de e-mail, servidores e arquivos de escritórios. Quem faz o levantamento é quem executa a migração, do primeiro contato à entrega.</p>
    <div class="pills">
      <span>Desde 2025</span><span>Preço fechado</span><span>Virada fora do expediente</span>
    </div>
  </div>
  <div class="rows steps">{''.join(steps_articles)}</div>
</section>

<span id="services"></span>
<section class="section pair" id="escopo">
  <div class="pair-side">
    <h2>O que entra<br/>no <em>projeto.</em></h2>
    <p>Tudo o que costuma dar dor de cabeça depois de uma migração já entra combinado por escrito antes de mexer em qualquer caixa.</p>
  </div>
  <div>
    {''.join(services_details)}
    <article class="plate autonomy">
      <span class="eyebrow">Autonomia total</span>
      <h3>No fim, tudo fica com <em>você.</em></h3>
      <p>A conta do Microsoft 365 é registrada no nome da sua empresa, com a senha de administrador na sua mão e um documento de entrega explicando tudo o que foi configurado. Projeto com começo, meio e fim: sem mensalidade e sem ficar refém da Casco.</p>
      <div class="buttons">
        <a class="btn" href="/diagnostico">Testar segurança do meu domínio ↗</a>
      </div>
    </article>
  </div>
</section>

<span id="stack"></span>
<section class="section pair" id="perguntas">
  <div class="pair-side">
    <h2>Antes de <em>migrar.</em></h2>
    <p>As dúvidas que todo escritório tem antes de agendar a virada.</p>
  </div>
  <div>{''.join(faq_details)}</div>
</section>

<section class="section">
  <div class="heading">
    <h2>Ferramentas e <em>suporte.</em></h2>
    <p>Utilitários abertos no navegador e canal rápido para clientes em atendimento.</p>
  </div>
  <div class="duo">
    <a class="plate jump" href="/diagnostico">
      <span class="eyebrow">Diagnóstico gratuito</span>
      <h3>Raio-X de domínio e PC ↗</h3>
      <p>Audite SPF, DMARC e MX do seu domínio ou meça gargalos de SSD e memória do computador em segundos.</p>
    </a>
    <a class="plate jump" href="{SUPPORT_URL}">
      <span class="eyebrow">Atendimento remoto</span>
      <h3>Central de suporte ↗</h3>
      <p>Em atendimento agendado com a Casco? Baixe o agente portátil para Windows sem precisar instalar nada.</p>
    </a>
  </div>
</section>

<span id="contact"></span>
<section class="contact" id="contato">
  <div class="contact-split">
    <div>
      <span class="eyebrow">Contato direto</span>
      <h2>Vamos <em>conversar?</em></h2>
      <p>Prefere falar direto em vez de preencher o pré-orçamento? Chame no WhatsApp ou envie um e-mail contando quantas pessoas usam e-mail hoje.</p>
      <div class="buttons">
        <a class="btn gold" data-cta="contato" href="{WA_URL}?text={quote('Olá, Casco Digital! Quero conversar sobre migração para o Microsoft 365.')}" target="_blank" rel="noopener">Chamar no WhatsApp ↗</a>
        <a class="btn" href="#orcamento">Montar pré-orçamento ↑</a>
      </div>
    </div>
    <div class="info-table">
      <div class="info-row">
        <small>WhatsApp</small>
        <strong><a data-cta="contato_tabela" href="{WA_URL}" target="_blank" rel="noopener">(51) 99241-3388</a></strong>
        <button type="button" class="copy" data-copy="+5551992413388" aria-label="Copiar WhatsApp">Copiar</button>
      </div>
      <div class="info-row">
        <small>E-mail</small>
        <strong><a href="mailto:contato@cascodigital.com.br">contato@cascodigital.com.br</a></strong>
        <button type="button" class="copy" data-copy="contato@cascodigital.com.br" aria-label="Copiar e-mail">Copiar</button>
      </div>
      <div class="info-row">
        <small>Atendimento</small>
        <strong>Porto Alegre · RS (remoto para todo o Brasil)</strong>
        <button type="button" class="copy" data-copy="Porto Alegre, RS" aria-label="Copiar endereço">Copiar</button>
      </div>
    </div>
  </div>
  <span id="copyMsg" class="sr-status" role="status"></span>
</section>
</main>
<script src="/assets/experiencia.js"></script>'''

write_page(
    root / 'site/index.html',
    original,
    '/',
    home_body,
    asset_prefix='/assets/',
    preload_hero=True,
    floating_wa='Olá, Casco Digital! Gostaria de tirar uma dúvida sobre migração para o Microsoft 365.'
)

# ── 2) DIAGNÓSTICO (site/diagnostico.html) ─────────────────────────────────
diag_body = (
    '<main>'
    + intro_block(
        'Ferramentas gratuitas',
        'Diagnóstico <em>digital.</em>',
        'Verifique se o domínio da sua empresa está exposto a e-mails falsos ou descubra o que deixa este computador lento — sem cadastro e direto no navegador.',
        'radar'
    )
    + '''<section class="bench">
  <div class="tabs">
    <button id="guardian" type="button" aria-pressed="true" aria-controls="g">Guardian · E-mail</button>
    <button id="pc" type="button" aria-pressed="false" aria-controls="p">PC Inspector · Computador</button>
  </div>
  <section id="g">
    <h2>Raio-X do <em>e-mail.</em></h2>
    <p>Consultamos SPF, DMARC e MX em tempo real no DNS público da Cloudflare e avaliamos o nível de proteção contra fraude.</p>
    <form id="dns">
      <label for="domain">Domínio da empresa</label>
      <div class="entry">
        <input id="domain" placeholder="suaempresa.com.br" required autocapitalize="none" autocomplete="off" spellcheck="false"/>
        <button class="btn gold" type="submit">Auditar domínio →</button>
      </div>
    </form>
    <p role="status" id="dnsStatus"></p>
    <div id="mailMap" class="routeMap" hidden></div>
    <div id="dnsCards" class="cards results"></div>
  </section>
  <section id="p" hidden>
    <h2>Avalie este <em>computador.</em></h2>
    <p>Medimos velocidade de processador, memória RAM disponível, escrita em disco (SSD vs HD mecânico) e adaptador de vídeo para uso no escritório.</p>
    <button class="btn gold" id="run" type="button">Iniciar avaliação (~5 s) →</button>
    <p role="status" id="pcStatus"></p>
    <div id="pcOverview" class="routeMap" hidden></div>
    <div id="pcCards" class="duo results"></div>
  </section>
</section>
<section class="contact">
  <h2>Quer ajuda com o <em>resultado?</em></h2>
  <p>Na migração para o Microsoft 365, a Casco já entrega o domínio blindado com SPF, DKIM e DMARC no padrão máximo.</p>
  <div class="buttons">
    <a class="btn gold" data-cta="diagnostico_guardian" id="advice" href="''' + WA_URL + '''" target="_blank" rel="noopener">Falar com a Casco ↗</a>
    <a class="btn" href="/#orcamento">Montar pré-orçamento →</a>
    <a class="subtle" href="''' + SUPPORT_URL + '''">Central de suporte →</a>
  </div>
</section>
</main>
<script src="/assets/diagnostico.js"></script>'''
)

write_page(
    root / 'site/diagnostico.html',
    diag_orig,
    '/',
    diag_body,
    asset_prefix='/assets/'
)

# ── 3) CENTRAL DE SUPORTE (suporte/index.html) ─────────────────────────────
su_steps = []
for step in su_orig.select('.step'):
    su_steps.append('<article class="plate">' + str(step.h3) + str(step.p) + '</article>')

su_body = (
    '<main>'
    + intro_block(
        'Atendimento remoto',
        'Central de <em>suporte.</em>',
        'Não precisa instalar nada. O agente abre na hora, gera um código temporário para o técnico e encerra qualquer acesso assim que você fecha a janela.',
        'remote'
    )
    + '''<section class="plate download">
  <div>
    <span class="eyebrow">Windows · TeamViewer QuickSupport</span>
    <h2>Agente de suporte</h2>
    <p>Baixe e execute no computador Windows durante o atendimento combinado com a Casco Digital.</p>
    <div class="pills">
      <span>Windows</span><span>34 MB</span><span>Sem instalação</span><span>Sem cadastro</span>
    </div>
  </div>
  <a class="btn gold lg" data-cta="central_suporte" href="''' + AGENT_URL + '''" download>Baixar agente ↓</a>
</section>
<section class="section">
  <h2>Três passos, <em>um minuto.</em></h2>
  <div class="cards stepset">'''
    + ''.join(su_steps)
    + '''</div>
  <div class="security-note">
    <b class="mark" aria-hidden="true">!</b>
    <p><strong>Só execute este programa durante um atendimento combinado com a Casco Digital.</strong> A senha muda a cada vez que o agente é aberto e ninguém consegue se conectar sem o ID e a senha exibidos na sua tela.</p>
  </div>
</section>
<section class="contact">
  <h2>Precisa chamar a <em>Casco?</em></h2>
  <p>Atendimento remoto a partir de Porto Alegre para escritórios em todo o Brasil.</p>
  <div class="buttons">
    <a class="btn gold" data-cta="suporte_contato" href="''' + WA_URL + '?text=' + quote('Olá, Casco Digital! Preciso de suporte remoto.') + '''" target="_blank" rel="noopener">WhatsApp · (51) 99241-3388 ↗</a>
    <a class="subtle" href="mailto:contato@cascodigital.com.br">contato@cascodigital.com.br</a>
    <a class="subtle" href="''' + SITE_URL + '''diagnostico">Diagnóstico gratuito →</a>
  </div>
</section>
</main>'''
)

(root / 'site/suporte').mkdir(parents=True, exist_ok=True)
write_page(
    root / 'site/suporte/index.html',
    su_orig,
    SITE_URL,
    su_body,
    asset_prefix='/assets/',
    floating_wa='Olá, Casco Digital! Estou na Central de Suporte e preciso de ajuda.'
)
_sp = root / 'site/suporte/index.html'
_h = _sp.read_text().replace('https://suporte.cascodigital.com.br/', SUPPORT_URL)
_h = re.sub(r'(href|src)="(apple-touch-icon\.png|favicon\.ico)', r'\1="/\2', _h)
_sp.write_text(_h)

# ── 4) 404 (site/404.html) ─────────────────────────────────────────────────
s404_body = (
    '<main>'
    + intro_block(
        'Erro 404 · Página não encontrada',
        'Essa página <em>sumiu.</em>',
        'O endereço existe, mas o conteúdo não está aqui — ou o link mudou. Escolha uma das opções abaixo para voltar.',
        'radar'
    )
    + f'''<div class="buttons section">
  <a class="btn gold" href="/">Voltar ao início →</a>
  <a class="btn" href="/diagnostico">Diagnóstico gratuito</a>
  <a class="btn" href="{SUPPORT_URL}">Central de suporte</a>
</div>
</main>'''
)

write_page(
    root / 'site/404.html',
    s404_orig,
    '/',
    s404_body,
    asset_prefix='/assets/'
)
print("BUILD OK")
