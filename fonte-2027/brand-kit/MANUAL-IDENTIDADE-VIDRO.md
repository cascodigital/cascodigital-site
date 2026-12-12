# Casco Digital — Manual de Identidade Visual (Vidro & Âmbar · 2026)

Identidade visual oficial da **Casco Digital** (`cascodigital.com.br` e `suporte.cascodigital.com.br`), substituindo o antigo tema claro/ciano e o mascote tartaruga por uma estética minimalista de **vidro fumê, luz âmbar e geometria facetada**.

---

## 1. Símbolo e Logotipo

### Símbolo (Heptágono Facetado com Frisos Âmbar)
Representação geométrica minimalista de um casco visto de cima, cortado em 7 faces com frisos diagonais a `135°`:
- **Proporção base:** `10 : 9` (ex.: `30 × 27 px` no cabeçalho web).
- **Polígono (`clip-path`):** `polygon(25% 0%, 76% 0%, 100% 45%, 83% 85%, 50% 100%, 15% 83%, 0% 43%)`
- **Padrão de listras (`135deg`):** ciclo de `23,33%` da largura (`7 px` a cada `30 px`), sendo `0 → 71,4%` em **Ouro Símbolo (`#FFC66C`)**, transição suave até `78,6%` e sulco em **Castanho Escuro (`#413422`)** até `100%`.

### Logotipo Horizontal (`Casco Digital`)
- **Fonte:** `Inter` (variável), peso **`760`**, `letter-spacing: -0.04em`, cor `#F8F2E4`.
- **Espaçamento símbolo ↔ texto:** ~`36%` da largura do símbolo (`11 px` para símbolo de `30 px`).

---

## 2. Paleta de Cores

### Base & Vidro Fumê
| Nome | Hex | RGB | Uso |
|---|---|---|---|
| **Preto Obsidiana** | `#101211` | `16, 18, 17` | Fundo principal da página e base do avatar WhatsApp |
| **Vidro Fumê Escuro** | `#171A17` | `23, 26, 23` | Fundo de cartões internos, tabelas e inputs (`#111512`) |
| **Placa de Vidro** | `#262922` → `#1A1D1A` | — | Gradiente `145deg` dos cartões `.plate` com brilho radial âmbar |
| **Borda Translúcida** | `#D7C7A839` | `215, 199, 168 (22%)` | Contorno fino de cartões, acordeões e divisórias |

### Ouro & Âmbar (Destaques e Ação)
| Nome | Hex | RGB | Uso |
|---|---|---|---|
| **Ouro Símbolo** | `#FFC66C` | `255, 198, 108` | Faixas iluminadas do símbolo heptagonal |
| **Sulco Símbolo** | `#413422` | `65, 52, 34` | Frisos escuros do símbolo heptagonal |
| **Ouro Claro (CTA)** | `#FFDA91` | `255, 218, 145` | Topo do gradiente `155deg` dos botões primários (`.btn.gold`) |
| **Âmbar Vivo (CTA)** | `#EFAC4E` | `239, 172, 78` | Base do gradiente `155deg` dos botões primários |
| **Tinta sobre Ouro** | `#21160A` | `33, 22, 10` | Texto escuro de alto contraste dentro de botões dourados |
| **Âmbar Editorial** | `#F3C47C` | `243, 196, 124` | Palavras em itálico (`<em>` em Georgia) nos títulos |

### Tipografia & Estados Semânticos
| Nome | Hex | Uso |
|---|---|---|
| **Marfim Principal** | `#F6F1E8` | Títulos (`h1`, `h2`, `h3`) e texto em destaque |
| **Cinza Quente** | `#C4C3B9` | Parágrafos e descrições |
| **Areia Monospace** | `#D0B990` | Subtítulos superiores (`.eyebrow`), numeração `01..05` e selos |
| **Verde Protegido** | `#8BF0BC` sobre `#13261D` | Status `OK / Protegido` no Diagnóstico |
| **Âmbar Atenção** | `#FFD99B` sobre `#292114` | Status `Atenção / Limite` no Diagnóstico |
| **Coral Crítico** | `#FFA38C` sobre `#2B1713` | Status `Ausente / Risco Crítico` no Diagnóstico |

---

## 3. Tipografia

1. **Interface e Títulos — `Inter` (Variable `100–900`):**
   - `H1`: peso `580`, `letter-spacing: -0.055em`, `line-height: 0.99`.
   - `H2`: peso `540`, `letter-spacing: -0.05em`, `line-height: 1.04`.
   - `H3`: peso `560`, `letter-spacing: -0.035em`.
   - Corpo: `15 px` a `17 px`, `line-height: 1.65`.
2. **Acento Editorial — `Georgia, 'Times New Roman', serif` (Itálico):**
   - Usada exclusivamente na palavra-chave final de cada título (`<em>365.</em>`, `<em>tudo.</em>`, `<em>virada.</em>`), peso `400`, cor `#F3C47C`.
3. **Rótulos Técnicos — `Monospace`:**
   - Caixa alta (`uppercase`), `10–12 px`, `letter-spacing: 0.12em–0.15em`.

---

## 4. Arquivos do Kit de Marca (`onedrive_casco:IDENTIDADE/Vidro-2026/`)

| Arquivo | Dimensão | Onde usar |
|---|---|---|
| `casco-id-whatsapp-2048.png` | `2048 × 2048 px` | **Foto de perfil do WhatsApp**, Instagram, GitHub, Teams e M365 (margem circular segura sobre fundo `#101211` com halo âmbar) |
| `casco-id-whatsapp.svg` | Vetorial | Matriz vetorial do avatar com fundo escuro |
| `casco-id-simbolo-transparente-2048.png` | `2048 × 2048 px` | **Símbolo isolado sem fundo** para propostas PDF, Invoice Ninja, assinatura de e-mail, TeamViewer QuickSupport e ícones |
| `casco-id-simbolo.svg` | Vetorial | Matriz vetorial pura do símbolo sem fundo (escala infinita) |
| `casco-id-logo-horizontal-2400x640.png` | `2400 × 640 px` | Cabeçalho escuro com símbolo + `Casco Digital` |
| `casco-id-logo-horizontal-transparente-2400x640.png` | `2400 × 640 px` | Símbolo + `Casco Digital` em fundo transparente para aplicar sobre fundos escuros |
| `casco-id-escultura-2400x1960.png` | `2400 × 1960 px` | Escultura 3D do casco em vidro fumê e âmbar em alta resolução (PNG transparente) |
| `casco.webp` | `1200 × 980 px` | Versão otimizada WebP (112 KB) usada no hero do site |
| `casco-id-og-1200x630.jpg` | `1200 × 630 px` | Card de compartilhamento (OpenGraph / WhatsApp / LinkedIn) |
| `favicon.ico` / `apple-touch-icon.png` / `casco-id-icon-512.png` | `16–512 px` | Ícones de aba do navegador e atalho de celular |
| `Inter.woff2` / `vidro.css` / `render_casco.py` | Código & Fonte | Fonte variável subsetada, folha de estilo base e gerador procedural 3D da escultura |
