# cascodigital-site-2026

Source of the Casco Digital company website and its remote-support page: static, dependency-free HTML/CSS/JS for a Brazilian IT managed services provider.

![License](https://img.shields.io/badge/license-MIT%20%28code%29-blue) ![HTML5](https://img.shields.io/badge/HTML5-CSS3-E34F26) ![Status](https://img.shields.io/badge/status-active-green)

![Social preview](site/assets/og-image.jpg)

## Overview

A small business site needs to load fast on mobile, rank for a narrow set of services and turn visits
into WhatsApp conversations, without a CMS or build pipeline to maintain. This repo holds two
hand-written static sites in Brazilian Portuguese: the main website (Microsoft 365 migration and
IT support services, plus a free diagnostics page) and a support page where existing customers
download the remote-assistance agent. Each one is deployed to a different host.

## Features

- Delivers single-file, responsive pages with no framework, no bundler and no runtime dependencies.
- Runs two client-side tools on `/diagnostico`: an e-mail domain audit (SPF, DMARC and MX lookups through Cloudflare DNS-over-HTTPS) and a browser-based PC check (CPU, RAM, disk and GPU via WebGL).
- Turns the contact form and service rows into pre-filled WhatsApp messages instead of sending e-mail from a backend.
- Tracks `whatsapp_click`, `generate_lead`, `agent_download`, `tool_used` and `contact_click` events through a small `dataLayer` script consumed by Google Tag Manager (GA4 and Google Ads).
- Includes the exported GTM container (`gtm-casco.json`) so tags, triggers and variables are versioned with the site.
- Ships SEO basics: canonical URLs, Open Graph tags, JSON-LD, `sitemap.xml`, `robots.txt` and a real `404.html`.
- Uses WebP images and Latin-subset woff2 fonts (1.73 MB of TTF reduced to 105 KB).

## How it works

```
site/      --(wrangler pages deploy)-->  Cloudflare Pages  -->  cascodigital.com.br
suporte/   --(rsync)----------------->  nginx container   -->  suporte.cascodigital.com.br

browser --click/submit--> assets/track.js --dataLayer--> GTM --> GA4 / Google Ads
```

- `site/` is published to Cloudflare Pages with `wrangler`; the Pages project is not connected to Git builds. The apex and `www` reach Pages through CNAME records.
- `suporte/` is served by an nginx container on a separate host. The remote-support agent (`suporte_casco.exe`, a customized TeamViewer QuickSupport of about 37 MB) is generated in the TeamViewer console and is not versioned.
- Without a `404.html`, Cloudflare Pages answers any unknown path with the home page and HTTP 200 (a soft 404), so the repo ships one.
- Pages redirects `/page.html` to `/page` with a 308, so internal links, `canonical` tags and `sitemap.xml` all use the extension-less form.

## Requirements

- Any static web server for local preview (for example `python3 -m http.server`)
- Node.js 22+ and `wrangler` (run through `npx`) to deploy `site/`
- A Cloudflare API token with Pages edit permission and the account ID
- SSH/rsync access to the host serving `suporte/`

## Quick start

1. Clone the repo:

   ```bash
   git clone https://github.com/cascodigital/cascodigital-site-2026
   cd cascodigital-site-2026
   ```

2. Serve the main site locally and open it in a browser:

   ```bash
   python3 -m http.server 8000 --directory site
   # open http://localhost:8000/
   ```

## Configuration

| Variable / key | Required | Default | Description |
|---|---|---|---|
| `CLOUDFLARE_API_TOKEN` | Yes (deploy) | | API token with Cloudflare Pages edit permission |
| `CLOUDFLARE_ACCOUNT_ID` | Yes (deploy) | | Cloudflare account ID |
| `--project-name` | Yes (deploy) | `site-casco-digital` | Cloudflare Pages project |
| GTM container ID | Yes | `GTM-PDG8MNZW` | Hardcoded in the GTM snippet of each page in `site/` |

## Usage

**Deploy `site/` to Cloudflare Pages:**

```bash
CLOUDFLARE_API_TOKEN=<token> CLOUDFLARE_ACCOUNT_ID=<account-id> \
  npx wrangler pages deploy site --project-name=site-casco-digital
```

**Deploy `suporte/` to the support host:**

```bash
rsync -a --chmod=F644 suporte/ <support-host>:<web-root>/
```

`--chmod=F644` matters: nginx in the container reads files as a different user, and a file with mode
`700` returns 403 at the origin.

| Path | What it is |
|---|---|
| `site/index.html` | Main single-page site (services, contact form, footer) |
| `site/diagnostico.html` | E-mail domain audit and PC check tools |
| `site/404.html` | Not-found page |
| `site/assets/track.js` | `dataLayer` event tracking used by GTM |
| `suporte/index.html` | Remote-support page with the agent download |
| `gtm-casco.json` | Google Tag Manager container export (import in GTM to restore) |

## Limitations

- Site content is in Brazilian Portuguese only; there is no localization layer.
- The contact form has no backend: it opens WhatsApp with the message pre-filled, so leads depend on the visitor sending it.
- The PC check measures what a browser can see (for example `navigator.deviceMemory` is capped and coarse), so results are indicative only.
- `suporte/` links to an agent binary that is not in the repo; the download returns 404 until it is placed on the host.
- Deployments are manual; there is no CI.

## License

Code: MIT. Site content and brand assets © Casco Digital, all rights reserved. See [LICENSE](LICENSE).
