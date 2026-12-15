// Pages advanced mode: o host antigo suporte.cascodigital.com.br (era o .46 pelo tunnel) vira redirect.
// Headers de seguranca vao aqui (o _headers nao vale para resposta de worker). Sem CSP de proposito.
const AGENT = 'https://static.cascodigital.com.br/suporte_casco.exe';
const SEC = {
  'Strict-Transport-Security': 'max-age=31536000; includeSubDomains',
  'X-Content-Type-Options': 'nosniff',
  'Referrer-Policy': 'strict-origin-when-cross-origin',
  'Permissions-Policy': 'camera=(), microphone=(), geolocation=()',
  'X-Frame-Options': 'SAMEORIGIN',
};
function withSec(res) {
  const r = new Response(res.body, res);
  for (const [k, v] of Object.entries(SEC)) r.headers.set(k, v);
  return r;
}
export default {
  async fetch(req, env) {
    const u = new URL(req.url);
    if (u.hostname === 'suporte.cascodigital.com.br') {
      const to = u.pathname.toLowerCase().endsWith('.exe') ? AGENT : 'https://cascodigital.com.br/suporte/';
      return withSec(Response.redirect(to, 301));
    }
    return withSec(await env.ASSETS.fetch(req));
  }
};
