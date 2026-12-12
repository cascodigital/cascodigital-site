# Fonte do site 2027 (Vidro & Ambar)

`python3 build.py` gera `site/` e `suporte/` aqui dentro (ignorados pelo git). Publicar = copiar
para `../site` e `../suporte` (o `.exe` do suporte nao e versionado) e seguir o deploy do
`~/ai/config/site-casco.md`.

O build le o texto do site anterior em `~/ai/skills/skcas/site-versoes/6-migracao-365-no-ar-ate-2026-12-12`
(variavel `repo` no topo do `build.py`) e aplica `TEXT_FIXES`. O build nao gera o `suporte_casco.exe`:
o rsync pro .46 usa `--exclude '*.exe'` (o .46 ja tem o certo).
