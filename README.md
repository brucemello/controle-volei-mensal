# 🏐 Vôlei – Cobrança Mensal

App (PWA) para controlar a mensalidade da quadra: jogadores fixos, avulsos, valor por pessoa, mensagem pronta para o WhatsApp e quem já pagou.

- **App:** https://brucemello.github.io/controle-volei-mensal/ (instala no iPhone: Compartilhar › Adicionar à Tela de Início)
- **Servidor/API:** Google Apps Script ligado à planilha (pasta `src/`)
- **Base de dados:** a própria planilha (abas Config, Jogadores, Avulsos, Cobrancas)

## Estrutura
| Pasta | O quê |
|---|---|
| `src/` | Apps Script: `Code.gs` (regras, cálculo, rotina diária), `Api.gs` (API + login por código), `Index.html` (telas) |
| `web/` | Casca do PWA: login, service worker, manifesto, ícones |
| `scripts/build-web.sh` | Junta `src/Index.html` + `web/` em `build/web` |
| `.github/workflows/deploy.yml` | Push na `main` → `clasp push` + implantação + GitHub Pages |

## Configuração (uma vez)
1. Na planilha: Extensões › Apps Script › rode **setup** (cria abas e o gatilho diário das 9h).
2. Implantar › Nova implantação › **App da Web** — Executar como: *Eu* · Acesso: *Qualquer pessoa*.
3. No GitHub, Settings › Secrets and variables › Actions › **Variables**:
   - `DEPLOYMENT_ID` = ID da implantação (mantém o mesmo link a cada deploy)
   - `API_URL` = link `/exec` da implantação
4. Settings › **Pages** › Source: **GitHub Actions**.

## Segurança
O link `/exec` é público, mas só responde a quem entra com o código de 6 dígitos enviado por e-mail.
Têm acesso: o dono da planilha + os e-mails da config `emailsAcesso`.

## Cálculo
`valor por fixo = (quadra − total dos avulsos do mês) ÷ fixos ativos` (arredondado para cima; a sobra fica para o caixa).

## Automático
- **Dia 9** (vencimento − 3): gera a cobrança e manda e-mail com o botão "Enviar no WhatsApp".
- **Dia 12 e a cada 2 dias**: e-mail com quem não pagou e links para cobrar cada um.
