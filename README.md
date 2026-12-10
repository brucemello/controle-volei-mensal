# 🏐 Vôlei – Cobrança Mensal (Apps Script)

## Instalação (5 minutos)
1. Crie uma Planilha Google nova chamada **Vôlei – Cobrança**.
2. Menu **Extensões > Apps Script**.
3. Cole o conteúdo de `Code.gs` no arquivo `Código.gs`.
4. Clique em **+ > HTML**, nomeie `Index` e cole o `Index.html`.
5. (Opcional) Configurações do projeto > marque "Mostrar appsscript.json" e cole o `appsscript.json`.
6. Selecione a função **setup** e clique em **Executar** (autorize). Isso cria as abas e o gatilho diário das 9h.
7. **Implantar > Nova implantação > App da Web** → Executar como: *Eu* · Acesso: *Somente eu* → Implantar.
8. Abra o link no iPhone e use **Compartilhar > Adicionar à Tela de Início**.

## Uso
- **Jogadores**: cadastre os 10 fixos e os avulsos frequentes (com WhatsApp e DDD).
- **Avulsos**: lance cada avulso que jogou no mês (nome, data, valor, se já pagou).
- **Mês**: mostra o valor por fixo, a mensagem pronta para o grupo e a lista de quem pagou. Toque em ⏳/✅ para dar baixa e 💬 para cobrar a pessoa no privado.
- **Config**: valor da quadra, vencimento, dias de antecedência, chave PIX.

## Cálculo
`valor por fixo = (quadra − total dos avulsos do mês) ÷ fixos ativos` (arredondado para cima; a sobra fica para o caixa).

## Automático
- **Dia 9** (vencimento 12 − 3): gera a cobrança e manda um e-mail com o botão "Enviar no WhatsApp" já com a mensagem.
- **Dia 12 e a cada 2 dias depois**: e-mail com quem ainda não pagou e links para cobrar cada um no WhatsApp.

> O WhatsApp não permite que um app gratuito poste sozinho em grupo; por isso o envio é com 1 toque (a mensagem abre pronta e você escolhe o grupo).
