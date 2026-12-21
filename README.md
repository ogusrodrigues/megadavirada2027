# Bolão da Mega da Virada 2027

Site do bolão: volante de 60 dezenas, cotas de R$ 18, PIX, lista pública de apostadores e área do organizador.

- `index.html` — o site (GitHub Pages).
- `apps-script/Code.gs` — o servidor, que roda numa Planilha Google e guarda as apostas.

## Ligar o site à planilha (uma vez só)

1. Crie uma Planilha Google nova.
2. Em **Extensões > Apps Script**, apague o conteúdo e cole o arquivo `apps-script/Code.gs`. Salve.
3. **Implantar > Nova implantação > App da Web** — Executar como: *Eu* · Quem pode acessar: *Qualquer pessoa*. Autorize.
4. Copie a URL que termina em `/exec` e cole em `const API_URL=''` no `index.html`.

A senha do organizador fica só no Apps Script. E-mails e nomes completos só aparecem para quem entra com a senha.
Se mudar o `Code.gs`, faça **Implantar > Gerenciar implantações > Editar > Nova versão** para manter a mesma URL.

## Jogos e resultado

- Aba **Jogos**: os jogos que o organizador registra na área do organizador (aba "Jogos do bolão" do site).
- Aba **Resultado**: depois do sorteio, preencher `concurso`, `data`, `dezenas` (6 números) e, quando a Caixa divulgar o rateio, `premio_sena`, `premio_quina`, `premio_quadra` (valor por ganhador). O site confere os acertos de cada jogo sozinho.
