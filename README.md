# Mais do que a Conta · Retrato do dinheiro

Página do formulário: https://maisdoqueaconta.github.io

## Onde mexer

| Quero mudar… | Arquivo |
|---|---|
| Texto de um bloco do Retrato (com o exemplo), abertura, parte 4 "Juntando as respostas" (J1 a J6), fechamento, assunto ou rodapé do e-mail | `textos/retrato.json` |
| Pergunta, opção, ajuda, botão ou mensagem de erro | `textos/perguntas.json` |
| Visual da página | `index.html` (só com a tech-automation) |
| Envio do e-mail e planilha | `apps-script/Codigo.gs` (cópia do que está colado na planilha) |

Os textos ficam entre aspas. Mude só o que está entre aspas e mantenha vírgulas e chaves no lugar. A página e o e-mail leem o mesmo arquivo: a mudança vale para os dois em até 10 minutos.

Nas perguntas, o que está entre `*asteriscos*` aparece em itálico no título.

A parte 4 sai das perguntas 6 e 8: em `juntando.por_situacao`, cada situação (S1 a S5) tem dois textos; o primeiro vale para quem marcou "Nenhuma" na pergunta 8, o segundo para as outras respostas.

**Atenção:** mudar o texto de uma opção das perguntas 6, 7 ou 8 muda a resposta gravada na planilha. A ordem das opções decide o bloco do Retrato (6 → S1 a S5, 7 → P1/P2, 8 → A1 a A4). Não troque a ordem.

## Links por rede

Para a planilha saber de onde veio cada resposta, use na bio:

- Instagram: `https://maisdoqueaconta.github.io/?origem=instagram`
- TikTok: `https://maisdoqueaconta.github.io/?origem=tiktok`
- YouTube: `https://maisdoqueaconta.github.io/?origem=youtube`
