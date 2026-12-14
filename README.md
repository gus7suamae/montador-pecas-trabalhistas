# Gerador de Peças Trabalhistas · G.Freire Advogados

Site estático que monta peças trabalhistas a partir do **relato do caso**, dos **documentos do cliente** e do **minutário do escritório**.

> O endereço do site (`index.html`) abre o gerador dentro do Claude, que usa a assinatura do escritório e não precisa de chave de API.
> A versão abaixo, que roda no próprio site com chave de API, fica em `gerador-api.html`.

## Como funciona

1. Na primeira visita, escolha a pasta do minutário (`PEÇAS\Trabalhista`). As peças `.docx` são lidas **só no navegador** e viram o banco de tópicos (cada subpasta é um tipo de peça; a pasta `Claude outputs` é ignorada). O banco fica guardado no navegador; use **Atualizar banco** quando o minutário mudar.
2. Informe a **chave da API do Claude** (criada em console.anthropic.com → API Keys). Ela fica salva apenas neste navegador.
3. Escolha o tipo de peça, cole o relato e envie os documentos (PDF, imagens, DOCX, TXT). Os documentos são lidos, classificados e resumidos; dá para baixar a pasta organizada em `.zip` com índice.
4. **Gerar rascunho:** o Claude escolhe tópicos do banco e troca os fatos do caso antigo pelos do caso novo. O texto é editável na tela; o `.docx` sai no timbrado do escritório.

## Travas

- Só tópicos e textos do minutário. O texto jurídico (fundamentos, artigos, súmulas, citações) é mantido palavra por palavra.
- Nenhuma lei, súmula, OJ, tema ou julgado novo: toda citação que não está no modelo de origem fica **em vermelho** para conferência.
- Fato que falta vira **[VERIFICAR: …]** em amarelo.
- Julgados do modelo viram `(JUNTAR JURISPRUDÊNCIA SOBRE O TEMA …)` (há opção para manter os do minutário).

## Privacidade

- Este repositório contém apenas o programa: nenhuma peça, nome de cliente ou dado de processo.
- O minutário é lido localmente. Para redigir, o relato, os dados dos documentos e os trechos escolhidos do minutário são enviados à API da Anthropic.

## Desenvolvimento

HTML + JavaScript puro, sem build. `index.html` é gerado; a extração do banco está em `js/biblioteca.js`.
Bibliotecas por CDN: JSZip, mammoth, pdf.js e o SDK oficial da Anthropic (`@anthropic-ai/sdk`).
O montador manual anterior continua em `montador.html`.
