# Montador de Peças Trabalhistas

Site estático que monta peças trabalhistas **exclusivamente com trechos do minutário do escritório**.

## Princípios

- **Nada é inventado.** O sistema não usa inteligência artificial e não redige texto. Todo parágrafo da peça final é copiado literalmente de uma peça do minutário (com a formatação original).
- **Leis e normas:** só aparecem as que já constam nos trechos escolhidos do minutário.
- **Jurisprudência:** parágrafos que parecem julgados (ementas, "Relator", "DEJT" etc.) são marcados automaticamente e, na peça gerada, viram o marcador
  `(JUNTAR JURISPRUDÊNCIA SOBRE O TEMA …)`, destacado em amarelo. A marcação pode ser revista parágrafo a parágrafo (botão ⚖), e é possível incluir o marcador ao final de qualquer tópico.
- O único texto que o sistema insere é: o marcador de jurisprudência, o marcador de imagem (`[IMAGEM DA PEÇA DE ORIGEM — INSERIR A PROVA DESTE CASO]`) e as substituições digitadas pelo próprio usuário.

## Privacidade

O minutário **não é enviado a lugar nenhum**. O site lê os arquivos `.docx` diretamente do computador, dentro do navegador (Chrome ou Edge). Este repositório contém apenas o programa — nenhuma peça, nome de cliente ou dado de processo.

## Como usar

1. Abra o site e clique em **Carregar minutário**; selecione a pasta `PEÇAS\Trabalhista`.
   Cada subpasta (ex.: `01. Petição Inicial`, `04. Contestação`) vira um tipo de peça. A pasta `Claude outputs` é ignorada.
2. Escolha o **tipo de peça** e a **peça-modelo** (base de formatação, cabeçalho, preâmbulo, pedidos e encerramento).
3. Na lista **Tópicos do minutário**, clique num tópico para ver todas as versões existentes; use **Adicionar à peça** ou **Usar esta versão (substituir)**.
   Para peças sem títulos (razões finais, manifestações), busque um termo e use **Buscar parágrafos avulsos**.
4. Na **Peça em montagem**, abra cada tópico para incluir/excluir parágrafos, reordenar (↑ ↓) ou remover (✕).
5. Em **Substituições**, troque os dados do caso-modelo pelos do novo caso (o botão *Listar dados do modelo* lista CPFs, CNPJs, processos etc. encontrados).
6. Clique em **Gerar .docx**. CPF, CNPJ, RG, CEP, nº de processo, datas e valores ficam destacados em amarelo para conferência; textos substituídos ficam em verde.

## Limitações conhecidas

- Imagens de peças que não são a peça-modelo viram marcador (as provas são de outro caso).
- Numeração automática de listas em trechos vindos de outras peças é removida (o texto é mantido).
- A divisão em tópicos usa os títulos em CAIXA ALTA das peças; títulos fora desse padrão ficam junto do tópico anterior.

## Desenvolvimento

HTML + JavaScript puro, sem build. Biblioteca: [JSZip](https://stuk.github.io/jszip/) (MIT), em `js/vendor/`.
Para rodar localmente: `python -m http.server` na pasta do projeto e abrir `http://localhost:8000`.
