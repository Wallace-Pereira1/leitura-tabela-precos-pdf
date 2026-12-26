# Leitura de tabela de preços em PDF

Protótipo de automação para ler tabelas de preços de fornecedores em PDF e gerar uma planilha padronizada, com revisão humana das exceções.

O protótipo lê o PDF de exemplo, uma tabela de preços fictícia de 5 páginas, e gera uma planilha padronizada com produto, código, variação, medidas, preço, página de origem, origem da leitura, confiança, status e observação.

## Como rodar

Pré-requisito: Node.js 20 ou mais novo.

```bash
npm install
npm run extract
```

Isso lê `Case_IA_Tabela_de_Precos_Exemplo.pdf` e gera `output/precos-extraidos.xlsx`.

Para outro arquivo:

```bash
node src/extract.mjs caminho/do/arquivo.pdf caminho/da/saida.xlsx
```

Na primeira execução com página escaneada, o OCR baixa o modelo de português e guarda `por.traineddata` na pasta do projeto.

## Como funciona

A leitura é em camadas, porque fornecedor real não manda um formato só:

1. **Página com texto embutido:** extração posicional com `pdfjs-dist`. A posição de cada trecho importa. Tabela com colunas de grade e card em duas colunas viram bagunça se forem lidos como texto corrido, então o parser descobre as colunas pelo cabeçalho e lê cada coluna do card separada.
2. **Página sem texto, escaneada:** a página é renderizada com `@napi-rs/canvas` e lida com OCR em português, `tesseract.js`. No PDF de exemplo, a página 5 é imagem inclinada e com ruído, e é justamente a que testa esse caminho. Linha vinda de OCR nasce marcada para revisão humana.
3. **Correções impressas no documento:** o bloco de correções da página 4 é lido e aplicado sobre os valores da tabela, com registro na observação da linha. Aviso de saída de linha e de fim de promoção também entra como observação, sem apagar a linha.
4. **Validação automática:** preço sob consulta, preço não reconhecido, duplicidade e preço que quebra a ordem das grades do mesmo produto vão para a fila de revisão humana. Variação marcada com traço no documento entra como indisponível, sem preço inventado.
5. **Planilha:** gerada com `exceljs`, com três abas. `Preços` tem todas as linhas, `Revisão humana` tem só a fila de exceção e `Resumo` tem contagens e as condições do documento.

## Resultado no PDF de exemplo

- 104 linhas geradas: 45 da página 2, 30 da página 3, 22 da página 4 e 7 da página 5 via OCR.
- 93 linhas ok, 9 para revisão humana e 2 variações indisponíveis.
- A fila de revisão pegou o que tinha que pegar: o Sofá Jatobá 3 lugares em Grade 2 está impresso a R$ 1.389,00, abaixo da Grade 1 a R$ 12.950,00, o que cheira a dígito faltando no documento. O protótipo não corrige sozinho, ele sinaliza.
- A correção impressa da Poltrona Cambará em couro foi aplicada: R$ 7.940,00 no lugar dos R$ 7.490,00 da tabela, com a troca registrada na observação.
- A promoção da Banqueta Alecrim foi lida pelo valor vigente, R$ 1.390,00, com o valor riscado e o prazo registrados.
- Dois preços sob consulta ficaram sem valor e na fila de revisão, em vez de entrarem zerados.

## Decisões

- **Nada é corrigido em silêncio.** Automação que inventa preço é pior que digitação manual, porque o erro entra com cara de certo. Exceção vai para humano com o motivo escrito.
- **Preço guarda a origem.** Página, origem da leitura e observação acompanham cada linha, para dar para auditar de onde cada valor veio.
- **OCR não é tratado como verdade.** Confiança da página escaneada foi 79, então toda linha de OCR pede conferência visual antes de importar. Em produção, essa etapa pode trocar o OCR clássico por um modelo de visão, mantendo a mesma fila de exceção.
- **Parser por posição, não por fornecedor.** Colunas vêm do cabeçalho e cards são lidos por coluna. Um fornecedor novo com layout parecido tende a funcionar, e um layout muito diferente cai na revisão em vez de gerar dado errado.

## Limitações honestas

- O parser de OCR cobre os dois formatos da página escaneada do exemplo. Tabela escaneada com outro desenho pode precisar de ajuste ou de modelo de visão.
- A validação de ordem de grades é uma regra do negócio de móveis estofados. Em outro catálogo, a regra equivalente precisa ser combinada no discovery.
- O protótipo gera planilha. A escrita no ERP, a fila de revisão com tela própria e o disparo por e-mail ou pasta monitorada são o desenho de produção descrito na apresentação, ainda não implementados aqui.
- Condições comerciais da página 1, como IPI de 5% fora do preço e tecido do cliente a Grade 1 mais 8%, são registradas no resumo e não aplicadas nos valores, porque aplicar ou não é decisão do processo, não da leitura.

## Ferramentas usadas

Node.js, `pdfjs-dist` para leitura posicional do PDF, `tesseract.js` para OCR em português, `@napi-rs/canvas` para renderizar a página escaneada e `exceljs` para gerar a planilha. O protótipo foi montado com apoio de assistente de IA, e revisado linha a linha contra o PDF de exemplo.
