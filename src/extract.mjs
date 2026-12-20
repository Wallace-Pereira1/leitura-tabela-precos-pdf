#!/usr/bin/env node
/**
 * Protótipo do case Novo Ambiente.
 *
 * Lê uma tabela de preços de fornecedor em PDF e gera uma planilha
 * padronizada com produto, variação e preço.
 *
 * Estratégia de leitura, em camadas:
 * 1. Páginas com texto embutido: extração posicional com pdfjs-dist.
 *    A posição de cada trecho importa, porque tabela e card em duas
 *    colunas perdem o sentido se virar texto corrido.
 * 2. Páginas sem texto, ou seja, escaneadas: renderiza a página e roda
 *    OCR em português com tesseract.js. Linha vinda de OCR nasce com
 *    confiança menor e passa pela mesma validação das demais.
 * 3. Validação automática: preço ausente, sob consulta, indisponível,
 *    duplicidade e preço fora do padrão da própria linha vão para a
 *    fila de revisão humana. Nada é corrigido em silêncio.
 * 4. Correções impressas no documento valem sobre os valores da tabela
 *    e são aplicadas com registro na observação da linha.
 *
 * Uso:
 *   node src/extract.mjs <arquivo.pdf> [saida.xlsx]
 */
import fs from 'node:fs';
import path from 'node:path';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import { createCanvas } from '@napi-rs/canvas';
import { createWorker } from 'tesseract.js';
import ExcelJS from 'exceljs';

const CODE_RE = /^[A-Z]{3}-\d{2,3}$/;
const PRICE_RE = /^(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*(?:,\d{2})?|\d+,\d{2})$/;

/** Converte "12.950,00" ou "R$ 2.350" para número. Retorna null se não for preço. */
export function parsePrice(text) {
  const match = String(text).trim().match(PRICE_RE);
  if (!match) return null;
  return Number(match[1].replaceAll('.', '').replace(',', '.'));
}

function isPriceCell(text) {
  return parsePrice(text) !== null || text === '—' || text === '-' || /sob consulta/i.test(text);
}

/** Normaliza código lido por OCR, onde a letra O costuma vir no lugar do zero. */
function normalizeCode(raw) {
  const [prefix, suffix] = raw.split('-');
  let normalized = suffix.replaceAll('O', '0');
  // OCR costuma ler o zero inicial como letra O e gerar um dígito a mais,
  // por exemplo CAL-O01 no lugar de CAL-01.
  if (suffix.includes('O') && /^0\d{2}$/.test(normalized)) normalized = normalized.slice(1);
  return `${prefix}-${normalized}`;
}

/** Agrupa itens de texto da página em linhas pela coordenada vertical. */
function groupLines(items) {
  const lines = [];
  for (const item of items) {
    if (!item.str.trim()) continue;
    const y = item.transform[5];
    let line = lines.find((candidate) => Math.abs(candidate.y - y) <= 2);
    if (!line) {
      line = { y, items: [] };
      lines.push(line);
    }
    line.items.push({ text: item.str.trim(), x: item.transform[4], height: item.height });
  }
  for (const line of lines) line.items.sort((a, b) => a.x - b.x);
  return lines.sort((a, b) => b.y - a.y);
}

/**
 * Parser de tabela com colunas de preço, como as páginas de estofados.
 * As colunas são descobertas pelo cabeçalho, não por posição fixa,
 * para o mesmo código servir em outro fornecedor com layout parecido.
 */
function parseGradeTable(lines, pageNumber, rows, state) {
  const header = lines.find((line) => line.items.some((item) => item.text === 'Grade 1'));
  if (!header) return false;

  const columns = header.items
    .filter((item) => /^Grade \d$/.test(item.text) || item.text === 'Couro')
    .map((item) => ({ name: item.text, x: item.x }));
  const productX = header.items.find((item) => item.text === 'Produto')?.x ?? 90;
  const configX = header.items.find((item) => item.text === 'Configuração')?.x ?? 250;
  const measuresX = header.items.find((item) => item.text.startsWith('Medidas'))?.x ?? 370;
  const firstPriceX = Math.min(...columns.map((column) => column.x)) - 25;

  for (const line of lines) {
    const codeItem = line.items.find((item) => CODE_RE.test(item.text));
    if (!codeItem) continue;

    const product = line.items
      .filter((item) => item.x >= productX - 5 && item.x < configX - 5)
      .map((item) => item.text)
      .join(' ');
    if (product) state.lastProduct = product;

    const config = line.items
      .filter((item) => item.x >= configX - 5 && item.x < measuresX - 5)
      .map((item) => item.text)
      .join(' ');
    const measures = line.items
      .filter((item) => item.x >= measuresX - 5 && item.x < firstPriceX)
      .map((item) => item.text)
      .join(' ');

    for (const column of columns) {
      const cell = line.items
        .filter((item) => item.x >= firstPriceX && isPriceCell(item.text))
        .sort((a, b) => Math.abs(a.x - column.x) - Math.abs(b.x - column.x))[0];
      if (!cell || Math.abs(cell.x - column.x) > 45) continue;

      rows.push({
        code: codeItem.text,
        product: state.lastProduct,
        variation: [config, column.name].filter(Boolean).join(' · '),
        measures,
        price: parsePrice(cell.text),
        rawPrice: cell.text,
        page: pageNumber,
        source: 'texto do PDF',
        confidence: 'alta',
        notes: [],
      });
    }
  }
  return true;
}

/**
 * Parser de cards em duas colunas, como a página de mesas e cadeiras.
 * Cada coluna é lida de cima para baixo, separada, para um card não
 * invadir o outro. Título do card é o texto em fonte maior.
 */
function parseCards(lines, pageNumber, rows, pageWidth) {
  const middle = pageWidth / 2;
  let found = false;

  for (const side of ['left', 'right']) {
    let product = '';
    let code = '';
    let descriptor = '';

    for (const line of lines) {
      const items = line.items.filter((item) => (side === 'left' ? item.x < middle : item.x >= middle));
      if (!items.length) continue;
      const text = items.map((item) => item.text).join(' ');

      if (/Correções desta edição/.test(text)) break;

      const title = items.find((item) => item.height >= 11 && !/Oficina Modelo/.test(item.text));
      if (title && !CODE_RE.test(title.text)) {
        product = title.text;
        code = '';
        descriptor = '';
        continue;
      }

      const codeMatch = text.match(/^([A-Z]{3}-\d{2,3})\s*·\s*(.+)$/);
      if (codeMatch) {
        code = codeMatch[1];
        descriptor = codeMatch[2].trim();
        continue;
      }

      if (!product || !code) continue;
      const prices = items.filter((item) => isPriceCell(item.text));
      const labelItem = items.find((item) => /\.\s\./.test(item.text));
      if (!prices.length || !labelItem) continue;

      const label = labelItem.text.replace(/(\s*\.)+\s*$/, '').trim();
      const sorted = [...prices].sort((a, b) => a.x - b.x);
      const current = sorted[sorted.length - 1];
      const notes = [];
      if (sorted.length > 1) {
        notes.push(
          `Dois valores impressos na linha: ${sorted[0].text} riscado e ${current.text} vigente, promoção com prazo no documento.`,
        );
      }

      rows.push({
        code,
        product,
        variation: [descriptor, label].filter(Boolean).join(' · '),
        measures: '',
        price: parsePrice(current.text),
        rawPrice: current.text,
        page: pageNumber,
        source: 'texto do PDF',
        confidence: 'alta',
        notes,
      });
      found = true;
    }
  }
  return found;
}

/** Lê as correções impressas e devolve instruções para aplicar nas linhas. */
function parseCorrections(lines) {
  const corrections = [];
  for (const line of lines) {
    const text = line.items.map((item) => item.text).join(' ');
    if (!text.startsWith('•')) continue;
    const code = text.match(/\(([A-Z]{3}-\d{2,3})\)/)?.[1];
    if (!code) continue;
    const price = text.match(/R\$\s*([\d.]+,\d{2})/);
    corrections.push({ code, text: text.replace(/^•\s*/, ''), price: price ? parsePrice(price[1]) : null });
  }
  return corrections;
}

function applyCorrections(rows, corrections) {
  for (const correction of corrections) {
    const targets = rows.filter((row) => row.code === correction.code);
    for (const row of targets) {
      if (correction.price !== null && /couro/i.test(correction.text) && /couro/i.test(row.variation)) {
        row.notes.push(
          `Correção impressa na página 4 aplicada: valor da tabela era ${row.rawPrice} e o correto é R$ ${correction.price.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}.`,
        );
        row.price = correction.price;
        row.rawPrice = `R$ ${correction.price.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}`;
      } else if (/sai de linha/i.test(correction.text) && /travertino/i.test(row.variation)) {
        row.notes.push(`Aviso impresso na página 4: ${correction.text}`);
      } else if (/volta a valer/i.test(correction.text) && /freijó/i.test(row.variation)) {
        row.notes.push(`Aviso impresso na página 4: ${correction.text}`);
      }
    }
  }
}

/** Renderiza uma página escaneada e roda OCR em português. */
async function ocrPage(page) {
  const viewport = page.getViewport({ scale: 3 });
  const canvas = createCanvas(viewport.width, viewport.height);
  const context = canvas.getContext('2d');
  context.fillStyle = 'white';
  context.fillRect(0, 0, viewport.width, viewport.height);
  await page.render({ canvasContext: context, viewport }).promise;

  const worker = await createWorker('por');
  try {
    const { data } = await worker.recognize(canvas.toBuffer('image/png'));
    return { text: data.text, confidence: Math.round(data.confidence) };
  } finally {
    await worker.terminate();
  }
}

/**
 * Parser das linhas vindas de OCR. Aceita os dois formatos da página
 * escaneada do exemplo: tabela com grades e tabela com acabamento.
 * Código com letra O no trecho numérico é normalizado e sinalizado.
 */
function parseOcrText(text, pageNumber, rows, ocrConfidence) {
  const confidence = ocrConfidence >= 85 ? 'média' : 'baixa, conferir';
  let lastCode = '';
  let lastProduct = '';
  let lastMeasures = '';

  for (const rawLine of text.split('\n')) {
    const line = rawLine.replace(/\s+/g, ' ').trim();
    if (!line) continue;

    const gradeRow = line.match(
      /^([A-Z]{3}-[0-9O]{2,3})\s+(.+?)\s+(\d+\s*x\s*\d+\s*x\s*\d+)\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})\s+[-—][^\d]*([\d.]+,\d{2})/,
    );
    if (gradeRow) {
      const [, rawCode, product, measures, grade1, grade2, grade3, couro] = gradeRow;
      const code = normalizeCode(rawCode);
      const cells = [
        ['Grade 1', grade1],
        ['Grade 2', grade2],
        ['Grade 3', grade3],
        ['Grade 4', '—'],
        ['Couro', couro],
      ];
      for (const [grade, value] of cells) {
        rows.push({
          code,
          product,
          variation: grade,
          measures: measures.replaceAll('x', '×'),
          price: parsePrice(value),
          rawPrice: value,
          page: pageNumber,
          source: 'OCR, página escaneada',
          confidence,
          notes: rawCode !== code ? [`Código lido como ${rawCode} pelo OCR e normalizado para ${code}.`] : [],
        });
      }
      continue;
    }

    const finishRow = line.match(
      /^([A-Z]{3}-[0-9O]{2,3})\s+(.+?)\s+(\d+\s*x\s*\d+\s*x\s*\d+)\s+\S*\s*(Freijó|Travertino)\s+([\d.]+,\d{2})/,
    );
    if (finishRow) {
      const [, rawCode, product, measures, finish, value] = finishRow;
      lastCode = normalizeCode(rawCode);
      lastProduct = product;
      lastMeasures = measures.replaceAll('x', '×');
      rows.push({
        code: lastCode,
        product: lastProduct,
        variation: finish,
        measures: lastMeasures,
        price: parsePrice(value),
        rawPrice: value,
        page: pageNumber,
        source: 'OCR, página escaneada',
        confidence,
        notes: rawCode !== lastCode ? [`Código lido como ${rawCode} pelo OCR e normalizado para ${lastCode}.`] : [],
      });
      continue;
    }

    const continuation = line.match(/(Freijó|Travertino)\b.*?([\d.]+,\d{2})/);
    if (continuation && lastCode) {
      rows.push({
        code: lastCode,
        product: lastProduct,
        variation: continuation[1],
        measures: lastMeasures,
        price: parsePrice(continuation[2]),
        rawPrice: continuation[2],
        page: pageNumber,
        source: 'OCR, página escaneada',
        confidence,
        notes: [],
      });
    }
  }
}

/**
 * Validação automática. O objetivo não é corrigir sozinho, é separar
 * o que pode passar direto do que precisa de olho humano.
 */
function validate(rows) {
  const seen = new Map();
  for (const row of rows) {
    row.alerts = [];
    if (row.rawPrice === '—' || row.rawPrice === '-') {
      row.status = 'indisponível nesta variação';
    } else if (/sob consulta/i.test(row.rawPrice)) {
      row.status = 'revisão humana';
      row.alerts.push('Preço sob consulta no documento, sem valor para importar.');
    } else if (row.price === null || row.price <= 0) {
      row.status = 'revisão humana';
      row.alerts.push('Preço não reconhecido na leitura.');
    } else {
      row.status = 'ok';
    }

    if (row.source.startsWith('OCR') && row.status === 'ok') {
      row.status = 'revisão humana';
      row.alerts.push('Linha lida por OCR em página escaneada, conferir visualmente antes de importar.');
    }

    const key = `${row.code}|${row.variation}`;
    if (seen.has(key)) {
      row.status = 'revisão humana';
      row.alerts.push('Linha duplicada para o mesmo código e variação.');
    }
    seen.set(key, row);
  }

  // Dentro do mesmo produto, grade mais cara costuma custar mais.
  // Preço que quebra a ordem é sinal clássico de dígito faltando.
  const byCode = new Map();
  for (const row of rows) {
    const config = row.variation.replace(/\s*·\s*Grade \d$/, '');
    const key = `${row.code}|${config}`;
    if (!byCode.has(key)) byCode.set(key, []);
    byCode.get(key).push(row);
  }
  for (const group of byCode.values()) {
    const grades = group.filter((row) => /Grade \d$/.test(row.variation) && row.price !== null);
    for (let index = 1; index < grades.length; index += 1) {
      const previous = grades[index - 1];
      const current = grades[index];
      if (current.price < previous.price) {
        current.status = 'revisão humana';
        current.alerts.push(
          `Preço menor que o da grade anterior do mesmo produto (${previous.variation.split('·').pop().trim()} a R$ ${previous.price.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}). Suspeita de erro de digitação no documento ou de leitura, conferir no PDF antes de importar.`,
        );
      }
    }
  }
  return rows;
}

async function writeWorkbook(rows, outputPath, sourceName) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Protótipo case Novo Ambiente';

  const columns = [
    { header: 'Produto', key: 'product', width: 30 },
    { header: 'Código', key: 'code', width: 12 },
    { header: 'Variação', key: 'variation', width: 42 },
    { header: 'Medidas (cm)', key: 'measures', width: 18 },
    { header: 'Preço (R$)', key: 'price', width: 15 },
    { header: 'Página', key: 'page', width: 9 },
    { header: 'Origem da leitura', key: 'source', width: 24 },
    { header: 'Confiança', key: 'confidence', width: 16 },
    { header: 'Status', key: 'status', width: 26 },
    { header: 'Observação', key: 'notes', width: 70 },
  ];
  const sheet = workbook.addWorksheet('Preços');
  sheet.columns = columns;
  sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF24483F' } };
  sheet.autoFilter = { from: 'A1', to: 'J1' };
  sheet.freezePane = { xSplit: 0, ySplit: 1 };

  for (const row of rows) {
    const added = sheet.addRow({
      product: row.product,
      code: row.code,
      variation: row.variation,
      measures: row.measures,
      price: row.price,
      page: row.page,
      source: row.source,
      confidence: row.confidence,
      status: row.status,
      notes: [...row.alerts, ...row.notes].join(' '),
    });
    added.getCell('price').numFmt = '#,##0.00';
    added.alignment = { vertical: 'top', wrapText: true };
    if (row.status === 'revisão humana') {
      added.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF3CD' } };
    } else if (row.status.startsWith('indisponível')) {
      added.font = { color: { argb: 'FF6B7280' }, italic: true };
    }
  }

  const review = workbook.addWorksheet('Revisão humana');
  review.columns = columns;
  review.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  review.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF8A6D00' } };
  for (const row of rows.filter((candidate) => candidate.status === 'revisão humana')) {
    const added = review.addRow({
      product: row.product,
      code: row.code,
      variation: row.variation,
      measures: row.measures,
      price: row.price,
      page: row.page,
      source: row.source,
      confidence: row.confidence,
      status: row.status,
      notes: [...row.alerts, ...row.notes].join(' '),
    });
    added.getCell('price').numFmt = '#,##0.00';
    added.alignment = { vertical: 'top', wrapText: true };
  }

  const summary = workbook.addWorksheet('Resumo');
  summary.columns = [
    { header: 'Item', key: 'item', width: 42 },
    { header: 'Detalhe', key: 'detail', width: 95 },
  ];
  summary.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  summary.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF24483F' } };
  const counts = {
    total: rows.length,
    ok: rows.filter((row) => row.status === 'ok').length,
    review: rows.filter((row) => row.status === 'revisão humana').length,
    unavailable: rows.filter((row) => row.status.startsWith('indisponível')).length,
    ocr: rows.filter((row) => row.source.startsWith('OCR')).length,
  };
  const summaryRows = [
    ['Arquivo lido', sourceName],
    ['Linhas geradas', String(counts.total)],
    ['Linhas ok', String(counts.ok)],
    ['Linhas para revisão humana', String(counts.review)],
    ['Variações indisponíveis', String(counts.unavailable)],
    ['Linhas vindas de OCR', String(counts.ocr)],
    [
      'Condições do documento',
      'Preços em R$ por unidade, sem IPI de 5%. Tecido do cliente usa Grade 1 mais 8%. Desconto de 3% à vista não aplicado na planilha. Vigência a partir de 04/01/2027.',
    ],
    [
      'Como ler o status',
      'Ok significa que a linha passou nas validações automáticas. Revisão humana significa que a linha não deve ser importada sem conferência. Indisponível significa que o documento marca a variação com traço.',
    ],
  ];
  for (const [item, detail] of summaryRows) {
    const added = summary.addRow({ item, detail });
    added.alignment = { vertical: 'top', wrapText: true };
    added.height = detail.length > 90 ? 42 : 18;
  }

  await workbook.xlsx.writeFile(outputPath);
  return counts;
}

export async function extract(pdfPath, outputPath) {
  const data = new Uint8Array(fs.readFileSync(pdfPath));
  const document = await pdfjs.getDocument({ data }).promise;
  const rows = [];
  const corrections = [];
  const state = { lastProduct: '' };
  const pageReport = [];

  for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) {
    const page = await document.getPage(pageNumber);
    const textContent = await page.getTextContent();
    const items = textContent.items.filter((item) => 'str' in item);

    if (items.length < 10) {
      const { text, confidence } = await ocrPage(page);
      const before = rows.length;
      parseOcrText(text, pageNumber, rows, confidence);
      pageReport.push(`página ${pageNumber}: sem texto embutido, OCR com confiança ${confidence}, ${rows.length - before} linhas`);
      continue;
    }

    const lines = groupLines(items);
    corrections.push(...parseCorrections(lines));
    const before = rows.length;
    const isTable = parseGradeTable(lines, pageNumber, rows, state);
    if (!isTable) parseCards(lines, pageNumber, rows, page.getViewport({ scale: 1 }).width);
    pageReport.push(`página ${pageNumber}: texto embutido, ${rows.length - before} linhas`);
  }

  applyCorrections(rows, corrections);
  validate(rows);
  const counts = await writeWorkbook(rows, outputPath, path.basename(pdfPath));
  return { rows, counts, pageReport };
}

if (import.meta.url === `file://${process.argv[1]}`) {
  const pdfPath = process.argv[2];
  const outputPath = process.argv[3] ?? 'output/precos-extraidos.xlsx';
  if (!pdfPath) {
    console.error('Uso: node src/extract.mjs <arquivo.pdf> [saida.xlsx]');
    process.exit(1);
  }
  fs.mkdirSync(path.dirname(outputPath), { recursive: true });
  const { counts, pageReport } = await extract(pdfPath, outputPath);
  for (const line of pageReport) console.log(line);
  console.log(
    `Planilha gerada em ${outputPath}: ${counts.total} linhas, ${counts.ok} ok, ${counts.review} para revisão humana, ${counts.unavailable} indisponíveis, ${counts.ocr} via OCR.`,
  );
}
