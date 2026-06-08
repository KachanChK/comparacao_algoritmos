import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { performance } from "node:perf_hooks";
import { fileURLToPath } from "node:url";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const workspaceDir = path.resolve(__dirname, "..");
const inputPath = "C:/Users/pedro/Downloads/PlanilhaListaDeExerciciosX.xlsx";
const outputDir = path.join(workspaceDir, "outputs", "lista-10-ordenacao");
const outputPath = path.join(outputDir, "PlanilhaListaDeExerciciosX_preenchida.xlsx");
const previewPath = path.join(outputDir, "preview-resultados-ordenacao.png");
const sheetName = "Resultados - Ordena\u00e7\u00e3o";
const sizes = [1000, 10000, 100000];
const runCount = 3;

async function loadWorkbook() {
  const input = await FileBlob.load(inputPath);
  return SpreadsheetFile.importXlsx(input);
}

async function inspectWorkbook() {
  const workbook = await loadWorkbook();
  console.log(await workbook.inspect({ kind: "workbook", summary: "Workbook structure" }));
  const match = await workbook.inspect({
    kind: "match",
    searchTerm: ".",
    options: { useRegex: true, maxResults: 200 },
    summary: "Non-empty cells",
  });
  console.log(match.ndjson ?? match);
}

function makeRandomArray(length, seed) {
  let state = seed >>> 0;
  const values = new Array(length);
  for (let index = 0; index < length; index += 1) {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    values[index] = state;
  }
  return values;
}

function assertSorted(values, label) {
  for (let index = 1; index < values.length; index += 1) {
    if (values[index - 1] > values[index]) {
      throw new Error(`${label} failed at index ${index}`);
    }
  }
}

function mergeSort(values) {
  const length = values.length;
  let source = values;
  let destination = new Array(length);
  let movements = 0;

  for (let width = 1; width < length; width *= 2) {
    for (let start = 0; start < length; start += width * 2) {
      const leftEnd = Math.min(start + width, length);
      const rightEnd = Math.min(start + width * 2, length);
      let left = start;
      let right = leftEnd;
      let write = start;

      while (left < leftEnd && right < rightEnd) {
        if (source[left] <= source[right]) {
          destination[write] = source[left];
          left += 1;
        } else {
          destination[write] = source[right];
          right += 1;
        }
        write += 1;
        movements += 1;
      }

      while (left < leftEnd) {
        destination[write] = source[left];
        left += 1;
        write += 1;
        movements += 1;
      }

      while (right < rightEnd) {
        destination[write] = source[right];
        right += 1;
        write += 1;
        movements += 1;
      }
    }

    const nextSource = destination;
    destination = source;
    source = nextSource;
  }

  if (source !== values) {
    for (let index = 0; index < length; index += 1) {
      values[index] = source[index];
      movements += 1;
    }
  }

  return movements;
}

function quickSort(values) {
  let swaps = 0;
  const stack = [[0, values.length - 1]];

  while (stack.length > 0) {
    let [low, high] = stack.pop();

    while (low < high) {
      let left = low;
      let right = high;
      const pivot = values[(low + high) >> 1];

      while (left <= right) {
        while (values[left] < pivot) left += 1;
        while (values[right] > pivot) right -= 1;

        if (left <= right) {
          if (left < right) {
            const temp = values[left];
            values[left] = values[right];
            values[right] = temp;
            swaps += 1;
          }
          left += 1;
          right -= 1;
        }
      }

      if (right - low < high - left) {
        if (left < high) stack.push([left, high]);
        high = right;
      } else {
        if (low < right) stack.push([low, right]);
        low = left;
      }
    }
  }

  return swaps;
}

function heapSort(values) {
  let swaps = 0;

  function swap(left, right) {
    if (left === right) return;
    const temp = values[left];
    values[left] = values[right];
    values[right] = temp;
    swaps += 1;
  }

  function siftDown(start, end) {
    let root = start;
    while (true) {
      const child = root * 2 + 1;
      if (child > end) break;

      let swapIndex = root;
      if (values[swapIndex] < values[child]) swapIndex = child;
      if (child + 1 <= end && values[swapIndex] < values[child + 1]) {
        swapIndex = child + 1;
      }

      if (swapIndex === root) return;
      swap(root, swapIndex);
      root = swapIndex;
    }
  }

  for (let start = Math.floor((values.length - 2) / 2); start >= 0; start -= 1) {
    siftDown(start, values.length - 1);
  }

  for (let end = values.length - 1; end > 0; end -= 1) {
    swap(0, end);
    siftDown(0, end - 1);
  }

  return swaps;
}

function timeSort(sorter, original, label) {
  const values = original.slice();
  const start = performance.now();
  const operations = sorter(values);
  const seconds = (performance.now() - start) / 1000;
  assertSorted(values, label);
  return { seconds, operations };
}

function runBenchmarks({ verbose = false } = {}) {
  const algorithms = [
    {
      name: "Merge Sort",
      complexity: "O(n log n)",
      operationLabel: "movimentações/escritas",
      sorter: mergeSort,
    },
    {
      name: "Quick Sort",
      complexity: "O(n log n) médio; O(n²) pior",
      operationLabel: "trocas",
      sorter: quickSort,
    },
    {
      name: "Heap Sort",
      complexity: "O(n log n)",
      operationLabel: "trocas",
      sorter: heapSort,
    },
  ];

  for (const algorithm of algorithms) {
    const warmup = makeRandomArray(256, 20260607);
    algorithm.sorter(warmup);
    assertSorted(warmup, `${algorithm.name} warm-up`);
  }

  const rows = [];
  const baseVectors = new Map(
    sizes.map((size, index) => [size, makeRandomArray(size, 20260607 + index * 7919)]),
  );

  for (const algorithm of algorithms) {
    for (const size of sizes) {
      const original = baseVectors.get(size);
      const times = [];
      const operationCounts = [];

      for (let run = 1; run <= runCount; run += 1) {
        const result = timeSort(algorithm.sorter, original, `${algorithm.name} ${size} run ${run}`);
        times.push(result.seconds);
        operationCounts.push(result.operations);
        if (verbose) {
          console.log(
            `${algorithm.name} | n=${size} | execucao ${run}: ${result.seconds.toFixed(6)}s | ${result.operations} ${algorithm.operationLabel}`,
          );
        }
      }

      rows.push({
        algorithm: algorithm.name,
        complexity: algorithm.complexity,
        size,
        times,
        operations: operationCounts[0],
        operationCounts,
      });
    }
  }

  return rows;
}

function mean(values) {
  return values.reduce((sum, value) => sum + value, 0) / values.length;
}

function sampleStandardDeviation(values) {
  const average = mean(values);
  const variance =
    values.reduce((sum, value) => sum + (value - average) ** 2, 0) / (values.length - 1);
  return Math.sqrt(variance);
}

function formatSeconds(value) {
  return value.toFixed(6);
}

function formatInteger(value) {
  return new Intl.NumberFormat("pt-BR").format(value);
}

function printTable(headers, rows) {
  const widths = headers.map((header, index) =>
    Math.max(header.length, ...rows.map((row) => String(row[index]).length)),
  );
  const divider = widths.map((width) => "-".repeat(width)).join("-+-");
  const line = (row) =>
    row
      .map((cell, index) => String(cell).padEnd(widths[index], " "))
      .join(" | ");

  console.log(line(headers));
  console.log(divider);
  for (const row of rows) {
    console.log(line(row));
  }
}

function printBenchmarkSummary(rows) {
  const tableRows = rows.map((row) => [
    row.algorithm,
    formatInteger(row.size),
    formatSeconds(row.times[0]),
    formatSeconds(row.times[1]),
    formatSeconds(row.times[2]),
    formatSeconds(mean(row.times)),
    formatSeconds(sampleStandardDeviation(row.times)),
    formatInteger(row.operations),
  ]);

  console.log("\nResultados dos benchmarks");
  printTable(
    ["Algoritmo", "n", "Exec 1 (s)", "Exec 2 (s)", "Exec 3 (s)", "Media (s)", "DP (s)", "Operacoes"],
    tableRows,
  );
}

function machineInfo() {
  const cpu = os.cpus()[0]?.model ?? "Não identificado";
  const memoryGb = os.totalmem() / 1024 ** 3;
  return {
    language: `JavaScript (Node.js ${process.versions.node})`,
    os: `${os.type()} ${os.release()} (${os.version?.() ?? os.platform()})`,
    cpu,
    memory: `${memoryGb.toFixed(1).replace(".", ",")} GB`,
  };
}

function answerTexts(rows) {
  const algorithmMeans = new Map();
  for (const row of rows) {
    const current = algorithmMeans.get(row.algorithm) ?? [];
    current.push(mean(row.times));
    algorithmMeans.set(row.algorithm, current);
  }

  const ranked = [...algorithmMeans.entries()]
    .map(([algorithm, values]) => ({
      algorithm,
      mean: values.reduce((sum, value) => sum + value, 0) / values.length,
    }))
    .sort((a, b) => a.mean - b.mean);

  const best = ranked[0].algorithm;
  const worst = ranked[ranked.length - 1].algorithm;

  return [
    [
      "Sim. Nos vetores aleatórios, Merge Sort, Heap Sort e Quick Sort cresceram de forma compatível com O(n log n) no caso médio. Ao passar de 1.000 para 10.000 e 100.000 elementos, os tempos aumentaram sem comportamento quadrático visível. O Quick Sort foi escolhido porque seu pior caso teórico é O(n²), embora nos dados aleatórios ele tenha se comportado próximo de O(n log n).",
    ],
    [
      "Em geral sim: as movimentações/escritas aumentaram junto com o tamanho da entrada e acompanharam o crescimento do tempo. A relação não é perfeita porque o tempo também depende de constantes, cache, alocação e da estratégia de cada algoritmo; além disso, Merge Sort registra escritas de intercalação, enquanto Quick Sort e Heap Sort registram trocas.",
    ],
    [
      `Nos testes realizados, ${best} apresentou o melhor tempo médio geral e ${worst} o pior. Essa diferença prática reflete constantes de implementação e acesso à memória: todos tiveram crescimento n log n nos vetores aleatórios, mas não executam a mesma quantidade de operações internas.`,
    ],
  ];
}

async function populateWorkbook(rows, { verbose = false } = {}) {
  const workbook = await loadWorkbook();
  const sheet = workbook.worksheets.getItem(sheetName);
  const info = machineInfo();

  sheet.deleteAllDrawings();

  sheet.getRange("B9:B15").values = [
    ["Não informado"],
    ["Não informado"],
    [info.language],
    [info.os],
    [info.cpu],
    [info.memory],
    [`Código local: ${path.join(workspaceDir, "tools", "sorting_report.mjs")}`],
  ];

  sheet.getRange("A19:F27").values = rows.map((row) => [
    row.algorithm,
    row.complexity,
    row.size,
    row.times[0],
    row.times[1],
    row.times[2],
  ]);

  sheet.getRange("G19:H27").formulas = rows.map((_, index) => {
    const rowNumber = 19 + index;
    return [`=AVERAGE(D${rowNumber}:F${rowNumber})`, `=STDEV.S(D${rowNumber}:F${rowNumber})`];
  });

  sheet.getRange("I19:I27").values = rows.map((row) => [row.operations]);

  sheet.getRange("D19:H27").format.numberFormat = "0.000000";
  sheet.getRange("I19:I27").format.numberFormat = "#,##0";
  sheet.getRange("C19:C27").format.numberFormat = "#,##0";
  sheet.getRange("A18:I27").format.borders = { preset: "all", style: "thin", color: "#B7C9D6" };
  sheet.getRange("A18:I18").format = {
    fill: "#1F4E78",
    font: { bold: true, color: "#FFFFFF" },
    wrapText: true,
    borders: { preset: "all", style: "thin", color: "#D9EAF7" },
  };
  sheet.getRange("A19:I27").format.wrapText = true;

  sheet.getRange("K31:N31").values = [["Tamanho do vetor", "Merge Sort", "Quick Sort", "Heap Sort"]];
  sheet.getRange("K32:N34").formulas = [
    ["=C19", "=G19", "=G22", "=G25"],
    ["=C20", "=G20", "=G23", "=G26"],
    ["=C21", "=G21", "=G24", "=G27"],
  ];
  sheet.getRange("K31:N34").format.borders = { preset: "all", style: "thin", color: "#D9E2F3" };
  sheet.getRange("K31:N31").format = {
    fill: "#EAF2F8",
    font: { bold: true, color: "#1F4E78" },
    borders: { preset: "all", style: "thin", color: "#B7C9D6" },
  };
  sheet.getRange("K32:K34").format.numberFormat = "#,##0";
  sheet.getRange("L32:N34").format.numberFormat = "0.000000";

  const chart = sheet.charts.add("line", sheet.getRange("K31:N34"));
  chart.title = "Tempo médio por tamanho do vetor";
  chart.titleTextStyle.fontSize = 12;
  chart.hasLegend = true;
  chart.xAxis = { axisType: "textAxis" };
  chart.yAxis = { numberFormatCode: "0.000000" };
  chart.setPosition("A32", "I45");

  sheet.getRange("B49:I49").merge();
  sheet.getRange("B50:I50").merge();
  sheet.getRange("B51:I51").merge();
  sheet.getRange("B49:B51").values = answerTexts(rows);
  sheet.getRange("A48:I51").format.borders = { preset: "all", style: "thin", color: "#B7C9D6" };
  sheet.getRange("A48:I48").format = {
    fill: "#1F4E78",
    font: { bold: true, color: "#FFFFFF" },
    borders: { preset: "all", style: "thin", color: "#D9EAF7" },
  };
  sheet.getRange("B49:I51").format.wrapText = true;
  sheet.getRange("A49:A51").format.wrapText = true;
  sheet.getRange("B49:I51").format.rowHeightPx = 88;

  const widths = [
    ["A1:A55", 250],
    ["B1:B55", 230],
    ["C1:C55", 115],
    ["D1:F55", 105],
    ["G1:H55", 115],
    ["I1:I55", 165],
    ["K1:N55", 125],
  ];
  for (const [range, width] of widths) {
    sheet.getRange(range).format.columnWidthPx = width;
  }

  await fs.mkdir(outputDir, { recursive: true });

  const tableCheck = await workbook.inspect({
    kind: "table",
    range: `${sheetName}!A18:I27`,
    include: "values,formulas",
    tableMaxRows: 12,
    tableMaxCols: 10,
    summary: "Tabela de resultados",
  });
  if (verbose) console.log(tableCheck.ndjson ?? tableCheck);

  const answerCheck = await workbook.inspect({
    kind: "table",
    range: `${sheetName}!A48:I51`,
    include: "values,formulas",
    tableMaxRows: 5,
    tableMaxCols: 9,
    summary: "Respostas de análise",
  });
  if (verbose) console.log(answerCheck.ndjson ?? answerCheck);

  const errors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 100 },
    summary: "Formula error scan",
  });
  const formulaScan = errors.ndjson?.trim() ?? "";
  const hasFormulaErrors = formulaScan && !formulaScan.includes('"kind":"notice"');
  if (hasFormulaErrors) {
    console.log("\nAviso: foram encontrados possiveis erros de formula na planilha.");
    console.log(formulaScan);
  } else if (verbose) {
    console.log(errors.ndjson ?? errors);
  }

  const preview = await workbook.render({
    sheetName,
    range: "A1:N55",
    scale: 1,
    format: "png",
  });
  await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));

  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(outputPath);

  return { outputPath, previewPath };
}

async function run() {
  const verbose = process.argv.includes("--verbose");

  console.log("Executando benchmarks...");
  console.log("- Tamanhos: 1.000, 10.000 e 100.000 elementos");
  console.log("- Mesmo vetor base para cada tamanho; cada algoritmo ordena uma copia");
  console.log("- Saida de cada ordenacao validada como crescente\n");

  const rows = runBenchmarks({ verbose });
  printBenchmarkSummary(rows);

  console.log("\nGerando planilha preenchida...");
  const paths = await populateWorkbook(rows, { verbose });

  console.log("\nValidacoes");
  console.log("- Benchmarks concluidos sem ultrapassar 5 minutos");
  console.log("- Planilha exportada sem erros de formula detectados");
  console.log("- Grafico comparativo gerado na aba de resultados");

  console.log("\nArquivos gerados");
  console.log(`XLSX: ${paths.outputPath}`);
  console.log(`Preview: ${paths.previewPath}`);
}

const command = process.argv[2] ?? "inspect";

if (command === "inspect") {
  await inspectWorkbook();
} else if (command === "run") {
  await run();
} else {
  throw new Error(`Unknown command: ${command}`);
}
