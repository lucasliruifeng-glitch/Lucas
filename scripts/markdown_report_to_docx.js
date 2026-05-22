const fs = require("fs");
const path = require("path");

const {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  Footer,
  Header,
  HeadingLevel,
  LevelFormat,
  Packer,
  PageBreak,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  WidthType,
} = require("/Users/liruifeng/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/docx");

const inputPath = process.argv[2];
const outputPath = process.argv[3];

if (!inputPath || !outputPath) {
  console.error("Usage: node markdown_report_to_docx.js <input.md> <output.docx>");
  process.exit(1);
}

const raw = fs.readFileSync(inputPath, "utf8").replace(/\r\n/g, "\n");
const lines = raw.split("\n");

const FONT = {
  eastAsia: "Microsoft YaHei",
  ascii: "Calibri",
  hAnsi: "Calibri",
};

const COLORS = {
  body: "1F2937",
  muted: "6B7280",
  heading: "2E74B5",
  headingDark: "1F4D78",
  border: "D0D7DE",
  tableHeader: "F2F4F7",
  quoteFill: "F7F9FC",
};

function cleanText(text) {
  return String(text || "")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

function run(text, opts = {}) {
  return new TextRun({
    text: cleanText(text),
    font: FONT,
    size: opts.size || 22,
    bold: Boolean(opts.bold),
    italics: Boolean(opts.italics),
    color: opts.color || COLORS.body,
    style: opts.style,
  });
}

function parseInline(text, opts = {}) {
  const source = cleanText(text);
  const runs = [];
  let i = 0;
  let plain = "";

  function flush() {
    if (plain) {
      runs.push(run(plain, opts));
      plain = "";
    }
  }

  while (i < source.length) {
    if (source.startsWith("**", i)) {
      const end = source.indexOf("**", i + 2);
      if (end !== -1) {
        flush();
        runs.push(...parseInline(source.slice(i + 2, end), { ...opts, bold: true }));
        i = end + 2;
        continue;
      }
    }

    if (source[i] === "`") {
      const end = source.indexOf("`", i + 1);
      if (end !== -1) {
        flush();
        runs.push(run(source.slice(i + 1, end), { ...opts, color: "374151" }));
        i = end + 1;
        continue;
      }
    }

    if (source[i] === "[" && !source.startsWith("[^", i)) {
      const closeText = source.indexOf("]", i + 1);
      if (closeText !== -1 && source[closeText + 1] === "(") {
        const closeUrl = source.indexOf(")", closeText + 2);
        if (closeUrl !== -1) {
          flush();
          const label = source.slice(i + 1, closeText);
          const url = source.slice(closeText + 2, closeUrl);
          runs.push(
            new ExternalHyperlink({
              children: [
                run(label, {
                  ...opts,
                  color: "0563C1",
                  style: "Hyperlink",
                }),
              ],
              link: url,
            }),
          );
          i = closeUrl + 1;
          continue;
        }
      }
    }

    if (source[i] === "*" && source[i + 1] !== "*") {
      const end = source.indexOf("*", i + 1);
      if (end !== -1) {
        flush();
        runs.push(...parseInline(source.slice(i + 1, end), { ...opts, italics: true }));
        i = end + 1;
        continue;
      }
    }

    plain += source[i];
    i += 1;
  }

  flush();
  return runs.length ? runs : [run("", opts)];
}

function paragraph(text, options = {}) {
  return new Paragraph({
    children: parseInline(text, {
      size: options.size || 22,
      bold: options.bold,
      italics: options.italics,
      color: options.color,
    }),
    alignment: options.alignment || AlignmentType.LEFT,
    heading: options.heading,
    keepNext: Boolean(options.keepNext),
    spacing: options.spacing || { before: 0, after: 120, line: 264, lineRule: "auto" },
    indent: options.indent,
    border: options.border,
    shading: options.shading,
    numbering: options.numbering,
  });
}

function heading(text, level) {
  if (level === 1) {
    return paragraph(text, {
      heading: HeadingLevel.HEADING_1,
      size: 32,
      bold: true,
      color: COLORS.heading,
      keepNext: true,
      spacing: { before: 320, after: 160, line: 276, lineRule: "auto" },
    });
  }

  if (level === 2) {
    return paragraph(text, {
      heading: HeadingLevel.HEADING_2,
      size: 26,
      bold: true,
      color: COLORS.heading,
      keepNext: true,
      spacing: { before: 240, after: 120, line: 276, lineRule: "auto" },
    });
  }

  return paragraph(text, {
    heading: HeadingLevel.HEADING_3,
    size: 24,
    bold: true,
    color: COLORS.headingDark,
    keepNext: true,
    spacing: { before: 160, after: 80, line: 276, lineRule: "auto" },
  });
}

function separator() {
  return new Paragraph({
    border: {
      bottom: { style: BorderStyle.SINGLE, size: 8, color: COLORS.heading, space: 1 },
    },
    spacing: { before: 80, after: 180 },
  });
}

function isTableSeparator(line) {
  return /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$/.test(line);
}

function isTableRow(line) {
  return /^\s*\|.*\|\s*$/.test(line);
}

function splitTableRow(line) {
  const trimmed = line.trim().replace(/^\|/, "").replace(/\|$/, "");
  return trimmed.split("|").map((cell) => cell.trim());
}

function widthForColumns(count) {
  const presets = {
    2: [2600, 6760],
    3: [2200, 2600, 4560],
    4: [2200, 3160, 2000, 2000],
    5: [780, 2680, 2000, 2000, 1900],
  };
  if (presets[count]) return presets[count];
  const width = Math.floor(9360 / count);
  const widths = Array(count).fill(width);
  widths[count - 1] += 9360 - width * count;
  return widths;
}

function tableFromMarkdown(headers, rows) {
  const widths = widthForColumns(headers.length);
  const border = { style: BorderStyle.SINGLE, size: 4, color: COLORS.border };
  const cellMargins = { top: 90, bottom: 90, left: 120, right: 120 };

  function cell(text, index, isHeader = false, rowIndex = 0) {
    return new TableCell({
      width: { size: widths[index], type: WidthType.DXA },
      margins: cellMargins,
      borders: { top: border, bottom: border, left: border, right: border },
      shading: isHeader
        ? { type: ShadingType.CLEAR, fill: COLORS.tableHeader }
        : rowIndex % 2
          ? { type: ShadingType.CLEAR, fill: "FAFBFC" }
          : undefined,
      children: [
        paragraph(text, {
          size: isHeader ? 19 : 18,
          bold: isHeader,
          alignment: isHeader || /^[+\-~\d.,%/()A-Za-z\s]+$/.test(cleanText(text))
            ? AlignmentType.CENTER
            : AlignmentType.LEFT,
          spacing: { before: 0, after: 0, line: 250, lineRule: "auto" },
        }),
      ],
    });
  }

  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    indent: { size: 120, type: WidthType.DXA },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((header, index) => cell(header, index, true)),
      }),
      ...rows.map(
        (row, rowIndex) =>
          new TableRow({
            cantSplit: true,
            children: headers.map((_, index) => cell(row[index] || "", index, false, rowIndex)),
          }),
      ),
    ],
  });
}

function coverPage(title) {
  let mainTitle = title;
  let subtitle = "产品分析报告";

  if (title.includes("——")) {
    const parts = title.split("——");
    mainTitle = parts[0].trim();
    subtitle = parts.slice(1).join("——").trim();
  } else if (title.includes(subtitle)) {
    mainTitle = title.replace(subtitle, "").trim();
  }

  return [
    new Paragraph({ spacing: { before: 900, after: 0 } }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 260, after: 140 },
      children: [run(mainTitle, { size: mainTitle.length > 20 ? 36 : 44, bold: true, color: "0B2545" })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 220 },
      children: [run(subtitle, { size: 34, bold: true, color: COLORS.heading })],
    }),
    separator(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 80 },
      children: [run("正式版 Word 文档", { size: 22, color: COLORS.muted })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 560 },
      children: [run("2026年5月18日", { size: 21, color: COLORS.muted })],
    }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

const content = [];
let title = "氢溴酸山莨菪碱注射液产品分析报告";
let started = false;

for (let i = 0; i < lines.length; i += 1) {
  const line = lines[i];
  const trimmed = line.trim();

  if (!trimmed) continue;

  if (trimmed.startsWith("# ")) {
    title = trimmed.replace(/^#\s+/, "").trim();
    if (!started) {
      content.push(...coverPage(title));
      started = true;
    } else {
      content.push(heading(title, 1));
    }
    continue;
  }

  if (!started) {
    content.push(...coverPage(title));
    started = true;
  }

  if (/^---+$/.test(trimmed)) {
    content.push(separator());
    continue;
  }

  if (isTableRow(line) && lines[i + 1] && isTableSeparator(lines[i + 1])) {
    const headers = splitTableRow(line);
    const rows = [];
    i += 2;
    while (i < lines.length && isTableRow(lines[i])) {
      rows.push(splitTableRow(lines[i]));
      i += 1;
    }
    i -= 1;
    content.push(tableFromMarkdown(headers, rows));
    content.push(new Paragraph({ spacing: { before: 0, after: 160 } }));
    continue;
  }

  const headingMatch = /^(#{2,6})\s+(.+)$/.exec(trimmed);
  if (headingMatch) {
    content.push(heading(headingMatch[2], Math.min(headingMatch[1].length - 1, 3)));
    continue;
  }

  const blockquote = /^>\s*(.+)$/.exec(trimmed);
  if (blockquote) {
    content.push(
      paragraph(blockquote[1], {
        size: 20,
        color: COLORS.muted,
        spacing: { before: 80, after: 120, line: 260, lineRule: "auto" },
        indent: { left: 240 },
        shading: { type: ShadingType.CLEAR, fill: COLORS.quoteFill },
        border: {
          left: { style: BorderStyle.SINGLE, size: 14, color: COLORS.heading, space: 8 },
        },
      }),
    );
    continue;
  }

  const bullet = /^[-*]\s+(.+)$/.exec(trimmed);
  if (bullet) {
    content.push(
      paragraph(bullet[1], {
        numbering: { reference: "bullet-list", level: 0 },
        spacing: { before: 0, after: 80, line: 280, lineRule: "auto" },
      }),
    );
    continue;
  }

  const numbered = /^(\d+)\.\s+(.+)$/.exec(trimmed);
  if (numbered) {
    content.push(
      paragraph(numbered[2], {
        numbering: { reference: "number-list", level: 0 },
        spacing: { before: 0, after: 80, line: 280, lineRule: "auto" },
      }),
    );
    continue;
  }

  content.push(paragraph(trimmed));
}

const doc = new Document({
  creator: "Codex",
  title,
  description: "Converted from Markdown into a styled Word report.",
  styles: {
    default: {
      document: {
        run: { font: FONT, size: 22, color: COLORS.body },
        paragraph: { spacing: { after: 120, line: 264, lineRule: "auto" } },
      },
    },
    paragraphStyles: [
      {
        id: "Title",
        name: "Title",
        basedOn: "Normal",
        next: "Normal",
        run: { font: FONT, size: 44, bold: true, color: "0B2545" },
        paragraph: { spacing: { before: 0, after: 180 }, alignment: AlignmentType.CENTER },
      },
      {
        id: "Heading1",
        name: "Heading 1",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { font: FONT, size: 32, bold: true, color: COLORS.heading },
        paragraph: { spacing: { before: 320, after: 160, line: 276, lineRule: "auto" } },
      },
      {
        id: "Heading2",
        name: "Heading 2",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { font: FONT, size: 26, bold: true, color: COLORS.heading },
        paragraph: { spacing: { before: 240, after: 120, line: 276, lineRule: "auto" } },
      },
      {
        id: "Heading3",
        name: "Heading 3",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { font: FONT, size: 24, bold: true, color: COLORS.headingDark },
        paragraph: { spacing: { before: 160, after: 80, line: 276, lineRule: "auto" } },
      },
    ],
  },
  numbering: {
    config: [
      {
        reference: "bullet-list",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "•",
            alignment: AlignmentType.LEFT,
            style: {
              paragraph: {
                indent: { left: 720, hanging: 360 },
                spacing: { after: 160, line: 280, lineRule: "auto" },
              },
            },
          },
        ],
      },
      {
        reference: "number-list",
        levels: [
          {
            level: 0,
            format: LevelFormat.DECIMAL,
            text: "%1.",
            alignment: AlignmentType.LEFT,
            style: {
              paragraph: {
                indent: { left: 720, hanging: 360 },
                spacing: { after: 160, line: 280, lineRule: "auto" },
              },
            },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          margin: {
            top: 1440,
            right: 1440,
            bottom: 1440,
            left: 1440,
            header: 708,
            footer: 708,
          },
        },
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              children: [run("氢溴酸山莨菪碱注射液产品分析报告", { size: 18, color: COLORS.muted })],
              border: {
                bottom: { style: BorderStyle.SINGLE, size: 4, color: "E5E7EB", space: 1 },
              },
              spacing: { after: 80 },
            }),
          ],
        }),
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [
                run("第 ", { size: 18, color: COLORS.muted }),
                new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: COLORS.muted }),
                run(" 页", { size: 18, color: COLORS.muted }),
              ],
            }),
          ],
        }),
      },
      children: content,
    },
  ],
});

fs.mkdirSync(path.dirname(outputPath), { recursive: true });
Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync(outputPath, buffer);
  console.log(outputPath);
});
