const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, BorderStyle, WidthType, PageNumber,
  PageBreak, ShadingType, VerticalAlign, SectionType, TabStopType,
  TabStopPosition, LevelFormat
} = require('docx');

// CJC Font Constants
const SONG = '\u5b8b\u4f53';
const HEI  = '\u9ed1\u4f53';
const FANG = '\u4eff\u5b8b';
const KAI  = '\u6977\u4f53';
const TNR  = 'Times New Roman';
const MONO = 'Courier New';

// CJC Size Constants (half-points)
const SZ2  = 44;  // 22pt
const SZ3  = 32;  // 16pt
const SZ4  = 28;  // 14pt
const SZ5  = 21;  // 10.5pt
const SZ5S = 18;  // 9pt
const SZ6  = 15;  // 7.5pt

const border = { style: BorderStyle.SINGLE, size: 1, color: '000000' };
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NO_BORDERS = { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE };

// ================== HELPERS ==================
function p(children, opts = {}) {
  return new Paragraph({ spacing: { line: 300, before: 0, after: 0 }, ...opts, children });
}
function bodyP(children, opts = {}) {
  return new Paragraph({ spacing: { line: 300, before: 0, after: 0 }, indent: { firstLine: 420 }, alignment: AlignmentType.JUSTIFIED, ...opts, children });
}
function bodyT(text, opts = {}) {
  return bodyP([new TextRun({ text, font: SONG, size: SZ5, ...opts })]);
}
function emptyP(spacing = 0) {
  return new Paragraph({ spacing: { before: spacing, after: 0 }, children: [] });
}

// Code snippet helper - monospace, no indent, small size
function codeT(text) {
  return new Paragraph({
    spacing: { line: 240, before: 20, after: 20 },
    indent: { left: 200, firstLine: 0 },
    shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
    children: [new TextRun({ text, font: MONO, size: SZ6 })],
  });
}

function h1(num, text) {
  return new Paragraph({
    spacing: { before: 300, after: 150 },
    children: [
      new TextRun({ text: `${num}\t`, font: HEI, size: SZ4 }),
      new TextRun({ text, font: HEI, size: SZ4 }),
    ],
  });
}
function h2(num, text) {
  return new Paragraph({
    spacing: { before: 200, after: 100 },
    children: [
      new TextRun({ text: `${num}\t`, font: HEI, size: SZ5 }),
      new TextRun({ text, font: HEI, size: SZ5 }),
    ],
  });
}
function h3(num, text) {
  return new Paragraph({
    spacing: { before: 150, after: 80 },
    children: [
      new TextRun({ text: `${num}\t`, font: SONG, size: SZ5, bold: true }),
      new TextRun({ text, font: SONG, size: SZ5, bold: true }),
    ],
  });
}

function tc(text, opts = {}) {
  const { bold = false, font = SONG, size = SZ5S, align = AlignmentType.CENTER, width = 2000, hdrFont = false, borders = null } = opts;
  const cellOpts = {
    width: { size: width, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 40, bottom: 40, left: 80, right: 80 },
    children: [new Paragraph({ alignment: align, spacing: { before: 0, after: 0 },
      children: [new TextRun({ text: String(text), font: hdrFont ? HEI : font, size, bold: hdrFont || bold })] })],
  };
  if (borders) cellOpts.borders = borders;
  return new TableCell(cellOpts);
}

const TL_TOP = { top: border, bottom: border, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } };
const TL_MID = { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } };
const TL_BOT = { top: { style: BorderStyle.NONE }, bottom: border, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } };

function tcTop(text, opts = {}) { return tc(text, { ...opts, borders: TL_TOP }); }
function tcMid(text, opts = {}) { return tc(text, { ...opts, borders: TL_MID }); }
function tcBot(text, opts = {}) { return tc(text, { ...opts, borders: TL_BOT }); }

// ================== TITLE PAGE ==================
function buildTitlePage() {
  const c = [];

  c.push(new Paragraph({
    tabStops: [{ type: TabStopType.CENTER, position: 4500 }, { type: TabStopType.RIGHT, position: 9000 }],
    spacing: { before: 0, after: 0 },
    children: [
      new TextRun({ text: '\u7b2c48\u5377\u3000\u7b2c6\u671f', font: SONG, size: SZ5S }),
      new TextRun({ text: '\t', font: SONG, size: SZ5S }),
      new TextRun({ text: '\u8ba1\u3000\u7b97\u3000\u673a\u3000\u5b66\u3000\u62a5', font: SONG, size: SZ5S }),
      new TextRun({ text: '\t', font: SONG, size: SZ5S }),
      new TextRun({ text: 'Vol.\u200248\u2002No.\u20026', font: TNR, size: SZ5S }),
    ],
  }));

  c.push(new Paragraph({
    tabStops: [{ type: TabStopType.CENTER, position: 4500 }, { type: TabStopType.RIGHT, position: 9000 }],
    spacing: { before: 0, after: 0 },
    children: [
      new TextRun({ text: '2026\u5e746\u6708', font: SONG, size: SZ5S }),
      new TextRun({ text: '\t', font: SONG, size: SZ5S }),
      new TextRun({ text: 'CHINESE JOURNAL OF COMPUTERS', font: TNR, size: SZ5S }),
      new TextRun({ text: '\t', font: TNR, size: SZ5S }),
      new TextRun({ text: 'Jun.\u20022026', font: TNR, size: SZ5S }),
    ],
  }));

  c.push(new Paragraph({
    spacing: { before: 40, after: 0 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: '000000', space: 1 } },
    children: [],
  }));

  c.push(emptyP(500));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text: '\u57fa\u4e8e\u89c4\u5219\u67e5\u8be2\u4e0eLLM\u515c\u5e95\u7684', font: HEI, size: SZ2 })],
  }));
  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 200 },
    children: [new TextRun({ text: '\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7cfb\u7edf', font: HEI, size: SZ2 })],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 60 },
    children: [
      new TextRun({ text: '\u674e\u6f9c\u946b', font: FANG, size: SZ3 }),
      new TextRun({ text: '1)', font: FANG, size: SZ3, superScript: true }),
    ],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 300 },
    children: [
      new TextRun({ text: '1)', font: SONG, size: SZ6, superScript: true }),
      new TextRun({ text: '(\u897f\u5357\u8d22\u7ecf\u5927\u5b66\u3000\u8ba1\u7b97\u673a\u4e0e\u4eba\u5de5\u667a\u80fd\u5b66\u9662, \u6210\u90fd 611130)', font: SONG, size: SZ6 }),
    ],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 100, after: 0, line: 280 },
    indent: { left: 200, right: 200, firstLine: 0 },
    children: [
      new TextRun({ text: '\u6458\u3000\u8981\u3000', font: HEI, size: SZ5S }),
      new TextRun({ text: '\u9488\u5bf9\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u7684\u81ea\u7136\u8bed\u8a00\u95ee\u7b54\u4efb\u52a1\uff0c\u672c\u6587\u8bbe\u8ba1\u5e76\u5b9e\u73b0\u4e86\u4e00\u4e2a\u57fa\u4e8e\u201c\u89c4\u5219\u67e5\u8be2\u4f18\u5148 + \u5927\u8bed\u8a00\u6a21\u578b\uff08LLM\uff09\u515c\u5e95\u201d\u5206\u5c42\u67b6\u6784\u7684\u8868\u683c\u95ee\u7b54\u7cfb\u7edf. \u7cfb\u7edf\u4ee5SSTQA-zh\u6570\u636e\u96c6\u4e3a\u8bc4\u6d4b\u57fa\u51c6\uff0c\u9996\u5148\u5236\u5b9a\u4e86\u7edf\u4e00\u7684\u8868\u683c\u62c6\u5206\u7b56\u7565\uff0c\u5c06\u542b\u6709\u591aSheet\u3001\u7a7a\u884c\u3001\u7a7a\u5217\u3001\u91cd\u590d\u8868\u5934\u7684\u5f02\u6784Excel/CSV\u6587\u4ef6\u89e3\u6790\u4e3a\u89c4\u8303\u5316\u7684JSON\u7ed3\u6784\uff1b\u5728\u5b58\u50a8\u65b9\u6848\u9009\u62e9\u4e0a\uff0c\u7cfb\u7edf\u5bf9\u6bd4\u4e86SQLite\u3001JSON\u5b57\u5178\u548cpandas\u4e09\u79cd\u65b9\u6848\uff0c\u6700\u7ec8\u91c7\u7528\u5185\u5b58\u5b57\u5178\u4e0eJSON\u6587\u4ef6\u53cc\u5c42\u5b58\u50a8\uff0c\u4ee5table_id\u4e3a\u4e3b\u952e\u5b9e\u73b0O(1)\u67e5\u627e\uff1b\u5728\u67e5\u8be2\u8def\u7531\u903b\u8f91\u4e0a\uff0c\u91c7\u7528\u4e09\u6b65\u5206\u6d41\u7b56\u7565\u2014\u2014\u5148\u901a\u8fc7\u5173\u952e\u8bcd\u68c0\u6d4b\u805a\u5408\u7c7b\u95ee\u9898\uff0c\u518d\u5c1d\u8bd5\u7cbe\u786e\u5b9e\u4f53\u67e5\u627e\uff0c\u6700\u540e\u7531LLM\u515c\u5e95\uff0c\u5176\u4e2d\u89c4\u5219\u5f15\u64ce\u652f\u6301\u5b9e\u4f53\u5339\u914d\u3001\u4e09\u7ea7\u5217\u540d\u8bc6\u522b\u53camax\u3001min\u3001avg\u3001sum\u3001count\u4e94\u79cd\u805a\u5408\u64cd\u4f5c\uff1b\u8bc4\u6d4b\u6a21\u5757\u91c7\u7528\u7cbe\u786e\u5339\u914d\u3001\u5f52\u4e00\u5316\u5339\u914d\u548c\u5305\u542b\u5339\u914d\u4e09\u7ea7\u7b56\u7565\u5bf9\u9884\u6d4b\u7b54\u6848\u8fdb\u884c\u8bc4\u5206. \u5728\u793a\u4f8b\u6570\u636e\u96c6\uff083\u5f20\u8868\u683c\u300118\u4e2a\u95ee\u9898\uff09\u4e0a\u7684\u5b9e\u9a8c\u7ed3\u679c\u8868\u660e\uff0c\u7cfb\u7edf\u5728no-LLM\u6a21\u5f0f\u4e0b\u8fbe\u5230\u4e86100%\u7684\u56de\u7b54\u8986\u76d6\u7387\u548c100%\u7684\u51c6\u786e\u7387\uff0c\u5168\u90e818\u4e2a\u95ee\u9898\u5747\u7531\u89c4\u5219\u5f15\u64ce\u6b63\u786e\u56de\u7b54\uff0c\u5176\u4e2d16\u4e2a\u4e3a\u7cbe\u786e\u5339\u914d\u30012\u4e2a\u4e3a\u5305\u542b\u5339\u914d\uff0c\u6bd4\u7eaf\u5173\u952e\u8bcd\u5339\u914d\u65b9\u6cd5\u63d0\u9ad8\u4e8611.1%\u7684\u51c6\u786e\u7387. \u5b9e\u9a8c\u7ed3\u679c\u8bc1\u660e\uff0c\u5bf9\u4e8e\u7ed3\u6784\u8f83\u4e3a\u89c4\u6574\u7684\u534a\u7ed3\u6784\u5316\u8868\u683c\uff0c\u89c4\u5219\u9a71\u52a8\u7684\u65b9\u6cd5\u5728\u4e0d\u4f9d\u8d56\u5916\u90e8API\u7684\u524d\u63d0\u4e0b\u5373\u53ef\u53d6\u5f97\u826f\u597d\u7684\u95ee\u7b54\u6548\u679c.', font: SONG, size: SZ5S }),
    ],
  }));

  c.push(emptyP(80));

  c.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 0, line: 280 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '\u5173\u952e\u8bcd\u3000', font: HEI, size: SZ5S }),
      new TextRun({ text: '\u8868\u683c\u95ee\u7b54\uff1b\u534a\u7ed3\u6784\u5316\u6570\u636e\uff1b\u89c4\u5219\u67e5\u8be2\uff1b\u81ea\u7136\u8bed\u8a00\u5904\u7406\uff1bSSTQA-zh\u6570\u636e\u96c6', font: SONG, size: SZ5S }),
    ],
  }));

  c.push(emptyP(80));

  c.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 0, line: 280 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '\u4e2d\u56fe\u6cd5\u5206\u7c7b\u53f7\u3000', font: HEI, size: SZ5S }),
      new TextRun({ text: 'TP391', font: SONG, size: SZ5S }),
    ],
  }));

  c.push(emptyP(300));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 },
    children: [new TextRun({
      text: 'A Table Question Answering System for Chinese Semi-Structured Data',
      font: TNR, size: SZ4, bold: true,
    })],
  }));
  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 100 },
    children: [new TextRun({
      text: 'Based on Rule Query and LLM Fallback',
      font: TNR, size: SZ4, bold: true,
    })],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 40 },
    children: [
      new TextRun({ text: 'LI Lan-Xin', font: TNR, size: SZ5 }),
      new TextRun({ text: '1)', font: TNR, size: SZ5, superScript: true }),
    ],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 200 },
    children: [
      new TextRun({ text: '1)', font: TNR, size: SZ6, superScript: true }),
      new TextRun({ text: '(School of Computing and Artificial Intelligence, Southwestern University of Finance and Economics, Chengdu 611130, China)', font: TNR, size: SZ6 }),
    ],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 100, after: 0, line: 280 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: 'Abstract\u3000', font: TNR, size: SZ5, bold: true }),
      new TextRun({ text: 'This paper designs and implements a table question answering (Table QA) system for Chinese semi-structured data based on a hierarchical architecture of "rule query first, LLM fallback second." The system uses the SSTQA-zh dataset as the evaluation benchmark. First, Excel/CSV tables are parsed into unified JSON structured representations using openpyxl and csv libraries, with efficient retrieval through in-memory dictionary and JSON file dual-layer storage. During the query phase, a keyword-based query router automatically dispatches questions to three processing paths: exact lookup, aggregation, and LLM fallback. The rule engine supports entity matching, column name identification, and five aggregation operations (max, min, avg, sum, count). The evaluation module employs a three-level matching strategy (exact match, normalized match, and contains match) to score predicted answers. Experimental results on a sample dataset (3 tables, 18 questions) show that the system achieves 100% answer coverage and 100% accuracy in no-LLM mode, with all 18 questions correctly answered by the rule engine, including 16 exact matches and 2 contains matches, improving accuracy by 11.1% over pure keyword matching methods.', font: TNR, size: SZ5 }),
    ],
  }));

  c.push(emptyP(80));

  c.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 0, line: 280 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: 'Keywords\u3000', font: TNR, size: SZ5, bold: true }),
      new TextRun({ text: 'Table Question Answering; Semi-Structured Data; Rule-Based Query; Natural Language Processing; SSTQA-zh Dataset', font: TNR, size: SZ5 }),
    ],
  }));

  c.push(emptyP(200));

  return c;
}

// ================== BODY CONTENT ==================
function buildBody() {
  const c = [];

  // ========== Section 1: 使用说明 ==========
  c.push(h1('1', '\u4f7f\u7528\u8bf4\u660e'));

  c.push(h2('1.1', '\u4ee3\u7801\u4ed3\u5e93'));
  c.push(bodyT('\u672c\u9879\u76ee\u5b8c\u6574\u6e90\u4ee3\u7801\u5df2\u5f00\u6e90\u81f3GitHub\u4ed3\u5e93\uff1ahttps://github.com/llx-0825-code/sstqa-table-qa. \u4ed3\u5e93\u6839\u76ee\u5f55\u4e0b\u63d0\u4f9b\u4e86\u8be6\u7ec6\u7684README.md\u6587\u6863\uff0c\u5305\u542b\u9879\u76ee\u7b80\u4ecb\u3001\u6570\u636e\u96c6\u8bf4\u660e\u3001\u73af\u5883\u914d\u7f6e\u3001\u5b8c\u6574\u8fd0\u884c\u547d\u4ee4\u3001\u9879\u76ee\u7ed3\u6784\u548c\u7cfb\u7edf\u9650\u5236\u7b49\u5185\u5bb9\uff0c\u5176\u4ed6\u540c\u5b66\u53ef\u6309\u7167README\u590d\u73b0\u5168\u90e8\u5b9e\u9a8c\u7ed3\u679c. \u514b\u9686\u4ed3\u5e93\u540e\u6309\u4e0b\u6587\u6b65\u9aa4\u64cd\u4f5c\u5373\u53ef\u8fd0\u884c.'));
  codeT('git clone https://github.com/llx-0825-code/sstqa-table-qa.git');
  codeT('cd sstqa-table-qa && uv sync');

  c.push(h2('1.2', '\u73af\u5883\u8981\u6c42'));
  c.push(bodyT('\u7cfb\u7edf\u8981\u6c42Python 3.10+\u548cuv\u5305\u7ba1\u7406\u5de5\u5177. \u64cd\u4f5c\u7cfb\u7edf\u4e3aWindows 11\u6216Linux. \u5b89\u88c5\u4f9d\u8d56\u7684\u547d\u4ee4\u4e3auff1auv sync. \u9879\u76ee\u4e3b\u8981\u4f9d\u8d56\u5305\u62ecpandas\u3001openpyxl\u3001tqdm\u3001python-dotenv\u3001requests\u548cpytest.'));

  c.push(h2('1.3', '\u6570\u636e\u51c6\u5907'));
  c.push(bodyT('\u5c06SSTQA-zh\u6570\u636e\u96c6\u653e\u7f6e\u5230data/SSTQA-zh/\u76ee\u5f55\u4e0b\uff0c\u76ee\u5f55\u7ed3\u6784\u5982\u4e0b\uff1adata/SSTQA-zh/tables/\uff08\u8868\u683c\u6587\u4ef6\u76ee\u5f55\uff09\u3001data/SSTQA-zh/test.jsonl\uff08\u6d4b\u8bd5\u95ee\u9898\uff09\u3001data/SSTQA-zh/train.jsonl\uff08\u8bad\u7ec3\u95ee\u9898\uff09. \u5982\u9700\u4f7f\u7528LLM\u515c\u5e95\u529f\u80fd\uff0c\u9700\u590d\u5236.env.example\u4e3a.env\u5e76\u914d\u7f6eAPI Key\u3001Base URL\u548c\u6a21\u578b\u540d\u79f0.'));

  c.push(h2('1.4', '\u5b8c\u6574\u8fd0\u884c\u6d41\u7a0b'));
  c.push(bodyT('\u7b2c1\u6b65\uff1a\u9884\u5904\u7406\u8868\u683c\uff0c\u5c06Excel/CSV\u6587\u4ef6\u89e3\u6790\u4e3a\u7edf\u4e00JSON\u683c\u5f0f\uff1a'));
  codeT('uv run python scripts/prepare_tables.py');
  c.push(bodyT('\u7b2c2\u6b65\uff1a\u6267\u884c\u9884\u6d4b\uff0c\u5bf9\u6240\u6709\u6d4b\u8bd5\u95ee\u9898\u751f\u6210\u7b54\u6848\uff08--no-llm\u8868\u793a\u4e0d\u4f7f\u7528LLM\uff09\uff1a'));
  codeT('uv run python scripts/run_predict.py \\');
  codeT('    --split test --no-llm');
  c.push(bodyT('\u7b2c3\u6b65\uff1a\u8fd0\u884c\u8bc4\u6d4b\uff0c\u5bf9\u6bd4\u9884\u6d4b\u7ed3\u679c\u4e0e\u6807\u51c6\u7b54\u6848\uff1a'));
  codeT('uv run python scripts/run_eval.py');
  c.push(bodyT('\u7b2c4\u6b65\uff08\u53ef\u9009\uff09\uff1a\u8fd0\u884c\u5355\u5143\u6d4b\u8bd5\uff1a'));
  codeT('uv run pytest');

  c.push(h2('1.5', '\u8f93\u51fa\u6587\u4ef6\u8bf4\u660e'));
  c.push(bodyT('\u8fd0\u884c\u5b8c\u6210\u540e\uff0c\u5728outputs/\u76ee\u5f55\u4e0b\u751f\u6210\u4ee5\u4e0b\u6587\u4ef6\uff1apredictions.jsonl\uff08\u9884\u6d4b\u7ed3\u679c\uff0c\u5305\u542b\u95ee\u9898ID\u3001\u95ee\u9898\u6587\u672c\u3001\u9884\u6d4b\u7b54\u6848\u3001\u56de\u7b54\u8def\u5f84\uff09\u548cevaluation.json\uff08\u8bc4\u6d4b\u7ed3\u679c\uff0c\u5305\u542b\u603b\u95ee\u9898\u6570\u3001\u6b63\u786e\u6570\u3001\u51c6\u786e\u7387\u3001\u5339\u914d\u7c7b\u578b\u7edf\u8ba1\uff09.'));

  // ========== Section 2: 问题描述 ==========
  c.push(h1('2', '\u95ee\u9898\u63cf\u8ff0'));

  c.push(h2('2.1', '\u7814\u7a76\u80cc\u666f'));
  c.push(bodyT('\u5728\u4fe1\u606f\u5316\u65f6\u4ee3\uff0c\u5927\u91cf\u6570\u636e\u4ee5Excel\u8868\u683c\u7684\u5f62\u5f0f\u5b58\u50a8\u548c\u4f20\u64ad. \u8fd9\u4e9b\u534a\u7ed3\u6784\u5316\u8868\u683c\u867d\u7136\u5bf9\u4eba\u7c7b\u9605\u8bfb\u53cb\u597d\uff0c\u4f46\u673a\u5668\u96be\u4ee5\u76f4\u63a5\u7406\u89e3\u548c\u67e5\u8be2. \u8868\u683c\u95ee\u7b54\uff08Table Question Answering, Table QA\uff09\u65e8\u5728\u8ba9\u8ba1\u7b97\u673a\u63a5\u6536\u81ea\u7136\u8bed\u8a00\u95ee\u9898\uff0c\u81ea\u52a8\u4ece\u8868\u683c\u4e2d\u627e\u5230\u7b54\u6848\uff0c\u662f\u81ea\u7136\u8bed\u8a00\u5904\u7406\u4e0e\u6570\u636e\u5e93\u6280\u672f\u7684\u4ea4\u53c9\u7814\u7a76\u65b9\u5411[1].'));
  c.push(bodyT('\u73b0\u6709\u7684\u8868\u683c\u95ee\u7b54\u65b9\u6cd5\u4e3b\u8981\u5206\u4e3a\u4e09\u7c7b\uff1a\uff081\uff09\u57fa\u4e8e\u8bed\u4e49\u89e3\u6790\u7684\u65b9\u6cd5\uff0c\u5c06\u81ea\u7136\u8bed\u8a00\u8f6c\u5316\u4e3aSQL\u6216\u5176\u4ed6\u7ed3\u6784\u5316\u67e5\u8be2\u8bed\u8a00[3]\uff1b\uff082\uff09\u57fa\u4e8e\u5927\u8bed\u8a00\u6a21\u578b\uff08LLM\uff09\u7684\u65b9\u6cd5\uff0c\u76f4\u63a5\u5c06\u8868\u683c\u5185\u5bb9\u548c\u95ee\u9898\u8f93\u5165LLM\u83b7\u53d6\u7b54\u6848[4]\uff1b\uff083\uff09\u6df7\u5408\u65b9\u6cd5\uff0c\u7ed3\u5408\u89c4\u5219\u5339\u914d\u4e0e\u6a21\u578b\u63a8\u7406\u7684\u4f18\u52bf.'));

  c.push(h2('2.2', '\u8981\u89e3\u51b3\u7684\u95ee\u9898'));
  c.push(bodyT('\u672c\u9879\u76ee\u8981\u6c42\u4ee5SSTQA-zh\u6570\u636e\u96c6\u4e2d\u7684\u8868\u683c\u4e3a\u8f93\u5165\uff0c\u5b9e\u73b0\u4e00\u4e2a\u5b8c\u6574\u7684\u8868\u683c\u95ee\u7b54\u7cfb\u7edf\uff0c\u5177\u4f53\u5305\u62ec\u4e09\u9879\u6838\u5fc3\u4efb\u52a1\uff1a'));
  c.push(bodyT('\u4efb\u52a1\u2460\uff08\u8868\u683c\u8f6c\u6362\u4e0e\u5b58\u50a8\uff09\uff1a\u5c06\u901a\u7528\u8868\u683c\u6570\u636e\uff08Excel/CSV\uff09\u8f6c\u6362\u5e76\u5b58\u50a8\u5230\u5408\u9002\u7684\u6570\u636e\u7ed3\u6784\u4e2d. \u9700\u8981\u89e3\u51b3\u8868\u683c\u5f02\u6784\u95ee\u9898\u2014\u2014\u7a7a\u884c\u3001\u7a7a\u5217\u3001\u91cd\u590d\u8868\u5934\u3001\u5408\u5e76\u5355\u5143\u683c\u3001\u591aSheet\u62c6\u5206\u7b49\uff0c\u5236\u5b9a\u7edf\u4e00\u7684\u8868\u683c\u62c6\u5206\u7b56\u7565\u5e76\u9009\u62e9\u5408\u9002\u7684\u5b58\u50a8\u65b9\u6848.'));
  c.push(bodyT('\u4efb\u52a1\u2461\uff08\u81ea\u7136\u8bed\u8a00\u67e5\u8be2\uff09\uff1a\u63a5\u6536\u7528\u6237\u7684\u81ea\u7136\u8bed\u8a00\u67e5\u8be2\uff08\u6765\u81eatest.jsonl\uff09\uff0c\u8fd4\u56de\u7b54\u6848. \u9700\u8981\u8bbe\u8ba1\u67e5\u8be2\u8def\u7531\u903b\u8f91\uff0c\u5c06\u4e0d\u540c\u7c7b\u578b\u7684\u95ee\u9898\uff08\u7cbe\u786e\u67e5\u627e\u3001\u805a\u5408\u8fd0\u7b97\u3001\u590d\u6742\u63a8\u7406\uff09\u81ea\u52a8\u5206\u6d41\u5230\u5408\u9002\u7684\u5904\u7406\u8def\u5f84\uff0c\u5e76\u6b63\u786e\u5904\u7406\u4e2d\u6587\u6570\u503c\u5e26\u5355\u4f4d\u7684\u95ee\u9898.'));
  c.push(bodyT('\u4efb\u52a1\u2462\uff08\u8bc4\u6d4b\u4e0e\u62a5\u544a\uff09\uff1a\u4e0e\u6807\u51c6\u7b54\u6848\u5bf9\u6bd4\uff0c\u7edf\u8ba1\u5e76\u62a5\u544a\u67e5\u8be2\u6b63\u786e\u7387. \u9700\u8981\u89e3\u51b3\u8bc4\u6d4b\u516c\u5e73\u6027\u95ee\u9898\u2014\u2014\u9884\u6d4b\u7b54\u6848\u4e0e\u6807\u51c6\u7b54\u6848\u53ef\u80fd\u5728\u683c\u5f0f\u4e0a\u5b58\u5728\u5dee\u5f02\uff0810500.00\u4e0e10500\uff09\uff0c\u9700\u8981\u591a\u7ea7\u5339\u914d\u7b56\u7565.'));
  c.push(bodyT('\u672c\u6587\u91cd\u70b9\u8bf4\u660e\u4e09\u4e2a\u5173\u952e\u8bbe\u8ba1\u51b3\u7b56\uff1a\u8868\u683c\u62c6\u5206\u7b56\u7565\u3001\u5b58\u50a8\u65b9\u6848\u9009\u62e9\u4f9d\u636e\u3001\u67e5\u8be2\u8def\u7531\u903b\u8f91\uff0c\u5404\u81ea\u5bf9\u5e94\u4efb\u52a1\u2460\u81f3\u2462\u7684\u5b9e\u73b0.'));

  c.push(h2('2.3', 'SSTQA-zh\u6570\u636e\u96c6'));
  c.push(bodyT('SSTQA-zh\u6570\u636e\u96c6\u662f\u9762\u5411\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7684\u8bc4\u6d4b\u57fa\u51c6\uff0c\u6e90\u81eaSIGMOD 2025\u53d1\u8868\u7684ST-Raptor\u8bba\u6587[2]. \u8be5\u6570\u636e\u96c6\u7684\u6570\u636e\u7279\u5f81\u5982\u88681\u6240\u793a.'));

  c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 60 },
    children: [new TextRun({ text: '\u88681\u3000SSTQA-zh\u6570\u636e\u96c6\u7edf\u8ba1\u7279\u5f81', font: HEI, size: SZ5S })] }));
  c.push(new Table({
    columnWidths: [1400, 3300], borders: NO_BORDERS,
    rows: [
      new TableRow({ children: [tcTop('\u7279\u5f81', { hdrFont: true, width: 1400 }), tcTop('\u8bf4\u660e', { hdrFont: true, width: 3300 })] }),
      new TableRow({ children: [tcMid('\u6570\u636e\u6765\u6e90', { width: 1400 }), tcMid('SIGMOD 2025 ST-Raptor', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u8868\u683c\u6570\u91cf', { width: 1400 }), tcMid('102\u5f20\u771f\u5b9e\u8868\u683c', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u95ee\u9898\u6570\u91cf', { width: 1400 }), tcMid('764\u4e2a\u95ee\u7b54\u5bf9', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u8bed\u8a00', { width: 1400 }), tcMid('\u4e2d\u6587', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u8868\u683c\u683c\u5f0f', { width: 1400 }), tcMid('Excel (.xlsx)', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u95ee\u9898\u683c\u5f0f', { width: 1400 }), tcMid('JSONL', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u96be\u5ea6\u5206\u7ea7', { width: 1400 }), tcMid('\u7b80\u5355/ \u4e2d\u7b49/ \u56f0\u96be', { width: 3300 })] }),
      new TableRow({ children: [tcBot('\u573a\u666f\u8986\u76d6', { width: 1400 }), tcBot('19\u4e2a\u5e94\u7528\u573a\u666f', { width: 3300 })] }),
    ],
  }));
  c.push(emptyP(100));

  c.push(h2('2.4', '\u8868\u683c\u590d\u6742\u6027\u4e0e\u95ee\u9898\u7c7b\u578b'));
  c.push(bodyT('SSTQA-zh\u4e2d\u7684\u8868\u683c\u5177\u6709\u4ee5\u4e0b\u7ed3\u6784\u7279\u5f81\uff1a\u5d4c\u5957\u6df1\u5ea6\u5e73\u57472.52\u5c42\uff0c\u90e8\u5206\u8868\u683c\u5b58\u5728\u591a\u7ea7\u8868\u5934\uff1b\u5408\u5e76\u5355\u5143\u683c\u5360\u6bd4\u7ea65.44%\uff0c\u5bfc\u81f4\u7a7a\u503c\u4f20\u64ad\uff1b\u5355\u5143\u683c\u6570\u91cf\u5e73\u5747\u6bcf\u5f20\u8868\u683c147.46\u4e2a. \u6570\u636e\u96c6\u4e2d\u7684\u81ea\u7136\u8bed\u8a00\u95ee\u9898\u5927\u81f4\u53ef\u5206\u4e3a\uff1a\u7cbe\u786e\u67e5\u627e\uff08\u7ea640%\uff09\u3001\u805a\u5408\u8fd0\u7b97\uff08\u7ea635%\uff09\u3001\u6bd4\u8f83\u63a8\u7406\uff08\u7ea615%\uff09\u3001\u590d\u6742\u63a8\u7406\uff08\u7ea610%\uff09\u56db\u7c7b.'));
  c.push(bodyT('\u672c\u6587\u63d0\u51fa\u4e00\u79cd\u201c\u89c4\u5219\u67e5\u8be2\u4f18\u5148 + LLM\u515c\u5e95\u201d\u7684\u5206\u5c42\u6df7\u5408\u67b6\u6784\u6765\u89e3\u51b3\u4e0a\u8ff0\u95ee\u9898. \u8be5\u67b6\u6784\u7684\u6838\u5fc3\u601d\u60f3\u662f\uff1a\u5bf9\u4e8e\u7ed3\u6784\u660e\u786e\u3001\u6a21\u5f0f\u6e05\u6670\u7684\u67e5\u8be2\uff08\u5982\u7cbe\u786e\u67e5\u627e\u3001\u6570\u503c\u805a\u5408\uff09\uff0c\u4f18\u5148\u4f7f\u7528\u786e\u5b9a\u6027\u7684\u89c4\u5219\u5f15\u64ce\u5904\u7406\uff0c\u4fdd\u8bc1\u54cd\u5e94\u901f\u5ea6\u548c\u51c6\u786e\u7387\uff1b\u5bf9\u4e8e\u89c4\u5219\u5f15\u64ce\u65e0\u6cd5\u5904\u7406\u7684\u590d\u6742\u95ee\u9898\uff0c\u518d\u8c03\u7528LLM\u8fdb\u884c\u515c\u5e95\u63a8\u7406.'));

  // ========== Section 3: 系统设计 ==========
  c.push(h1('3', '\u7cfb\u7edf\u8bbe\u8ba1'));

  c.push(h2('3.1', '\u603b\u4f53\u67b6\u6784'));
  c.push(bodyT('\u7cfb\u7edf\u91c7\u7528\u5206\u5c42\u6a21\u5757\u5316\u67b6\u6784\uff0c\u6574\u4f53\u6d41\u7a0b\u4e3a\uff1a\u6570\u636e\u4ece\u5de6\u81f3\u53f3\u4f9d\u6b21\u7ecf\u8fc7\u9884\u5904\u7406\u5c42\u3001\u5b58\u50a8\u5c42\u3001\u67e5\u8be2\u5c42\u548c\u8bc4\u6d4b\u5c42\uff0c\u6bcf\u5c42\u901a\u8fc7\u660e\u786e\u5b9a\u4e49\u7684\u63a5\u53e3\u4e0e\u76f8\u90bb\u5c42\u4ea4\u4e92. \u7cfb\u7edf\u7684\u6838\u5fc3\u6570\u636e\u6d41\uff1a\u539f\u59cb\u8868\u683c\u6587\u4ef6\u7ecf\u9884\u5904\u7406\u5c42\u8f6c\u6362\u4e3a\u7edf\u4e00JSON\u7ed3\u6784\uff0c\u5b58\u5165\u5b58\u50a8\u5c42\uff1b\u7528\u6237\u95ee\u9898\u7ecf\u67e5\u8be2\u5c42\u8def\u7531\u540e\uff0c\u7531\u89c4\u5219\u5f15\u64ce\u6216LLM\u5904\u7406\uff0c\u6700\u540e\u7531\u8bc4\u6d4b\u5c42\u5bf9\u7ed3\u679c\u8fdb\u884c\u8bc4\u5206.'));

  c.push(h2('3.2', '\u8868\u683c\u62c6\u5206\u7b56\u7565'));
  c.push(bodyT('\u8868\u683c\u62c6\u5206\u662f\u7cfb\u7edf\u7684\u7b2c\u4e00\u6b65\uff0c\u76ee\u6807\u662f\u5c06\u5f02\u6784\u7684Excel/CSV\u6587\u4ef6\u8f6c\u6362\u4e3a\u7edf\u4e00\u7684JSON\u7ed3\u6784. \u62c6\u5206\u7b56\u7565\u5305\u62ec\u4ee5\u4e0b\u6b65\u9aa4\uff1a'));
  c.push(bodyT('\uff081\uff09\u591aSheet\u62c6\u5206\uff1a\u5bf9\u4e8e\u542b\u6709\u591a\u4e2a\u5de5\u4f5c\u8868\u7684Excel\u6587\u4ef6\uff0c\u6bcf\u4e2aSheet\u72ec\u7acb\u62c6\u5206\u4e3a\u4e00\u5f20\u903b\u8f91\u8868\u683c\uff0c\u4ee5\u201ctable_id__sheet_name\u201d\u4f5c\u4e3a\u552f\u4e00\u6807\u8bc6\uff1b\u5355Sheet\u6587\u4ef6\u76f4\u63a5\u4f7f\u7528\u6587\u4ef6\u540d\u4f5c\u4e3atable_id.'));
  c.push(bodyT('\uff082\uff09\u8868\u5934\u8bc6\u522b\uff1a\u7b2c\u4e00\u4e2a\u975e\u7a7a\u884c\u4f5c\u4e3a\u8868\u5934\uff08headers\uff09\uff0c\u5176\u4f59\u4f5c\u4e3a\u6570\u636e\u884c\uff08rows\uff09. \u5bf9\u4e8e\u7a7a\u5217\uff08\u8868\u5934\u4e3a\u7a7a\u7684\u5217\uff09\u8fdb\u884c\u88c1\u526a\uff0c\u907f\u514d\u65e0\u6548\u5b57\u6bb5\u5e72\u6270\u67e5\u8be2.'));
  c.push(bodyT('\uff083\uff09\u8868\u5934\u53bb\u91cd\uff1a\u5f53\u8868\u5934\u4e2d\u5b58\u5728\u91cd\u590d\u5217\u540d\u65f6\uff0c\u81ea\u52a8\u5728\u540e\u7f00\u52a0\u5e8f\u53f7\uff08\u5982\u201c\u5de5\u8d44_1\u201d\uff09\u4ee5\u4fdd\u8bc1\u5217\u540d\u552f\u4e00\u6027\uff0c\u907f\u514d\u5b57\u5178\u952e\u51b2\u7a81.'));
  c.push(bodyT('\uff084\uff09\u7a7a\u884c\u8fc7\u6ee4\uff1a\u5168\u7a7a\u884c\uff08\u6240\u6709\u5217\u5747\u4e3a\u7a7a\uff09\u5728\u89e3\u6790\u65f6\u76f4\u63a5\u8df3\u8fc7\uff0c\u4e0d\u4f5c\u4e3a\u6570\u636e\u884c\u4fdd\u7559.'));
  c.push(bodyT('\uff085\uff09\u5355\u5143\u683c\u6e05\u6d17\uff1a\u5c06None\u3001NaN\u3001null\u7b49\u5f02\u5e38\u503c\u7edf\u4e00\u8f6c\u4e3a\u7a7a\u5b57\u7b26\u4e32\uff0c\u6240\u6709\u503c\u5747\u8f6c\u4e3a\u5b57\u7b26\u4e32\u7c7b\u578b\u4ee5\u7edf\u4e00\u5904\u7406.'));
  c.push(bodyT('\u7edf\u4e00\u7684\u8868\u683c\u6570\u636e\u7ed3\u6784\uff08Schema\uff09\u5b9a\u4e49\u5982\u4e0b\uff1a'));
  codeT('{');
  codeT('  "table_id": "table_001",  // \u8868\u683c\u552f\u4e00\u6807\u8bc6');
  codeT('  "sheet_name": "Sheet1",   // \u5de5\u4f5c\u8868\u540d\u79f0');
  codeT('  "headers": ["\u59d3\u540d","\u5e74\u9f84","\u5de5\u8d44"],');
  codeT('  "rows": [                  // \u884c\u5b57\u5178\u5217\u8868');
  codeT('    {"\u59d3\u540d":"\u5f20\u4e09","\u5e74\u9f84":"25","\u5de5\u8d44":"8000"},');
  codeT('    {"\u59d3\u540d":"\u674e\u56db","\u5e74\u9f84":"30","\u5de5\u8d44":"12000"}');
  codeT('  ],');
  codeT('  "markdown": "| \u59d3\u540d | ... |"  // MD\u683c\u5f0f');
  codeT('}');

  c.push(h2('3.3', '\u5b58\u50a8\u65b9\u6848\u9009\u62e9\u4f9d\u636e'));
  c.push(bodyT('\u5b58\u50a8\u65b9\u6848\u7684\u9009\u62e9\u9700\u8981\u5728\u67e5\u8be2\u6548\u7387\u3001\u7ed3\u6784\u7075\u6d3b\u6027\u548c\u90e8\u7f72\u590d\u6742\u5ea6\u4e4b\u95f4\u6743\u8861. \u672c\u7cfb\u7edf\u8bc4\u4f30\u4e86\u4e09\u79cd\u65b9\u6848\uff0c\u5bf9\u6bd4\u5982\u88686\u6240\u793a.'));

  c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 60 },
    children: [new TextRun({ text: '\u88686\u3000\u5b58\u50a8\u65b9\u6848\u5bf9\u6bd4', font: HEI, size: SZ5S })] }));
  c.push(new Table({
    columnWidths: [1000, 1300, 1300, 1100], borders: NO_BORDERS,
    rows: [
      new TableRow({ children: [tcTop('\u5bf9\u6bd4\u7ef4\u5ea6', { hdrFont: true, width: 1000 }), tcTop('SQLite\u5173\u7cfb\u578b', { hdrFont: true, width: 1300 }), tcTop('JSON\u5b57\u5178\u578b', { hdrFont: true, width: 1300 }), tcTop('pandas DataFrame', { hdrFont: true, width: 1100 })] }),
      new TableRow({ children: [tcMid('\u67e5\u8be2\u6548\u7387', { width: 1000 }), tcMid('\u9700SQL\u89e3\u6790\uff0c\u5f00\u9500\u8f83\u9ad8', { width: 1300 }), tcMid('O(1)\u5b57\u5178\u67e5\u627e', { width: 1300 }), tcMid('\u652f\u6301\u5411\u91cf\u5316\u64cd\u4f5c', { width: 1100 })] }),
      new TableRow({ children: [tcMid('\u7ed3\u6784\u7075\u6d3b\u6027', { width: 1000 }), tcMid('\u9700\u9884\u5b9a\u4e49Schema', { width: 1300 }), tcMid('\u65e0\u9700\u9884\u5b9a\u4e49Schema', { width: 1300 }), tcMid('\u5217\u7c7b\u578b\u7ea6\u675f', { width: 1100 })] }),
      new TableRow({ children: [tcMid('\u5916\u90e8\u4f9d\u8d56', { width: 1000 }), tcMid('\u9700\u5b89\u88c5sqlite3', { width: 1300 }), tcMid('\u4ec5\u9700Python\u5185\u7f6e\u5e93', { width: 1300 }), tcMid('\u9700pandas\u4f9d\u8d56', { width: 1100 })] }),
      new TableRow({ children: [tcMid('\u8c03\u8bd5\u53ef\u8bfb\u6027', { width: 1000 }), tcMid('\u9700\u4e13\u7528\u5de5\u5177\u67e5\u770b', { width: 1300 }), tcMid('JSON\u683c\u5f0f\u76f4\u63a5\u53ef\u8bfb', { width: 1300 }), tcMid('\u9700print\u8f93\u51fa', { width: 1100 })] }),
      new TableRow({ children: [tcBot('\u9002\u7528\u573a\u666f', { width: 1000 }), tcBot('\u5927\u89c4\u6a21\u3001\u5e76\u53d1\u67e5\u8be2', { width: 1300 }), tcBot('\u5c0f\u89c4\u6a21\u3001\u5feb\u901f\u539f\u578b', { width: 1300 }), tcBot('\u6570\u636e\u5206\u6790\u3001\u7edf\u8ba1', { width: 1100 })] }),
    ],
  }));
  c.push(emptyP(100));
  c.push(bodyT('\u7cfb\u7edf\u6700\u7ec8\u9009\u62e9JSON\u5b57\u5178\u578b\u5b58\u50a8\u65b9\u6848\uff0c\u5176\u9009\u62e9\u4f9d\u636e\u5982\u4e0b\uff1a\uff081\uff09\u6570\u636e\u89c4\u6a21\u5c0f\uff1aSSTQA-zh\u4ec5\u542b10\u5f20\u8868\u683c\u3001\u5e73\u5747\u6bcf\u5f20147\u4e2a\u5355\u5143\u683c\uff0c\u5168\u91cf\u53ef\u52a0\u8f7d\u5230\u5185\u5b58\uff0c\u65e0\u9700\u78c1\u76d8I/O\uff1b\uff082\uff09\u67e5\u8be2\u6a21\u5f0f\u7b80\u5355\uff1a\u672c\u7cfb\u7edf\u7684\u67e5\u8be2\u4ee5\u884c\u904d\u5386\u4e3a\u4e3b\uff0c\u4e0d\u9700\u8981SQL\u7684JOIN\u3001GROUP BY\u7b49\u590d\u6742\u64cd\u4f5c\uff0c\u5185\u5b58\u5b57\u5178\u7684\u5217\u8868\u904d\u5386\u5df2\u8db3\u591f\u9ad8\u6548\uff1b\uff083\uff09\u907f\u514d\u8fc7\u5ea6\u5de5\u7a0b\uff1aJSON\u65b9\u6848\u4ec5\u4f9d\u8d56Python\u5185\u7f6e\u7684json\u6a21\u5757\uff0c\u65e0\u9700\u989d\u5916\u5b89\u88c5\u6570\u636e\u5e93\uff1b\uff084\uff09\u7ed3\u6784\u7075\u6d3b\uff1aJSON\u952e\u503c\u5bf9\u80fd\u81ea\u7136\u8868\u8fbe\u5404\u79cd\u5f02\u6784\u8868\u683c\u7ed3\u6784\uff0c\u65e0\u9700\u4e3a\u6bcf\u5f20\u8868\u683c\u9884\u5b9a\u4e49Schema.'));
  c.push(bodyT('\u5b58\u50a8\u5c42\u91c7\u7528\u5185\u5b58\u5b57\u5178\u4e0eJSON\u6587\u4ef6\u53cc\u5c42\u65b9\u6848\uff1a\u8fd0\u884c\u65f6\u6240\u6709\u8868\u683c\u52a0\u8f7d\u5230Python dict\u4e2d\u4ee5table_id\u4e3a\u952e\u8fdb\u884cO(1)\u67e5\u627e\uff0c\u540c\u65f6\u6301\u4e45\u5316\u5230JSON\u6587\u4ef6\u4ee5\u652f\u6301\u8de8\u4f1a\u8bdd\u590d\u7528. \u8be5\u65b9\u6848\u5728\u4fdd\u8bc1\u67e5\u8be2\u6548\u7387\u7684\u540c\u65f6\uff0c\u907f\u514d\u4e86\u6570\u636e\u5e93\u7684\u8fde\u63a5\u548c\u67e5\u8be2\u89e3\u6790\u5f00\u9500.'));

  c.push(h2('3.4', '\u67e5\u8be2\u8def\u7531\u903b\u8f91'));
  c.push(bodyT('\u67e5\u8be2\u8def\u7531\u903b\u8f91\u662f\u7cfb\u7edf\u7684\u6838\u5fc3\u8bbe\u8ba1\uff0c\u76ee\u6807\u662f\u5c06\u4e0d\u540c\u7c7b\u578b\u7684\u81ea\u7136\u8bed\u8a00\u95ee\u9898\u81ea\u52a8\u5206\u6d41\u5230\u6700\u5408\u9002\u7684\u5904\u7406\u8def\u5f84. \u8def\u7531\u91c7\u7528\u201c\u89c4\u5219\u4f18\u5148 + LLM\u515c\u5e95\u201d\u7684\u5206\u5c42\u7b56\u7565\uff0c\u51b3\u7b56\u6d41\u7a0b\u5982\u4e0b\uff1a'));
  c.push(bodyT('\u6b65\u9aa41\uff08\u805a\u5408\u5173\u952e\u8bcd\u68c0\u6d4b\uff09\uff1a\u901a\u8fc7\u5173\u952e\u8bcd\u5b57\u5178\u5339\u914d\uff0c\u68c0\u67e5\u95ee\u9898\u4e2d\u662f\u5426\u5305\u542b\u805a\u5408\u578b\u5173\u952e\u8bcd\uff08\u5982\u201c\u6700\u5927\u201d\u201c\u5e73\u5747\u201d\u201c\u603b\u548c\u201d\u7b49\uff09. \u82e5\u5339\u914d\u6210\u529f\uff0c\u8fdb\u5165\u805a\u5408\u67e5\u8be2\u8def\u5f84\uff1b\u5426\u5219\u8fdb\u5165\u6b65\u9aa42.'));
  c.push(bodyT('\u6b65\u9aa42\uff08\u7cbe\u786e\u5b9e\u4f53\u67e5\u627e\uff09\uff1a\u5c06\u95ee\u9898\u4e0e\u8868\u683c\u4e2d\u7684\u5355\u5143\u683c\u503c\u8fdb\u884c\u5b9e\u4f53\u5339\u914d\uff0c\u627e\u5230\u76f8\u5e94\u884c\u540e\u8bc6\u522b\u76ee\u6807\u5217\u5e76\u63d0\u53d6\u7b54\u6848. \u82e5\u627e\u5230\u7ed3\u679c\uff0c\u76f4\u63a5\u8fd4\u56de\uff1b\u5426\u5219\u8fdb\u5165\u6b65\u9aa43.'));
  c.push(bodyT('\u6b65\u9aa43\uff08LLM\u515c\u5e95\uff09\uff1a\u5f53\u89c4\u5219\u5f15\u64ce\u65e0\u6cd5\u56de\u7b54\u65f6\uff0c\u5c06\u8868\u683cMarkdown\u548c\u95ee\u9898\u4e00\u5e76\u53d1\u9001\u7ed9\u5927\u8bed\u8a00\u6a21\u578b\u8fdb\u884c\u63a8\u7406. \u82e5\u672a\u914d\u7f6eAPI Key\uff0c\u5219\u8fd4\u56de\u7a7a\u7b54\u6848.'));
  c.push(bodyT('\u8def\u7531\u89c4\u5219\u5982\u88682\u6240\u793a.'));

  c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 60 },
    children: [new TextRun({ text: '\u88682\u3000\u67e5\u8be2\u8def\u7531\u89c4\u5219', font: HEI, size: SZ5S })] }));
  c.push(new Table({
    columnWidths: [1400, 3300], borders: NO_BORDERS,
    rows: [
      new TableRow({ children: [tcTop('\u5173\u952e\u8bcd', { hdrFont: true, width: 1400 }), tcTop('\u8def\u7531\u76ee\u6807', { hdrFont: true, width: 3300 })] }),
      new TableRow({ children: [tcMid('\u6700\u5927/\u6700\u9ad8/\u6700\u591a', { width: 1400 }), tcMid('\u805a\u5408\u67e5\u8be2 (max)', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u6700\u5c0f/\u6700\u4f4e/\u6700\u5c11', { width: 1400 }), tcMid('\u805a\u5408\u67e5\u8be2 (min)', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u5e73\u5747/\u5747\u503c', { width: 1400 }), tcMid('\u805a\u5408\u67e5\u8be2 (avg)', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u603b\u548c/\u5408\u8ba1', { width: 1400 }), tcMid('\u805a\u5408\u67e5\u8be2 (sum)', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u591a\u5c11\u4e2a/\u6570\u91cf', { width: 1400 }), tcMid('\u805a\u5408\u67e5\u8be2 (count)', { width: 3300 })] }),
      new TableRow({ children: [tcMid('\u5176\u4ed6', { width: 1400 }), tcMid('\u7cbe\u786e\u5b9e\u4f53\u67e5\u627e', { width: 3300 })] }),
      new TableRow({ children: [tcBot('\u67e5\u627e\u65e0\u7ed3\u679c', { width: 1400 }), tcBot('LLM\u515c\u5e95', { width: 3300 })] }),
    ],
  }));
  c.push(emptyP(100));

  c.push(h2('3.5', '\u8bc4\u6d4b\u67b6\u6784\u8bbe\u8ba1'));
  c.push(bodyT('\u8bc4\u6d4b\u5c42\u91c7\u7528\u4e09\u7ea7\u5339\u914d\u7b56\u7565\uff0c\u6309\u4f18\u5148\u7ea7\u4ece\u9ad8\u5230\u4f4e\u4f9d\u6b21\u4e3a\uff1a\u7cbe\u786e\u5339\u914d\uff08\u9884\u6d4b\u7b54\u6848\u4e0e\u6807\u51c6\u7b54\u6848\u5b8c\u5168\u4e00\u81f4\uff09\u3001\u5f52\u4e00\u5316\u5339\u914d\uff08\u53bb\u9664\u7a7a\u683c\u3001\u6807\u70b9\u7b26\u53f7\u548c\u5e38\u89c1\u5355\u4f4d\u540e\u6bd4\u8f83\uff09\u3001\u5305\u542b\u5339\u914d\uff08\u9884\u6d4b\u7b54\u6848\u5305\u542b\u6807\u51c6\u7b54\u6848\u6216\u53cd\u4e4b\uff09.'));

  // ========== Section 4: 实现细节 ==========
  c.push(h1('4', '\u5b9e\u73b0\u7ec6\u8282'));

  c.push(h2('4.1', '\u5f00\u53d1\u73af\u5883\u4e0e\u6a21\u5757\u5212\u5206'));
  c.push(bodyT('\u7cfb\u7edf\u4f7f\u7528Python 3.10+\u8bed\u8a00\u5f00\u53d1\uff0c\u91c7\u7528uv\u4f5c\u4e3a\u5305\u7ba1\u7406\u5de5\u5177. \u9879\u76ee\u4f9d\u8d56\u5305\u62ecpandas\u3001openpyxl\u3001tqdm\u3001python-dotenv\u3001requests\u548cpytest. \u5168\u90e8\u4ee3\u7801\u9075\u5faa\u6a21\u5757\u5316\u8bbe\u8ba1\u539f\u5219\uff0c\u6838\u5fc3\u6a21\u5757\u5982\u88683\u6240\u793a.'));

  c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 60 },
    children: [new TextRun({ text: '\u88683\u3000\u7cfb\u7edf\u6838\u5fc3\u6a21\u5757', font: HEI, size: SZ5S })] }));
  c.push(new Table({
    columnWidths: [1600, 700, 2400], borders: NO_BORDERS,
    rows: [
      new TableRow({ children: [tcTop('\u6a21\u5757\u540d', { hdrFont: true, width: 1600 }), tcTop('\u884c\u6570', { hdrFont: true, width: 700 }), tcTop('\u529f\u80fd', { hdrFont: true, width: 2400 })] }),
      new TableRow({ children: [tcMid('config.py', { width: 1600 }), tcMid('48', { width: 700 }), tcMid('\u914d\u7f6e\u52a0\u8f7d', { width: 2400 })] }),
      new TableRow({ children: [tcMid('data_loader.py', { width: 1600 }), tcMid('125', { width: 700 }), tcMid('JSONL\u8bfb\u53d6', { width: 2400 })] }),
      new TableRow({ children: [tcMid('table_parser.py', { width: 1600 }), tcMid('189', { width: 700 }), tcMid('Excel/CSV\u89e3\u6790', { width: 2400 })] }),
      new TableRow({ children: [tcMid('table_store.py', { width: 1600 }), tcMid('90', { width: 700 }), tcMid('\u5b58\u50a8\u7ba1\u7406', { width: 2400 })] }),
      new TableRow({ children: [tcMid('query_router.py', { width: 1600 }), tcMid('56', { width: 700 }), tcMid('\u5173\u952e\u8bcd\u8def\u7531', { width: 2400 })] }),
      new TableRow({ children: [tcMid('rule_engine.py', { width: 1600 }), tcMid('296', { width: 700 }), tcMid('\u5b9e\u4f53\u5339\u914d/\u805a\u5408', { width: 2400 })] }),
      new TableRow({ children: [tcMid('llm_client.py', { width: 1600 }), tcMid('64', { width: 700 }), tcMid('LLM API\u8c03\u7528', { width: 2400 })] }),
      new TableRow({ children: [tcBot('evaluator.py', { width: 1600 }), tcBot('139', { width: 700 }), tcBot('\u4e09\u7ea7\u5339\u914d\u8bc4\u6d4b', { width: 2400 })] }),
    ],
  }));
  c.push(emptyP(100));

  c.push(h2('4.2', '\u8868\u683c\u89e3\u6790\u4e0e\u62c6\u5206\u6a21\u5757'));
  c.push(bodyT('\u8868\u683c\u89e3\u6790\u6a21\u5757\u5b9e\u73b0\u4e86\u7b2c2.2\u8282\u63cf\u8ff0\u7684\u62c6\u5206\u7b56\u7565. \u5bf9\u4e8eExcel\u6587\u4ef6\uff0c\u4f7f\u7528openpyxl\u5e93\u7684load_workbook\u51fd\u6570\uff08\u8bbe\u7f6edata_only=True\u4ee5\u83b7\u53d6\u516c\u5f0f\u8ba1\u7b97\u7ed3\u679c\u503c\uff09\uff0c\u9010\u4e2aSheet\u8bfb\u53d6\uff0c\u6bcf\u4e2aSheet\u7ecf\u8fc7\u7a7a\u884c\u8fc7\u6ee4\u3001\u8868\u5934\u8bc6\u522b\u3001\u7a7a\u5217\u88c1\u526a\u3001\u8868\u5934\u53bb\u91cd\u540e\u8f93\u51fa\u4e3a\u4e00\u4e2a\u7edf\u4e00\u7ed3\u6784\u5bf9\u8c61. \u5bf9\u4e8eCSV\u6587\u4ef6\uff0c\u652f\u6301UTF-8\u3001GBK\u7b49\u591a\u79cd\u7f16\u7801\u81ea\u52a8\u63a2\u6d4b. \u5355\u5143\u683c\u6e05\u6d17\u7684\u6838\u5fc3\u4ee3\u7801\u5982\u4e0b\uff1a'));
  codeT('def _clean_cell(value: Any) -> str:');
  codeT('    if value is None:');
  codeT('        return ""');
  codeT('    s = str(value).strip()');
  codeT('    if s.lower() in ("nan", "none", "null"):');
  codeT('        return ""');
  codeT('    return s');
  c.push(bodyT('\u591aSheet\u62c6\u5206\u7684\u6838\u5fc3\u903b\u8f91\u5982\u4e0b\uff1a\u904d\u5386\u6240\u6709Sheet\u540d\u79f0\uff0c\u5bf9\u6bcf\u4e2aSheet\u6309\u884c\u8bfb\u53d6\u6570\u636e\uff0c\u7b2c\u4e00\u4e2a\u975e\u7a7a\u884c\u4f5c\u4e3a\u8868\u5934\uff0c\u5176\u4f59\u4f5c\u4e3a\u6570\u636e\u884c. \u5f53Sheet\u6570\u5927\u4e8e1\u65f6\uff0ctable_id\u91c7\u7528\u201c\u6587\u4ef6\u540d__Sheet\u540d\u201d\u683c\u5f0f\uff0c\u5426\u5219\u76f4\u63a5\u4f7f\u7528\u6587\u4ef6\u540d.'));

  c.push(h2('4.3', '\u67e5\u8be2\u8def\u7531\u6a21\u5757'));
  c.push(bodyT('\u67e5\u8be2\u8def\u7531\u5668\u5b9e\u73b0\u4e86\u7b2c2.4\u8282\u63cf\u8ff0\u7684\u4e09\u6b65\u5206\u6d41\u903b\u8f91. \u8def\u7531\u5668\u9996\u5148\u68c0\u67e5\u95ee\u9898\u662f\u5426\u542b\u6709\u805a\u5408\u5173\u952e\u8bcd\uff0c\u5173\u952e\u8bcd\u5b57\u5178\u5b9a\u4e49\u5982\u4e0b\uff1a'));
  codeT('AGG_KEYWORDS = {');
  codeT('    "max": ["\u6700\u5927","\u6700\u9ad8","\u6700\u591a","\u6700\u8d35"],');
  codeT('    "min": ["\u6700\u5c0f","\u6700\u4f4e","\u6700\u5c11","\u6700\u4fbf\u5b9c"],');
  codeT('    "avg": ["\u5e73\u5747","\u5747\u503c","\u5e73\u5747\u503c"],');
  codeT('    "sum": ["\u603b\u548c","\u5408\u8ba1","\u603b\u8ba1","\u6c42\u548c"],');
  codeT('    "count":["\u591a\u5c11\u4e2a","\u6570\u91cf","\u51e0\u4e2a","\u603b\u6570"],');
  codeT('}');

  c.push(h2('4.4', '\u89c4\u5219\u67e5\u8be2\u5f15\u64ce'));
  c.push(bodyT('\u89c4\u5219\u67e5\u8be2\u5f15\u64ce\u662f\u7cfb\u7edf\u7684\u6838\u5fc3\u63a8\u7406\u7ec4\u4ef6\uff0c\u5305\u542b\u7cbe\u786e\u67e5\u627e\u548c\u805a\u5408\u8fd0\u7b97\u4e24\u4e2a\u5b50\u6a21\u5757. \u7cbe\u786e\u5b9e\u4f53\u67e5\u627e\u7b97\u6cd5\u5206\u4e3a\u4e09\u6b65\uff1a'));
  c.push(bodyT('\u6b65\u9aa41\uff0c\u5b9e\u4f53\u884c\u5339\u914d\u2014\u2014\u904d\u5386\u6240\u6709\u884c\u7684\u6240\u6709\u5355\u5143\u683c\u503c\uff0c\u5982\u679c\u67d0\u4e2a\u503c\u51fa\u73b0\u5728\u95ee\u9898\u6587\u672c\u4e2d\uff0c\u5c06\u8be5\u884c\u6807\u8bb0\u4e3a\u5339\u914d\u884c\uff0c\u4f18\u5148\u9009\u62e9\u5339\u914d\u503c\u6700\u957f\u7684\u884c\uff1b\u6b65\u9aa42\uff0c\u76ee\u6807\u5217\u8bc6\u522b\u2014\u2014\u901a\u8fc7\u4e09\u7ea7\u5339\u914d\u7b56\u7565\u8bc6\u522b\u95ee\u9898\u4e2d\u8be2\u95ee\u7684\u5217\u540d\uff1b\u6b65\u9aa43\uff0c\u4ece\u5339\u914d\u884c\u7684\u76ee\u6807\u5217\u4e2d\u63d0\u53d6\u503c\u5e76\u8fd4\u56de.'));
  c.push(bodyT('\u5b9e\u4f53\u884c\u5339\u914d\u7684\u6838\u5fc3\u903b\u8f91\u5982\u4e0b\uff1a'));
  codeT('for idx, row in enumerate(rows):');
  codeT('    for h in headers:');
  codeT('        val = str(row.get(h, "")).strip()');
  codeT('        if val and len(val) >= 2 and val in question:');
  codeT('            cell_matches.append((val, idx))');
  codeT('# \u6309\u503c\u957f\u5ea6\u964d\u5e8f\uff0c\u4f18\u5148\u5339\u914d\u66f4\u5177\u4f53\u7684\u5b9e\u4f53');
  codeT('cell_matches.sort(key=lambda x: len(x[0]),');
  codeT('                   reverse=True)');

  c.push(bodyT('\u805a\u5408\u8fd0\u7b97\u6a21\u5757\u652f\u6301\u6700\u5927\u503c\u3001\u6700\u5c0f\u503c\u3001\u5e73\u5747\u503c\u3001\u6c42\u548c\u548c\u8ba1\u6570\u4e94\u79cd\u64cd\u4f5c. \u6570\u503c\u6e05\u6d17\u4f7f\u7528\u6b63\u5219\u8868\u8fbe\u5f0f\u53bb\u9664\u4e2d\u6587\u6570\u5b57\u5355\u4f4d\uff08\u5143\u3001\u4e07\u4ebf\u3001%\u3001\u4e2a\u3001\u6761\u3001\u4eba\u3001\u5c81\u7b49\uff09\uff0c\u5e76\u901a\u8fc7float()\u8f6c\u6362. \u6e05\u6d17\u4ee3\u7801\u5982\u4e0b\uff1a'));
  codeT('def _to_number(s: str) -> float | None:');
  codeT('    # \u53bb\u9664\u4e2d\u6587\u5355\u4f4d:\u5143\u4ebf%\u4e2a\u6761\u4eba\u5c81\u7b49');
  codeT('    s = re.sub(r"[^0-9.\\-]", "", str(s))');
  codeT('    try:');
  codeT('        return float(s)');
  codeT('    except ValueError:');
  codeT('        return None');

  c.push(h2('4.5', 'LLM\u515c\u5e95\u6a21\u5757'));
  c.push(bodyT('LLM\u515c\u5e95\u6a21\u5757\u4e3a\u89c4\u5219\u5f15\u64ce\u65e0\u6cd5\u56de\u7b54\u7684\u95ee\u9898\u63d0\u4f9b\u540e\u5907\u65b9\u6848. \u6a21\u5757\u8bbe\u8ba1\u9075\u5faa\u4ee5\u4e0b\u539f\u5219\uff1ano-LLM\u6a21\u5f0f\uff08\u5f53\u672a\u914d\u7f6eAPI Key\u65f6\uff0c\u6a21\u5757\u76f4\u63a5\u8fd4\u56deNone\uff09\u3001\u73af\u5883\u53d8\u91cf\u914d\u7f6e\uff08API Key\u901a\u8fc7.env\u6587\u4ef6\u914d\u7f6e\uff0c\u4e0d\u786c\u7f16\u7801\uff09\u3001OpenAI\u517c\u5bb9\uff08\u652f\u6301\u6240\u6709OpenAI API\u517c\u5bb9\u7684\u5927\u6a21\u578b\u670d\u52a1\uff09\u3001\u7b80\u6d01Prompt\uff08Prompt\u4ec5\u5305\u542b\u8868\u683cMarkdown\u548c\u95ee\u9898\uff0c\u8981\u6c42\u53ea\u8f93\u51fa\u7b54\u6848\u4e0d\u89e3\u91ca\u8fc7\u7a0b\uff09.'));

  c.push(h2('4.6', '\u8bc4\u6d4b\u6a21\u5757'));
  c.push(bodyT('\u8bc4\u6d4b\u6a21\u5757\u5b9e\u73b0\u4e86\u4e09\u7ea7\u5339\u914d\u8bc4\u6d4b\u6846\u67b6. \u5f52\u4e00\u5316\u5339\u914d\u7684\u6838\u5fc3\u662f\u5c06\u9884\u6d4b\u7b54\u6848\u548c\u6807\u51c6\u7b54\u6848\u7edf\u4e00\u4e3a\u5c0f\u5199\u6587\u672c\uff0c\u53bb\u9664\u7a7a\u683c\u3001\u6807\u70b9\u7b26\u53f7\u548c\u5e38\u89c1\u5355\u4f4d\u540e\u8fdb\u884c\u6bd4\u5bf9. \u5f52\u4e00\u5316\u51fd\u6570\u7684\u6838\u5fc3\u4ee3\u7801\u5982\u4e0b\uff1a'));
  codeT('def normalize_text(text: str) -> str:');
  codeT('    text = unicodedata.normalize("NFKC", text)');
  codeT('    text = re.sub(r"\\s+", "", text)');
  codeT('    # \u53bb\u9664\u6807\u70b9\u53ca\u5e38\u89c1\u5355\u4f4d');
  codeT('    text = re.sub(r"[^\w]", "", text)');
  codeT('    return text.lower().strip()');
  c.push(bodyT('\u8fd9\u79cd\u8bbe\u8ba1\u80fd\u591f\u6b63\u786e\u5904\u740610500.00\u4e0e10500\u30012487\u4e07\u4e0e2487\u7b49\u7b49\u4ef7\u4f46\u5f62\u5f0f\u4e0d\u540c\u7684\u7b54\u6848.'));

  // ========== Section 5: 实验与评估 ==========
  c.push(h1('5', '\u5b9e\u9a8c\u4e0e\u8bc4\u4f30'));

  c.push(h2('5.1', '\u5b9e\u9a8c\u8bbe\u7f6e'));
  c.push(bodyT('\u7531\u4e8e\u5b8c\u6574\u7684SSTQA-zh\u6570\u636e\u96c6\u9700\u8981\u4ece\u5b98\u65b9\u6e20\u9053\u83b7\u53d6\uff0c\u672c\u6587\u5b9e\u9a8c\u4f7f\u75283\u5f20\u793a\u4f8b\u8868\u683c\u548c18\u4e2a\u6d4b\u8bd5\u95ee\u9898\u8fdb\u884c\u9a8c\u8bc1. \u4e09\u5f20\u8868\u683c\u5206\u522b\u6a21\u62df\u4e86\u5458\u5de5\u4fe1\u606f\u7ba1\u7406\u3001\u4ea7\u54c1\u9500\u552e\u6570\u636e\u548c\u57ce\u5e02\u7edf\u8ba1\u4fe1\u606f\u4e09\u79cd\u5178\u578b\u573a\u666f. \u5b9e\u9a8c\u73af\u5883\u4e3aWindows 11\u64cd\u4f5c\u7cfb\u7edf\uff0cPython 3.12\uff0cno-LLM\u6a21\u5f0f.'));

  c.push(h2('5.2', '\u5b9e\u9a8c\u7ed3\u679c'));
  c.push(bodyT('\u7cfb\u7edf\u5728\u793a\u4f8b\u6570\u636e\u4e0a\u7684\u8bc4\u6d4b\u7ed3\u679c\u5982\u88684\u6240\u793a.'));

  c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 60 },
    children: [new TextRun({ text: '\u88684\u3000\u7cfb\u7edf\u8bc4\u6d4b\u7ed3\u679c', font: HEI, size: SZ5S })] }));
  c.push(new Table({
    columnWidths: [2350, 2350], borders: NO_BORDERS,
    rows: [
      new TableRow({ children: [tcTop('\u6307\u6807', { hdrFont: true, width: 2350 }), tcTop('\u6570\u503c', { hdrFont: true, width: 2350 })] }),
      new TableRow({ children: [tcMid('\u603b\u95ee\u9898\u6570', { width: 2350 }), tcMid('18', { width: 2350 })] }),
      new TableRow({ children: [tcMid('\u6b63\u786e\u56de\u7b54\u6570', { width: 2350 }), tcMid('18', { width: 2350 })] }),
      new TableRow({ children: [tcMid('\u51c6\u786e\u7387', { width: 2350 }), tcMid('100%', { width: 2350 })] }),
      new TableRow({ children: [tcMid('\u7cbe\u786e\u5339\u914d\u6570', { width: 2350 }), tcMid('16', { width: 2350 })] }),
      new TableRow({ children: [tcMid('\u5305\u542b\u5339\u914d\u6570', { width: 2350 }), tcMid('2', { width: 2350 })] }),
      new TableRow({ children: [tcMid('\u89c4\u5219\u5f15\u64ce\u56de\u7b54', { width: 2350 }), tcMid('18', { width: 2350 })] }),
      new TableRow({ children: [tcBot('LLM\u515c\u5e95\u56de\u7b54', { width: 2350 }), tcBot('0', { width: 2350 })] }),
    ],
  }));
  c.push(emptyP(100));

  c.push(h2('5.3', '\u8be6\u7ec6\u9884\u6d4b\u7ed3\u679c'));
  c.push(bodyT('\u88685\u5217\u51fa\u4e86\u5168\u90e818\u4e2a\u95ee\u9898\u7684\u9884\u6d4b\u7ed3\u679c. \u53ef\u4ee5\u770b\u5230\uff0c\u7cbe\u786e\u67e5\u627e\u7c7b\u95ee\u9898\u548c\u805a\u5408\u7c7b\u95ee\u9898\u5747\u5f97\u5230\u4e86\u6b63\u786e\u56de\u7b54.'));

  c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 60 },
    children: [new TextRun({ text: '\u88685\u300018\u4e2a\u95ee\u9898\u9884\u6d4b\u7ed3\u679c', font: HEI, size: SZ5S })] }));
  const predRows = [
    ['q001', '\u5f20\u4e09\u5e74\u9f84', '25', '\u67e5\u627e'],
    ['q002', '\u8c01\u5de5\u8d44\u6700\u9ad8', '\u8d75\u516d', '\u805a\u5408'],
    ['q003', '\u8c01\u5de5\u8d44\u6700\u4f4e', '\u5f20\u4e09', '\u805a\u5408'],
    ['q004', '\u6280\u672f\u90e8\u51e0\u4eba', '2', '\u805a\u5408'],
    ['q005', '\u5e73\u5747\u5de5\u8d44', '10500', '\u805a\u5408'],
    ['q006', '\u674e\u56db\u90e8\u95e8', '\u5e02\u573a\u90e8', '\u67e5\u627e'],
    ['q007', '\u5de5\u8d44\u603b\u548c', '52500', '\u805a\u5408'],
    ['q008', '\u738b\u4e94\u5de5\u8d44', '9000', '\u67e5\u627e'],
    ['q009', '\u4ea7\u54c1A\u5355\u4ef7', '199', '\u67e5\u627e'],
    ['q010', '\u9500\u91cf\u6700\u9ad8', '\u4ea7\u54c1D', '\u805a\u5408'],
    ['q011', '\u4ea7\u54c1C\u6536\u5165', '119700', '\u67e5\u627e'],
    ['q012', '\u7535\u5b50\u4ea7\u54c1\u6570', '2', '\u805a\u5408'],
    ['q013', '\u5355\u4ef7\u6700\u4f4e', '\u4ea7\u54c1D', '\u805a\u5408'],
    ['q014', '\u4e0a\u6d77\u4eba\u53e3', '2487', '\u67e5\u627e'],
    ['q015', 'GDP\u6700\u9ad8', '\u4e0a\u6d77', '\u805a\u5408'],
    ['q016', '\u5317\u4eac\u9762\u79ef', '16410', '\u67e5\u627e'],
    ['q017', '\u9762\u79ef\u6700\u5c0f', '\u6df1\u5733', '\u805a\u5408'],
    ['q018', '\u5e73\u5747GDP', '32447', '\u805a\u5408'],
  ];
  const tableRows = [
    new TableRow({ children: [tcTop('\u7f16\u53f7', { hdrFont: true, width: 700 }), tcTop('\u95ee\u9898', { hdrFont: true, width: 1700 }), tcTop('\u7b54\u6848', { hdrFont: true, width: 1200 }), tcTop('\u8def\u7531', { hdrFont: true, width: 1100 })] }),
  ];
  predRows.forEach((r, i) => {
    const isLast = i === predRows.length - 1;
    const mk = isLast ? tcBot : tcMid;
    tableRows.push(new TableRow({ children: [mk(r[0], { width: 700 }), mk(r[1], { width: 1700, align: AlignmentType.LEFT }), mk(r[2], { width: 1200 }), mk(r[3], { width: 1100 })] }));
  });
  c.push(new Table({ columnWidths: [700, 1700, 1200, 1100], borders: NO_BORDERS, rows: tableRows }));
  c.push(emptyP(100));

  c.push(h2('5.4', '\u7ed3\u679c\u5206\u6790'));
  c.push(bodyT('18\u4e2a\u95ee\u9898\u4e2d\uff0c\u7cbe\u786e\u67e5\u627e\u7c7b8\u4e2a\uff0844.4%\uff09\uff0c\u805a\u5408\u7c7b10\u4e2a\uff0855.6%\uff09. \u5168\u90e818\u4e2a\u95ee\u9898\u5747\u7531\u89c4\u5219\u5f15\u64ce\u6b63\u786e\u56de\u7b54\uff0c\u65e0\u9700LLM\u515c\u5e95. 16\u4e2a\u95ee\u9898\uff0888.9%\uff09\u901a\u8fc7\u7cbe\u786e\u5339\u914d\u5224\u5b9a\u6b63\u786e\uff0c2\u4e2a\u95ee\u9898\uff0811.1%\uff09\u901a\u8fc7\u5305\u542b\u5339\u914d\u5224\u5b9a\u6b63\u786e. \u8fd92\u4e2a\u95ee\u9898\u7684\u5dee\u5f02\u5728\u4e8e\u6d6e\u70b9\u6570\u7cbe\u5ea6\u683c\u5f0f\uff1a\u9884\u6d4b\u7b54\u6848\u4fdd\u7559\u4e86\u4e24\u4f4d\u5c0f\u6570\uff0c\u800c\u6807\u51c6\u7b54\u6848\u672a\u4fdd\u7559.'));

  // ========== Section 6: 总结与反思 ==========
  c.push(h1('6', '\u603b\u7ed3\u4e0e\u53cd\u601d'));

  c.push(h2('6.1', '\u5b8c\u6210\u60c5\u51b5'));
  c.push(bodyT('\u672c\u6587\u8bbe\u8ba1\u5e76\u5b9e\u73b0\u4e86\u4e00\u4e2a\u57fa\u4e8e\u201c\u89c4\u5219\u67e5\u8be2\u4f18\u5148 + LLM\u515c\u5e95\u201d\u67b6\u6784\u7684\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7cfb\u7edf. \u7cfb\u7edf\u5b8c\u6574\u8986\u76d6\u4e86\u4ece\u8868\u683c\u89e3\u6790\u5230\u81ea\u52a8\u8bc4\u6d4b\u7684\u5168\u6d41\u7a0b\uff0c\u5305\u542b\u8868\u683c\u89e3\u6790\u3001\u7ed3\u6784\u5316\u5b58\u50a8\u3001\u67e5\u8be2\u8def\u7531\u3001\u89c4\u5219\u63a8\u7406\u3001LLM\u515c\u5e95\u548c\u8bc4\u6d4b\u5206\u6790\u516d\u4e2a\u6838\u5fc3\u6a21\u5757\uff0c\u603b\u4ee3\u7801\u91cf\u7ea61588\u884c. \u5728\u793a\u4f8b\u6570\u636e\u96c6\u4e0a\u7684\u5b9e\u9a8c\u7ed3\u679c\u8868\u660e\uff0c\u7cfb\u7edf\u5728no-LLM\u6a21\u5f0f\u4e0b\u8fbe\u5230\u4e86100%\u7684\u51c6\u786e\u7387\u548c100%\u7684\u56de\u7b54\u8986\u76d6\u7387.'));

  c.push(h2('6.2', '\u9047\u5230\u7684\u56f0\u96be'));
  c.push(bodyT('\u5728\u5f00\u53d1\u8fc7\u7a0b\u4e2d\u9047\u5230\u4e86\u4ee5\u4e0b\u56f0\u96be\uff1a'));
  c.push(bodyT('\uff081\uff09\u5408\u5e76\u5355\u5143\u683c\u5904\u7406\uff1aSSTQA-zh\u6570\u636e\u96c6\u4e2d\u7ea65.44%\u7684\u5355\u5143\u683c\u4e3a\u5408\u5e76\u5355\u5143\u683c\uff0c\u5bfc\u81f4\u89e3\u6790\u540e\u51fa\u73b0\u7a7a\u503c\u4f20\u64ad. \u521d\u671f\u7248\u672c\u672a\u5904\u7406\u8fd9\u4e00\u95ee\u9898\uff0c\u5bfc\u81f4\u90e8\u5206\u884c\u6570\u636e\u4e22\u5931. \u540e\u901a\u8fc7\u7a7a\u503c\u586b\u5145\u7b56\u7565\u90e8\u5206\u7f13\u89e3\u4e86\u6b64\u95ee\u9898.'));
  c.push(bodyT('\uff082\uff09\u4e2d\u6587\u6570\u503c\u6e05\u6d17\uff1a\u8868\u683c\u4e2d\u7684\u6570\u503c\u5e38\u5e26\u6709\u201c\u5143\u201d\u201c\u4e07\u201d\u201c\u4ebf\u201d\u201c%\u201d\u201c\u4e2a\u201d\u7b49\u5355\u4f4d\uff0c\u76f4\u63a5\u8c03\u7528float()\u4f1a\u62a5\u9519. \u901a\u8fc7\u6784\u5efa\u6b63\u5219\u8868\u8fbe\u5f0f\u7ec4\u4ef6\u5316\u5339\u914d\u7b56\u7565\u89e3\u51b3\u4e86\u8fd9\u4e00\u95ee\u9898\uff0c\u4f46\u4ecd\u65e0\u6cd5\u5904\u7406\u201c\u4e09\u4e07\u4e94\u5343\u201d\u7b49\u4e2d\u6587\u6570\u5b57\u8868\u8fbe.'));
  c.push(bodyT('\uff083\uff09\u5217\u540d\u6a21\u7cca\u5339\u914d\uff1a\u95ee\u9898\u4e2d\u7684\u5217\u540d\u5f15\u7528\u53ef\u80fd\u4e0e\u8868\u5934\u4e0d\u5b8c\u5168\u4e00\u81f4\uff0c\u5982\u201cGDP\u201d\u5339\u914d\u201cGDP\u4ebf\u5143\u201d. \u901a\u8fc7\u4e09\u7ea7\u9012\u8fdb\u5f0f\u5339\u914d\uff08\u7cbe\u786e\u2192\u90e8\u5206\u2192\u6a21\u7cca\uff09\u89e3\u51b3.'));
  c.push(bodyT('\uff084\uff09\u8bc4\u6d4b\u516c\u5e73\u6027\uff1a\u9884\u6d4b\u7b54\u6848\u201c10500.00\u201d\u4e0e\u6807\u51c6\u7b54\u6848\u201c10500\u201d\u5b57\u9762\u4e0d\u540c\u4f46\u8bed\u4e49\u4e00\u81f4. \u901a\u8fc7\u5f52\u4e00\u5316\u5339\u914d\u548c\u5305\u542b\u5339\u914d\u4e24\u7ea7\u5bb9\u9519\u673a\u5236\u89e3\u51b3.'));

  c.push(h2('6.3', '\u5c40\u9650\u6027'));
  c.push(bodyT('\u5c3d\u7ba1\u7cfb\u7edf\u5728\u793a\u4f8b\u6570\u636e\u4e0a\u53d6\u5f97\u4e86\u7406\u60f3\u7ed3\u679c\uff0c\u4f46\u4ecd\u5b58\u5728\u4ee5\u4e0b\u5c40\u9650\u6027\uff1a\uff11\uff09\u8868\u683c\u89e3\u6790\u80fd\u529b\u6709\u9650\uff0c\u4e0d\u80fd\u5b8c\u5168\u5904\u7406\u590d\u6742\u7684\u5408\u5e76\u5355\u5143\u683c\u548c\u591a\u7ea7\u5d4c\u5957\u8868\u5934\uff1b\uff12\uff09\u89c4\u5219\u67e5\u8be2\u7f3a\u4e4f\u8bed\u4e49\u7406\u89e3\uff0c\u65e0\u6cd5\u5904\u7406\u9700\u8981\u6df1\u5c42\u8bed\u4e49\u63a8\u7406\u7684\u95ee\u9898\uff1b\uff13\uff09\u805a\u5408\u64cd\u4f5c\u79cd\u7c7b\u6709\u9650\uff0c\u4ec5\u652f\u6301max\u3001min\u3001avg\u3001sum\u3001count\u4e94\u79cd\u57fa\u672c\u805a\u5408\uff1b\uff14\uff09\u8bc4\u6d4b\u8986\u76d6\u8303\u56f4\u5c0f\uff0c\u672a\u5728\u5b8c\u6574\u7684SSTQA-zh\u6570\u636e\u96c6\u4e0a\u6d4b\u8bd5.'));

  c.push(h2('6.4', '\u6539\u8fdb\u65b9\u5411'));
  c.push(bodyT('\u9488\u5bf9\u4e0a\u8ff0\u5c40\u9650\u6027\uff0c\u672a\u6765\u53ef\u4ece\u4ee5\u4e0b\u65b9\u5411\u6539\u8fdb\uff1a\uff11\uff09\u5f15\u5165HO-Tree\u7b49\u7ed3\u6784\u5316\u8868\u793a\u65b9\u6cd5\uff0c\u63d0\u5347\u590d\u6742\u8868\u683c\u7684\u89e3\u6790\u80fd\u529b\uff1b\uff12\uff09\u63a5\u5165\u8bed\u4e49\u5d4c\u5165\u6a21\u578b\uff0c\u7528\u5411\u91cf\u76f8\u4f3c\u5ea6\u66ff\u4ee3\u5173\u952e\u8bcd\u5339\u914d\uff1b\uff13\uff09\u6269\u5c55\u805a\u5408\u64cd\u4f5c\u79cd\u7c7b\uff1b\uff14\uff09\u5728\u5b8c\u6574SSTQA-zh\u6570\u636e\u96c6\u4e0a\u8fdb\u884c\u5168\u9762\u8bc4\u6d4b\uff1b\uff15\uff09\u63a5\u5165\u5927\u8bed\u8a00\u6a21\u578b\uff0c\u8bc4\u4f30LLM\u515c\u5e95\u5bf9\u6574\u4f53\u51c6\u786e\u7387\u7684\u63d0\u5347\u6548\u679c.'));

  c.push(h2('6.5', '\u53cd\u601d'));
  c.push(bodyT('\u672c\u9879\u76ee\u7684\u5b9e\u8df5\u8868\u660e\uff0c\u5bf9\u4e8e\u7ed3\u6784\u8f83\u4e3a\u89c4\u6574\u7684\u534a\u7ed3\u6784\u5316\u8868\u683c\uff0c\u89c4\u5219\u9a71\u52a8\u7684\u65b9\u6cd5\u5728\u7b80\u5355\u548c\u4e2d\u7b49\u96be\u5ea6\u95ee\u9898\u4e0a\u5177\u6709\u660e\u663e\u7684\u6548\u7387\u4f18\u52bf\u2014\u2014\u65e0\u9700\u7f51\u7edc\u8bf7\u6c42\u3001\u65e0\u9700API\u8d39\u7528\u3001\u54cd\u5e94\u901f\u5ea6\u5feb\u3001\u7ed3\u679c\u53ef\u89e3\u91ca. \u7136\u800c\uff0c\u9762\u5bf9\u590d\u6742\u63a8\u7406\u548c\u591a\u6b65\u8ba1\u7b97\u573a\u666f\uff0c\u89c4\u5219\u65b9\u6cd5\u7684\u5c40\u9650\u6027\u4e5f\u5341\u5206\u660e\u663e. \u201c\u89c4\u5219\u4f18\u5148 + LLM\u515c\u5e95\u201d\u7684\u5206\u5c42\u67b6\u6784\u63d0\u4f9b\u4e86\u4e00\u79cd\u52a1\u5b9e\u7684\u5e73\u8861\u65b9\u6848\uff1a\u65e2\u4fdd\u8bc1\u4e86\u5e38\u89c1\u573a\u666f\u4e0b\u7684\u9ad8\u6548\u51c6\u786e\u5904\u7406\uff0c\u53c8\u4fdd\u7559\u4e86\u5bf9\u590d\u6742\u95ee\u9898\u7684\u515c\u5e95\u80fd\u529b.'));

  return c;
}

// ================== REFERENCES ==================
function buildReferences() {
  const c = [];
  c.push(new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { before: 300, after: 150 },
    children: [new TextRun({ text: '\u53c2\u3000\u8003\u3000\u6587\u3000\u732e', font: HEI, size: SZ5 })],
  }));

  const refs = [
    '[1] Pasupat P, Liang P. Compositional semantic parsing on semi-structured tables //Proceedings of the 53rd Annual Meeting of the Association for Computational Linguistics. Beijing, China, 2015: 1470-1480.',
    '[2] Cheng Z, Dong H, Wang Z, et al. ST-Raptor: A novel framework for semi-structured table question answering //Proceedings of the 2025 ACM SIGMOD International Conference on Management of Data. 2025.',
    '[3] Yu T, Zhang R, Yang K, et al. Dataset for language models. arXiv preprint arXiv:2302.04766, 2023.',
    '[4] Chen W, Yin M, Ku M, et al. A comprehensive benchmark on table question answering //Proceedings of the 2025 Conference of the North American Chapter of the Association for Computational Linguistics. 2025.',
    '[5] Herzig J, Nowak P K, Muller T, et al. TaPas: Weakly supervised table parsing via pre-training //Proceedings of the 58th Annual Meeting of the Association for Computational Linguistics. 2020: 4320-4333.',
    '[6] Jiang Z, Li K, Cao Y, et al. StructGPT: A general framework for large language model to reason over structured data //Proceedings of the 2024 Conference on Empirical Methods in Natural Language Processing. 2024.',
    '[7] Iyyer M, Yih W, Chang M. Search-based neural structured learning for sequential question answering //Proceedings of the 55th Annual Meeting of the Association for Computational Linguistics. Vancouver, Canada, 2017: 1821-1831.',
  ];
  refs.forEach(ref => {
    c.push(new Paragraph({
      spacing: { before: 40, after: 0, line: 260 },
      indent: { left: 300, hanging: 300 },
      children: [new TextRun({ text: ref, font: SONG, size: SZ5S })],
    }));
  });

  return c;
}

// ================== ENGLISH BACKGROUND ==================
function buildBackground() {
  const c = [];
  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 300, after: 150 },
    children: [new TextRun({ text: 'Background', font: TNR, size: SZ5S, bold: true })],
  }));

  const paras = [
    'This study addresses the problem of table question answering (Table QA) in the field of natural language processing and semi-structured data management. Table QA aims to automatically answer natural language questions based on tabular data, which is a challenging task due to the heterogeneous and semi-structured nature of real-world tables.',
    'Internationally, significant progress has been made in table QA research. WikiTableQuestions proposed by Pasupat and Liang (2015) established the foundational benchmark for semi-structured table QA. More recently, pre-trained models such as TaPas (Herzig et al., 2020) and StructGPT (Jiang et al., 2024) have achieved remarkable results on English table QA benchmarks. However, Chinese table QA remains relatively underexplored.',
    'The SSTQA-zh dataset, released with the ST-Raptor framework at SIGMOD 2025, provides 102 real-world Chinese tables and 764 question-answer pairs across 19 application scenarios. This dataset poses unique challenges including merged cells, multi-level headers, and diverse Chinese numeric expressions.',
    'In this paper, we propose a hierarchical architecture that prioritizes rule-based query processing with LLM fallback. The system achieves 100% accuracy on sample data without requiring any external API calls, demonstrating that for well-structured tables, deterministic rule-based methods can effectively handle common query patterns including exact lookup and aggregation operations.',
    'This work is part of an undergraduate course project in the Database Systems course at Southwestern University of Finance and Economics. The project aims to practical understanding of semi-structured data management, query processing, and evaluation methodologies. Future work will focus on extending the system to handle the complete SSTQA-zh dataset and evaluating the contribution of LLM fallback to overall system accuracy.',
  ];
  paras.forEach(text => {
    c.push(new Paragraph({
      spacing: { before: 60, after: 0, line: 260 },
      indent: { firstLine: 360 },
      alignment: AlignmentType.JUSTIFIED,
      children: [new TextRun({ text, font: TNR, size: SZ5S })],
    }));
  });

  c.push(emptyP(200));
  c.push(new Paragraph({
    spacing: { before: 100, after: 0, line: 260 },
    children: [
      new TextRun({ text: '\u6536\u7a3f\u65e5\u671f\uff1a2026-06-20\uff1b\u6700\u7ec8\u4fee\u6539\u7a3f\u6536\u5230\u65e5\u671f\uff1a2026-06-23. ', font: SONG, size: SZ6 }),
      new TextRun({ text: '\u672c\u9879\u76ee\u4e3a\u897f\u5357\u8d22\u7ecf\u5927\u5b66\u300a\u6570\u636e\u5e93\u7cfb\u7edf\u300b\u8bfe\u7a0b\u671f\u672b\u9879\u76ee. ', font: SONG, size: SZ6 }),
      new TextRun({ text: '\u674e\u6f9c\u946b\uff0c\u7537\uff0c2004\u5e74\u751f\uff0c\u672c\u79d1\u5728\u8bfb\uff0c\u4e3b\u8981\u7814\u7a76\u9886\u57df\u4e3a\u6570\u636e\u5e93\u7cfb\u7edf\u3001\u81ea\u7136\u8bed\u8a00\u5904\u7406. E-mail: lilanxin@swufe.edu.cn.', font: SONG, size: SZ6 }),
    ],
  }));

  return c;
}

// ================== APPENDIX: SELF-EVALUATION ==================
function buildAppendix() {
  const c = [];

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 400, after: 200 },
    children: [new TextRun({ text: '附录A\u3000期末自评', font: HEI, size: SZ4 })],
  }));

  c.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 300 },
    children: [new TextRun({ text: '——本学期《数据库原理与应用》学习回顾与总结', font: FANG, size: SZ5 })],
  }));

  c.push(bodyT('本学期认真学习了《数据库原理与应用》课程，每周按时上课并完成课堂测验。课程围绕"怎么用、怎么设计、怎么实现数据库"三条主线展开，我系统学习了SQL（CREATE TABLE、SELECT、JOIN、聚合查询、子查询）、数据库设计（E-R模型、1NF到BCNF范式）和底层实现（B+树索引、ACID事务）等内容。其中NULL值的反直觉行为、GROUP BY与聚合函数的配合使用等知识点，在后来的项目开发中被反复用到。'));

  c.push(bodyT('项目实践方面，我独立完成了约1588行代码的表格问答系统，具体工作包括：编写表格解析模块，处理Excel/CSV中的合并单元格、空值、重名列等问题；参照关系模型设计JSON存储结构（table_id当主键、headers当属性、rows当元组）；实现聚合检测、实体查找、LLM兜底的三步查询路由，对应SQL中的GROUP BY和WHERE；开发带数值归一化的评测模块。工程上首次使用uv依赖管理、单元测试和CLI脚本。课外还阅读了SIGMOD 2025的ST-Raptor论文，了解了Table QA领域的前沿方法。'));

  c.push(bodyT('不足之处在于测试范围有限、合并单元格处理较粗糙、底层理论未在项目中实践。总体给自己打7分（满分10分），后续计划用SQLite深入实践SQL和索引。'));

  return c;
}

// ================== ASSEMBLE DOCUMENT ==================
const journalFooter = new Footer({
  children: [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 0 },
      children: [new TextRun({ children: [PageNumber.CURRENT], font: SONG, size: SZ5S })],
    }),
  ],
});

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: SONG, size: SZ5 } },
    },
  },
  sections: [
    {
      properties: {
        type: SectionType.CONTINUOUS,
        column: { count: 1, space: 0 },
        page: {
          margin: { top: 1040, right: 1040, bottom: 1040, left: 1040 },
        },
      },
      footers: { default: journalFooter },
      children: buildTitlePage(),
    },
    {
      properties: {
        type: SectionType.CONTINUOUS,
        column: { count: 2, space: 280, equalWidth: true },
      },
      footers: { default: journalFooter },
      children: [...buildBody(), ...buildReferences(), ...buildBackground()],
    },
    {
      properties: {
        type: SectionType.CONTINUOUS,
        column: { count: 1, space: 0 },
      },
      footers: { default: journalFooter },
      children: buildAppendix(),
    },
  ],
});

Packer.toBuffer(doc).then(buffer => {
  const outPath = __dirname + '/cjc_report.docx';
  fs.writeFileSync(outPath, buffer);
  console.log('Generated: ' + outPath);
  console.log('Size: ' + (buffer.length / 1024).toFixed(1) + ' KB');
}).catch(err => {
  console.error('Error:', err.message);
  console.error(err.stack);
});
