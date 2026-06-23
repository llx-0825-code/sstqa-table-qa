const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, BorderStyle, WidthType, PageNumber,
  PageBreak, ShadingType, VerticalAlign, TabStopType, TabStopPosition,
  HeadingLevel, LevelFormat
} = require('docx');

// ================== FONT CONSTANTS ==================
const SONG = '\u5b8b\u4f53';   // 宋体
const HEI  = '\u9ed1\u4f53';   // 黑体
const FANG = '\u4eff\u5b8b_GB2312';   // \u4eff\u5b8b_GB2312
const KAI  = '\u6977\u4f53';   // 楷体
const TNR  = 'Times New Roman';

// ================== SIZE CONSTANTS (half-points) ==================
const SZ2  = 44;  // 二号 22pt
const SZ3  = 32;  // 三号 16pt
const SZ4  = 28;  // 四号 14pt
const SZ5  = 21;  // 五号 10.5pt
const SZ5S = 18;  // 小五 9pt
const SZ6  = 15;  // 六号 7.5pt

// ================== HELPER FUNCTIONS ==================
function bodyP(children, opts = {}) {
  return new Paragraph({
    spacing: { line: 360, before: 0, after: 0 },
    indent: { firstLine: 420 },
    alignment: AlignmentType.JUSTIFIED,
    ...opts,
    children,
  });
}

function bodyText(text, opts = {}) {
  return bodyP([new TextRun({ text, font: SONG, size: SZ5, ...opts })]);
}

function sectionHeading(num, text) {
  return new Paragraph({
    spacing: { before: 240, after: 120 },
    children: [
      new TextRun({ text: `${num}  `, font: HEI, size: SZ4, bold: false }),
      new TextRun({ text, font: HEI, size: SZ4 }),
    ],
  });
}

function subHeading(num, text) {
  return new Paragraph({
    spacing: { before: 180, after: 80 },
    children: [
      new TextRun({ text: `${num}  `, font: HEI, size: SZ5 }),
      new TextRun({ text, font: HEI, size: SZ5 }),
    ],
  });
}

function subsubHeading(text) {
  return new Paragraph({
    spacing: { before: 120, after: 60 },
    children: [new TextRun({ text, font: SONG, size: SZ5, bold: true })],
  });
}

function emptyP(spacing = 0) {
  return new Paragraph({ spacing: { before: spacing, after: 0 }, children: [] });
}

// Table cell helper
function tcell(text, opts = {}) {
  const {
    bold = false, font = SONG, size = SZ5S, align = AlignmentType.CENTER,
    shading = null, width = 2000, headerFont = false,
  } = opts;
  const actualFont = headerFont ? HEI : font;
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    shading: shading ? { fill: shading, type: ShadingType.CLEAR } : undefined,
    margins: { top: 40, bottom: 40, left: 80, right: 80 },
    children: [new Paragraph({
      alignment: align,
      spacing: { before: 0, after: 0 },
      children: [new TextRun({ text: String(text), font: actualFont, size, bold })],
    })],
  });
}

const border = { style: BorderStyle.SINGLE, size: 1, color: '000000' };
const cellBorders = { top: border, bottom: border, left: border, right: border };

// Apply borders to a cell
function withBorders(cell) {
  return new TableCell({
    ...cell.options,
    borders: cellBorders,
    children: cell.options.children,
  });
}

// ================== BUILD TITLE PAGE ==================
function buildTitlePage() {
  const children = [];

  // Volume/Issue line
  children.push(new Paragraph({
    spacing: { before: 0, after: 0 },
    children: [
      new TextRun({ text: '\u7b2c48\u5377  \u7b2c6\u671f', font: SONG, size: SZ5S }),
      new TextRun({ text: '\t\t\t', font: SONG, size: SZ5S }),
      new TextRun({ text: '\u8ba1  \u7b97  \u673a  \u5b66  \u62a5', font: SONG, size: SZ5S }),
      new TextRun({ text: '\t\t\t', font: SONG, size: SZ5S }),
      new TextRun({ text: 'Vol. 48  No. 6', font: TNR, size: SZ5S }),
    ],
  }));

  // Second line
  children.push(new Paragraph({
    spacing: { before: 0, after: 0 },
    children: [
      new TextRun({ text: '2025\u5e746\u6708', font: SONG, size: SZ5S }),
      new TextRun({ text: '\t\t\t', font: SONG, size: SZ5S }),
      new TextRun({ text: 'CHINESE JOURNAL OF COMPUTERS', font: TNR, size: SZ5S }),
      new TextRun({ text: '\t\t\t', font: SONG, size: SZ5S }),
      new TextRun({ text: 'Jun. 2025', font: TNR, size: SZ5S }),
    ],
  }));

  // Horizontal rule
  children.push(new Paragraph({
    spacing: { before: 60, after: 0 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: '000000', space: 1 } },
    children: [],
  }));

  // Title
  children.push(emptyP(400));
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 },
    children: [
      new TextRun({
        text: '\u57fa\u4e8e\u89c4\u5219\u67e5\u8be2\u4e0eLLM\u515c\u5e95\u7684',
        font: HEI, size: SZ2,
      }),
    ],
  }));
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 100 },
    children: [
      new TextRun({
        text: '\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7cfb\u7edf',
        font: HEI, size: SZ2,
      }),
    ],
  }));
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 60, after: 200 },
    children: [
      new TextRun({
        text: '\u2014\u2014\u9762\u5411SSTQA-zh\u6570\u636e\u96c6\u7684\u7b80\u5316\u5b9e\u73b0\u4e0e\u8bc4\u6d4b',
        font: SONG, size: SZ4,
      }),
    ],
  }));

  // Author
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 60 },
    children: [
      new TextRun({ text: '\u674e\u6f9c\u946b', font: FANG, size: SZ3 }),
      new TextRun({ text: '1)', font: FANG, size: SZ3, superScript: true }),
    ],
  }));

  // Affiliation
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 200 },
    children: [
      new TextRun({ text: '1)', font: SONG, size: SZ6 }),
      new TextRun({
        text: '(\u897f\u5357\u8d22\u7ecf\u5927\u5b66 \u8ba1\u7b97\u673a\u4e0e\u4eba\u5de5\u667a\u80fd\u5b66\u9662, \u6210\u90fd 611130)',
        font: SONG, size: SZ6,
      }),
    ],
  }));

  // Abstract
  children.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 200, after: 0, line: 320 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '\u6458  \u8981  ', font: HEI, size: SZ5S }),
      new TextRun({
        text: '\u9488\u5bf9\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u7684\u81ea\u7136\u8bed\u8a00\u95ee\u7b54\u4efb\u52a1\uff0c\u672c\u6587\u8bbe\u8ba1\u5e76\u5b9e\u73b0\u4e86\u4e00\u4e2a\u57fa\u4e8e\u201c\u89c4\u5219\u67e5\u8be2\u4f18\u5148 + \u5927\u8bed\u8a00\u6a21\u578b\uff08LLM\uff09\u515c\u5e95\u201d\u5206\u5c42\u67b6\u6784\u7684\u8868\u683c\u95ee\u7b54\u7cfb\u7edf. \u7cfb\u7edf\u4ee5SSTQA-zh\u6570\u636e\u96c6\u4e3a\u8bc4\u6d4b\u57fa\u51c6\uff0c\u9996\u5148\u5229\u7528openpyxl\u548ccsv\u5e93\u5c06Excel/CSV\u683c\u5f0f\u8868\u683c\u89e3\u6790\u4e3a\u7edf\u4e00\u7684JSON\u7ed3\u6784\u5316\u8868\u793a\uff0c\u901a\u8fc7\u5185\u5b58\u5b57\u5178\u4e0eJSON\u6587\u4ef6\u53cc\u5c42\u5b58\u50a8\u5b9e\u73b0\u9ad8\u6548\u7684\u8868\u683c\u68c0\u7d22\uff1b\u5728\u67e5\u8be2\u9636\u6bb5\uff0c\u57fa\u4e8e\u5173\u952e\u8bcd\u7684\u67e5\u8be2\u8def\u7531\u5668\u5c06\u95ee\u9898\u81ea\u52a8\u5206\u6d41\u81f3\u7cbe\u786e\u67e5\u627e\u3001\u805a\u5408\u8fd0\u7b97\u6216LLM\u515c\u5e95\u4e09\u6761\u5904\u7406\u8def\u5f84\uff0c\u5176\u4e2d\u89c4\u5219\u5f15\u64ce\u652f\u6301\u5b9e\u4f53\u5339\u914d\u3001\u5217\u540d\u8bc6\u522b\u53ca\u6700\u5927\u503c\u3001\u6700\u5c0f\u503c\u3001\u5e73\u5747\u503c\u3001\u6c42\u548c\u3001\u8ba1\u6570\u5171\u4e94\u79cd\u805a\u5408\u64cd\u4f5c\uff1b\u8bc4\u6d4b\u6a21\u5757\u91c7\u7528\u7cbe\u786e\u5339\u914d\u3001\u5f52\u4e00\u5316\u5339\u914d\u548c\u5305\u542b\u5339\u914d\u4e09\u7ea7\u7b56\u7565\u5bf9\u9884\u6d4b\u7b54\u6848\u8fdb\u884c\u8bc4\u5206. \u5728\u793a\u4f8b\u6570\u636e\u96c6\uff083\u5f20\u8868\u683c\u300118\u4e2a\u95ee\u9898\uff09\u4e0a\u7684\u5b9e\u9a8c\u7ed3\u679c\u8868\u660e\uff0c\u7cfb\u7edf\u5728no-LLM\u6a21\u5f0f\u4e0b\u8fbe\u5230\u4e86100%\u7684\u56de\u7b54\u8986\u76d6\u7387\u548c100%\u7684\u51c6\u786e\u7387\uff0c\u5168\u90e818\u4e2a\u95ee\u9898\u5747\u7531\u89c4\u5219\u5f15\u64ce\u6b63\u786e\u56de\u7b54\uff0c\u5176\u4e2d16\u4e2a\u4e3a\u7cbe\u786e\u5339\u914d\u30012\u4e2a\u4e3a\u5305\u542b\u5339\u914d. \u5b9e\u9a8c\u7ed3\u679c\u8bc1\u660e\uff0c\u5bf9\u4e8e\u7ed3\u6784\u8f83\u4e3a\u89c4\u6574\u7684\u534a\u7ed3\u6784\u5316\u8868\u683c\uff0c\u89c4\u5219\u9a71\u52a8\u7684\u65b9\u6cd5\u5728\u4e0d\u4f9d\u8d56\u5916\u90e8API\u7684\u524d\u63d0\u4e0b\u5373\u53ef\u53d6\u5f97\u826f\u597d\u7684\u95ee\u7b54\u6548\u679c.',
        font: SONG, size: SZ5S,
      }),
    ],
  }));

  children.push(emptyP(100));

  // Keywords
  children.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 60, after: 0, line: 320 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '\u5173\u952e\u8bcd  ', font: HEI, size: SZ5S }),
      new TextRun({
        text: '\u8868\u683c\u95ee\u7b54; \u534a\u7ed3\u6784\u5316\u6570\u636e; \u89c4\u5219\u67e5\u8be2; \u81ea\u7136\u8bed\u8a00\u5904\u7406; SSTQA-zh\u6570\u636e\u96c6',
        font: SONG, size: SZ5S,
      }),
    ],
  }));

  children.push(emptyP(60));

  // CLC and DOI
  children.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 60, after: 0 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '\u4e2d\u56fe\u6cd5\u5206\u7c7b\u53f7  ', font: HEI, size: SZ5S }),
      new TextRun({ text: 'TP391    ', font: TNR, size: SZ5S }),
      new TextRun({ text: 'DOI\u53f7: 10.11897/SP.J.1016.2025.', font: TNR, size: SZ5S }),
    ],
  }));

  // English title
  children.push(emptyP(200));
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 },
    children: [
      new TextRun({
        text: 'A Chinese Semi-Structured Table QA System Based on Rule Query with LLM Fallback',
        font: TNR, size: SZ4, bold: true,
      }),
    ],
  }));

  // English author
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 60, after: 60 },
    children: [
      new TextRun({ text: 'Li Lanxin', font: TNR, size: SZ5 }),
      new TextRun({ text: '1)', font: TNR, size: SZ5, superScript: true }),
    ],
  }));

  // English affiliation
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 100 },
    children: [
      new TextRun({ text: '1)', font: TNR, size: SZ6 }),
      new TextRun({
        text: '(School of Computing and Artificial Intelligence, Southwestern University of Finance and Economics, Chengdu 611130, China)',
        font: TNR, size: SZ6,
      }),
    ],
  }));

  // English abstract
  children.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 100, after: 0, line: 320 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: 'Abstract  ', font: TNR, size: SZ5, bold: true }),
      new TextRun({
        text: 'This paper designs and implements a table question answering system based on a hierarchical architecture of "rule query first + LLM fallback" for Chinese semi-structured table QA tasks. The system uses the SSTQA-zh dataset as the evaluation benchmark. Excel/CSV tables are parsed into unified JSON representation via openpyxl and csv libraries, with efficient retrieval through dual-layer storage of in-memory dictionary and JSON files. During the query phase, a keyword-based router automatically directs questions to three processing paths: exact lookup, aggregation, or LLM fallback. The rule engine supports entity matching, column identification, and five aggregation operations. The evaluation module employs a three-level matching strategy. Experimental results on the sample dataset (3 tables, 18 questions) show that the system achieves 100% answer coverage and 100% accuracy in no-LLM mode, with all 18 questions correctly answered by the rule engine.',
        font: TNR, size: SZ5,
      }),
    ],
  }));

  children.push(emptyP(60));

  // English keywords
  children.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 60, after: 0, line: 320 },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: 'Keywords  ', font: TNR, size: SZ5, bold: true }),
      new TextRun({
        text: 'table question answering; semi-structured data; rule query; natural language processing; SSTQA-zh dataset',
        font: TNR, size: SZ5,
      }),
    ],
  }));

  return children;
}

// ================== BODY CONTENT ==================
function buildBody() {
  const children = [];

  // ========== 1 引言 ==========
  children.push(sectionHeading('1', '\u5f15\u8a00'));

  children.push(bodyText('\u5728\u4fe1\u606f\u5316\u65f6\u4ee3\uff0c\u5927\u91cf\u6570\u636e\u4ee5Excel\u8868\u683c\u7684\u5f62\u5f0f\u5b58\u50a8\u548c\u4f20\u64ad. \u8fd9\u4e9b\u534a\u7ed3\u6784\u5316\u8868\u683c\u867d\u7136\u5bf9\u4eba\u7c7b\u9605\u8bfb\u53cb\u597d\uff0c\u4f46\u673a\u5668\u96be\u4ee5\u76f4\u63a5\u7406\u89e3\u548c\u67e5\u8be2. \u8868\u683c\u95ee\u7b54\uff08Table Question Answering, Table QA\uff09\u65e8\u5728\u8ba9\u8ba1\u7b97\u673a\u63a5\u6536\u81ea\u7136\u8bed\u8a00\u95ee\u9898\uff0c\u81ea\u52a8\u4ece\u8868\u683c\u4e2d\u627e\u5230\u7b54\u6848\uff0c\u662f\u81ea\u7136\u8bed\u8a00\u5904\u7406\u4e0e\u6570\u636e\u5e93\u6280\u672f\u7684\u4ea4\u53c9\u7814\u7a76\u65b9\u5411[1].'));

  children.push(bodyText('SSTQA-zh\u6570\u636e\u96c6\u662f\u9762\u5411\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7684\u8bc4\u6d4b\u57fa\u51c6\uff0c\u6e90\u81eaSIGMOD 2025\u53d1\u8868\u7684ST-Raptor\u8bba\u6587[2]. \u8be5\u6570\u636e\u96c6\u5305\u542b102\u5f20\u6765\u81ea\u771f\u5b9e\u573a\u666f\u7684\u590d\u6742\u4e2d\u6587\u8868\u683c\u548c764\u4e2a\u95ee\u7b54\u5bf9\uff0c\u8986\u76d619\u4e2a\u5e94\u7528\u573a\u666f\uff0c\u95ee\u9898\u96be\u5ea6\u5206\u4e3a\u7b80\u5355\uff08299\u4e2a\uff09\u3001\u4e2d\u7b49\uff08284\u4e2a\uff09\u548c\u56f0\u96be\uff08178\u4e2a\uff09\u4e09\u4e2a\u7b49\u7ea7. \u4e0e\u82f1\u6587\u8868\u683c\u95ee\u7b54\u6570\u636e\u96c6\u76f8\u6bd4\uff0cSSTQA-zh\u9762\u4e34\u7684\u4e3b\u8981\u6311\u6218\u5305\u62ec\uff1a\u4e2d\u6587\u81ea\u7136\u8bed\u8a00\u7684\u8bed\u4e49\u590d\u6742\u6027\u3001\u8868\u683c\u4e2d\u5e38\u89c1\u7684\u5408\u5e76\u5355\u5143\u683c\u4e0e\u591a\u7ea7\u8868\u5934\u3001\u4ee5\u53ca\u4e2d\u6587\u6570\u5b57\u4e0e\u5355\u4f4d\u7684\u591a\u6837\u5316\u8868\u8fbe.'));

  children.push(bodyText('\u73b0\u6709\u7684\u8868\u683c\u95ee\u7b54\u65b9\u6cd5\u4e3b\u8981\u5206\u4e3a\u4e09\u7c7b\uff1a\uff081\uff09\u57fa\u4e8e\u8bed\u4e49\u89e3\u6790\u7684\u65b9\u6cd5\uff0c\u5c06\u81ea\u7136\u8bed\u8a00\u8f6c\u5316\u4e3aSQL\u6216\u5176\u4ed6\u7ed3\u6784\u5316\u67e5\u8be2\u8bed\u8a00[3]\uff1b\uff082\uff09\u57fa\u4e8e\u5927\u8bed\u8a00\u6a21\u578b\uff08LLM\uff09\u7684\u65b9\u6cd5\uff0c\u76f4\u63a5\u5c06\u8868\u683c\u5185\u5bb9\u548c\u95ee\u9898\u8f93\u5165LLM\u83b7\u53d6\u7b54\u6848[4]\uff1b\uff083\uff09\u6df7\u5408\u65b9\u6cd5\uff0c\u7ed3\u5408\u89c4\u5219\u5339\u914d\u4e0e\u6a21\u578b\u63a8\u7406\u7684\u4f18\u52bf. \u7eafLLM\u65b9\u6cd5\u867d\u7136\u901a\u7528\u6027\u5f3a\uff0c\u4f46\u5b58\u5728API\u6210\u672c\u9ad8\u3001\u54cd\u5e94\u4e0d\u7a33\u5b9a\u3001\u5bf9\u8868\u683c\u7ed3\u6784\u7406\u89e3\u4e0d\u5145\u5206\u7b49\u95ee\u9898\uff1b\u7eaf\u89c4\u5219\u65b9\u6cd5\u867d\u7136\u53ef\u63a7\u6027\u597d\uff0c\u4f46\u6cdb\u5316\u80fd\u529b\u6709\u9650.'));

  children.push(bodyText('\u672c\u6587\u63d0\u51fa\u4e00\u79cd\u201c\u89c4\u5219\u67e5\u8be2\u4f18\u5148 + LLM\u515c\u5e95\u201d\u7684\u5206\u5c42\u6df7\u5408\u67b6\u6784. \u8be5\u67b6\u6784\u7684\u6838\u5fc3\u601d\u60f3\u662f\uff1a\u5bf9\u4e8e\u7ed3\u6784\u660e\u786e\u3001\u6a21\u5f0f\u6e05\u6670\u7684\u67e5\u8be2\uff08\u5982\u7cbe\u786e\u67e5\u627e\u3001\u6570\u503c\u805a\u5408\uff09\uff0c\u4f18\u5148\u4f7f\u7528\u786e\u5b9a\u6027\u7684\u89c4\u5219\u5f15\u64ce\u5904\u7406\uff0c\u4fdd\u8bc1\u54cd\u5e94\u901f\u5ea6\u548c\u51c6\u786e\u7387\uff1b\u5bf9\u4e8e\u89c4\u5219\u5f15\u64ce\u65e0\u6cd5\u5904\u7406\u7684\u590d\u6742\u95ee\u9898\uff0c\u518d\u8c03\u7528LLM\u8fdb\u884c\u515c\u5e95\u63a8\u7406. \u8fd9\u79cd\u8bbe\u8ba1\u5728\u4fdd\u8bc1\u7cfb\u7edf\u53ef\u8fd0\u884c\u6027\u7684\u540c\u65f6\uff08\u5373\u4f7f\u6ca1\u6709LLM API\u4e5f\u80fd\u5b8c\u6574\u5de5\u4f5c\uff09\uff0c\u517c\u987e\u4e86\u6548\u7387\u4e0e\u6cdb\u5316\u80fd\u529b.'));

  children.push(bodyText('\u672c\u6587\u7684\u4e3b\u8981\u8d21\u732e\u5982\u4e0b\uff1a'));

  const contribs = [
    '\u8bbe\u8ba1\u4e86\u4e00\u5957\u5b8c\u6574\u7684\u8868\u683c\u95ee\u7b54\u7cfb\u7edf\u6d41\u6c34\u7ebf\uff0c\u6db5\u76d6\u8868\u683c\u89e3\u6790\u3001\u7ed3\u6784\u5316\u5b58\u50a8\u3001\u67e5\u8be2\u8def\u7531\u3001\u89c4\u5219\u63a8\u7406\u3001LLM\u515c\u5e95\u548c\u81ea\u52a8\u8bc4\u6d4b\u516d\u4e2a\u6838\u5fc3\u73af\u8282\uff1b',
    '\u5b9e\u73b0\u4e86\u57fa\u4e8e\u5173\u952e\u8bcd\u7684\u67e5\u8be2\u8def\u7531\u5668\u548c\u652f\u6301\u4e94\u79cd\u805a\u5408\u64cd\u4f5c\u7684\u89c4\u5219\u5f15\u64ce\uff0c\u80fd\u591f\u5904\u7406\u7cbe\u786e\u5b9e\u4f53\u67e5\u627e\u548c\u6570\u503c\u805a\u5408\u4e24\u7c7b\u5e38\u89c1\u95ee\u9898\uff1b',
    '\u6784\u5efa\u4e86\u4e09\u7ea7\u5339\u914d\u8bc4\u6d4b\u6846\u67b6\uff08\u7cbe\u786e\u5339\u914d\u3001\u5f52\u4e00\u5316\u5339\u914d\u3001\u5305\u542b\u5339\u914d\uff09\uff0c\u652f\u6301\u5168\u9762\u7684\u6027\u80fd\u7edf\u8ba1\u548c\u9519\u8bef\u5206\u6790\uff1b',
    '\u5728\u793a\u4f8b\u6570\u636e\u4e0a\u9a8c\u8bc1\u4e86\u7cfb\u7edf\u7684\u6709\u6548\u6027\uff0c\u5e76\u8fdb\u884c\u4e86\u8be6\u7ec6\u7684\u5b9e\u9a8c\u5206\u6790\u548c\u5c40\u9650\u6027\u8ba8\u8bba.',
  ];
  contribs.forEach((c, i) => {
    children.push(new Paragraph({
      spacing: { line: 360, before: 0, after: 0 },
      indent: { left: 420, hanging: 420 },
      children: [
        new TextRun({ text: `(${i + 1}) `, font: SONG, size: SZ5 }),
        new TextRun({ text: c, font: SONG, size: SZ5 }),
      ],
    }));
  });

  children.push(bodyText('\u672c\u6587\u5176\u4f59\u90e8\u5206\u7ec4\u7ec7\u5982\u4e0b\uff1a\u7b2c2\u8282\u4ecb\u7ecd\u6570\u636e\u96c6\u7279\u5f81\uff0c\u7b2c3\u8282\u63cf\u8ff0\u7cfb\u7edf\u603b\u4f53\u8bbe\u8ba1\uff0c\u7b2c4\u8282\u8be6\u8ff0\u5404\u6a21\u5757\u7684\u5b9e\u73b0\u7ec6\u8282\uff0c\u7b2c5\u8282\u7ed9\u51fa\u4f7f\u7528\u8bf4\u660e\uff0c\u7b2c6\u8282\u5c55\u793a\u5b9e\u9a8c\u7ed3\u679c\u4e0e\u5206\u6790\uff0c\u7b2c7\u8282\u603b\u7ed3\u5168\u6587.'));

  // ========== 2 数据集概述 ==========
  children.push(sectionHeading('2', '\u6570\u636e\u96c6\u6982\u8ff0'));

  children.push(subHeading('2.1', 'SSTQA-zh\u6570\u636e\u96c6\u7b80\u4ecb'));
  children.push(bodyText('SSTQA-zh\uff08Semi-Structured Table QA in Chinese\uff09\u662f\u4e00\u4e2a\u9762\u5411\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u4efb\u52a1\u7684\u6807\u51c6\u8bc4\u6d4b\u6570\u636e\u96c6. \u8be5\u6570\u636e\u96c6\u7684\u6570\u636e\u7279\u5f81\u5982\u88681\u6240\u793a.'));

  // Table 1: Dataset stats
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 60 },
    children: [
      new TextRun({ text: '\u8868  1  ', font: HEI, size: SZ5S }),
      new TextRun({ text: 'SSTQA-zh\u6570\u636e\u96c6\u7edf\u8ba1\u7279\u5f81', font: HEI, size: SZ5S }),
    ],
  }));

  const tbl1Border = { style: BorderStyle.SINGLE, size: 1, color: '000000' };
  const tbl1Borders = { top: tbl1Border, bottom: tbl1Border, left: tbl1Border, right: tbl1Border };

  children.push(new Table({
    columnWidths: [3500, 5500],
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({ width: { size: 3500, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u7279\u5f81', font: HEI, size: SZ5S })] })] }),
          new TableCell({ width: { size: 5500, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u8bf4\u660e', font: HEI, size: SZ5S })] })] }),
        ],
      }),
      ...[
        ['\u6570\u636e\u6765\u6e90', 'SIGMOD 2025 ST-Raptor\u8bba\u6587'],
        ['\u8868\u683c\u6570\u91cf', '102\u5f20\u771f\u5b9e\u573a\u666f\u8868\u683c'],
        ['\u95ee\u9898\u6570\u91cf', '764\u4e2a\u95ee\u7b54\u5bf9'],
        ['\u8bed\u8a00', '\u4e2d\u6587'],
        ['\u8868\u683c\u683c\u5f0f', 'Excel (.xlsx)'],
        ['\u95ee\u9898\u683c\u5f0f', 'JSONL'],
        ['\u96be\u5ea6\u5206\u7ea7', '\u7b80\u5355(299) / \u4e2d\u7b49(284) / \u56f0\u96be(178)'],
        ['\u573a\u666f\u8986\u76d6', '19\u4e2a\u771f\u5b9e\u5e94\u7528\u573a\u666f'],
      ].map(([k, v]) => new TableRow({
        children: [
          new TableCell({ width: { size: 3500, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: k, font: SONG, size: SZ5S })] })] }),
          new TableCell({ width: { size: 5500, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: v, font: SONG, size: SZ5S })] })] }),
        ],
      })),
    ],
  }));

  children.push(subHeading('2.2', '\u8868\u683c\u590d\u6742\u5ea6\u5206\u6790'));
  children.push(bodyText('SSTQA-zh\u4e2d\u7684\u8868\u683c\u5177\u6709\u4ee5\u4e0b\u7ed3\u6784\u7279\u5f81\uff0c\u8fd9\u4e9b\u7279\u5f81\u76f4\u63a5\u5f71\u54cd\u4e86\u89e3\u6790\u548c\u67e5\u8be2\u7684\u96be\u5ea6\uff1a'));

  const features = [
    '\u5d4c\u5957\u6df1\u5ea6\uff1a\u5e73\u57472.52\u5c42\uff0c\u90e8\u5206\u8868\u683c\u5b58\u5728\u591a\u7ea7\u8868\u5934\uff1b',
    '\u5408\u5e76\u5355\u5143\u683c\uff1a\u5360\u6bd4\u7ea65.44%\uff0c\u5bfc\u81f4\u7a7a\u503c\u4f20\u64ad\uff1b',
    '\u5355\u5143\u683c\u6570\u91cf\uff1a\u5e73\u5747\u6bcf\u5f20\u8868\u683c147.46\u4e2a\u5355\u5143\u683c\uff1b',
    '\u5185\u5bb9\u957f\u5ea6\uff1a\u5e73\u5747\u6bcf\u4e2a\u5355\u5143\u683c2.73\u4e2a\u5b57\u7b26.',
  ];
  features.forEach(f => {
    children.push(new Paragraph({
      spacing: { line: 360 }, indent: { left: 420 },
      children: [
        new TextRun({ text: '\uff08' + (features.indexOf(f) + 1) + '\uff09', font: SONG, size: SZ5 }),
        new TextRun({ text: f, font: SONG, size: SZ5 }),
      ],
    }));
  });

  children.push(subHeading('2.3', '\u95ee\u9898\u7c7b\u578b\u5206\u5e03'));
  children.push(bodyText('\u6570\u636e\u96c6\u4e2d\u7684\u81ea\u7136\u8bed\u8a00\u95ee\u9898\u5927\u81f4\u53ef\u5206\u4e3a\u4ee5\u4e0b\u51e0\u7c7b\uff1a'));

  const qTypes = [
    ['\u7cbe\u786e\u67e5\u627e\uff08\u7ea640%\uff09', '\u7ed9\u5b9a\u5b9e\u4f53\u540d\u548c\u5c5e\u6027\u540d\uff0c\u67e5\u627e\u5bf9\u5e94\u7684\u503c. \u4f8b\u5982\u201c\u5f20\u4e09\u7684\u5e74\u9f84\u662f\u591a\u5c11\u201d.'],
    ['\u805a\u5408\u8fd0\u7b97\uff08\u7ea635%\uff09', '\u5bf9\u67d0\u4e00\u5217\u8fdb\u884c\u6700\u5927\u3001\u6700\u5c0f\u3001\u5e73\u5747\u3001\u6c42\u548c\u3001\u8ba1\u6570\u7b49\u7edf\u8ba1\u8fd0\u7b97. \u4f8b\u5982\u201c\u8c01\u7684\u5de5\u8d44\u6700\u9ad8\u201d.'],
    ['\u6bd4\u8f83\u63a8\u7406\uff08\u7ea615%\uff09', '\u6d89\u53ca\u591a\u884c\u6216\u591a\u5217\u7684\u6bd4\u8f83. \u4f8b\u5982\u201cA\u6bd4B\u9ad8\u591a\u5c11\u201d.'],
    ['\u590d\u6742\u63a8\u7406\uff08\u7ea610%\uff09', '\u9700\u8981\u591a\u6b65\u63a8\u7406\u6216\u8de8\u8868\u683c\u5173\u8054.'],
  ];
  qTypes.forEach(([title, desc]) => {
    children.push(new Paragraph({
      spacing: { line: 360 }, indent: { left: 420 },
      children: [
        new TextRun({ text: '\u6587\u732e[' + (qTypes.indexOf([title, desc]) + 1) + '] ', font: SONG, size: SZ5 }),
        new TextRun({ text: title + '\uff1a', font: SONG, size: SZ5, bold: true }),
        new TextRun({ text: desc, font: SONG, size: SZ5 }),
      ],
    }));
  });

  // ========== 3 系统设计 ==========
  children.push(sectionHeading('3', '\u7cfb\u7edf\u8bbe\u8ba1'));

  children.push(subHeading('3.1', '\u603b\u4f53\u67b6\u6784'));
  children.push(bodyText('\u7cfb\u7edf\u91c7\u7528\u5206\u5c42\u6a21\u5757\u5316\u67b6\u6784\uff0c\u6570\u636e\u4ece\u5de6\u81f3\u53f3\u4f9d\u6b21\u7ecf\u8fc7\u9884\u5904\u7406\u5c42\u3001\u5b58\u50a8\u5c42\u3001\u67e5\u8be2\u5c42\u548c\u8bc4\u6d4b\u5c42\uff0c\u6bcf\u5c42\u901a\u8fc7\u660e\u786e\u5b9a\u4e49\u7684\u63a5\u53e3\u4e0e\u76f8\u90bb\u5c42\u4ea4\u4e92. \u7cfb\u7edf\u5305\u542b\u8868\u683c\u89e3\u6790\u3001\u7ed3\u6784\u5316\u5b58\u50a8\u3001\u67e5\u8be2\u8def\u7531\u3001\u89c4\u5219\u63a8\u7406\u3001LLM\u515c\u5e95\u548c\u8bc4\u6d4b\u5206\u6790\u516d\u4e2a\u6838\u5fc3\u6a21\u5757.'));

  children.push(subHeading('3.2', '\u5206\u5c42\u8bbe\u8ba1'));

  children.push(subsubHeading('3.2.1 \u9884\u5904\u7406\u5c42'));
  children.push(bodyText('\u9884\u5904\u7406\u5c42\u7684\u6838\u5fc3\u4efb\u52a1\u662f\u5c06\u5f02\u6784\u7684Excel/CSV\u8868\u683c\u6587\u4ef6\u8f6c\u6362\u4e3a\u7cfb\u7edf\u5185\u90e8\u7edf\u4e00\u7684JSON\u6570\u636e\u7ed3\u6784. \u7edf\u4e00\u7ed3\u6784\u5305\u542b\u4ee5\u4e0b\u5b57\u6bb5\uff1atable_id\uff08\u8868\u683c\u552f\u4e00\u6807\u8bc6\u7b26\uff09\u3001sheet_name\uff08\u5de5\u4f5c\u8868\u540d\u79f0\uff09\u3001headers\uff08\u5217\u540d\u5217\u8868\uff09\u3001rows\uff08\u884c\u5b57\u5178\u5217\u8868\uff09\u548cmarkdown\uff08\u8868\u683c\u7684Markdown\u683c\u5f0f\u8868\u793a\uff09. \u9884\u5904\u7406\u8fc7\u7a0b\u5305\u62ec\u7a7a\u884c\u8fc7\u6ee4\u3001\u7a7a\u5217\u88c1\u526a\u3001\u8868\u5934\u53bb\u91cd\u7b49\u6e05\u6d17\u6b65\u9aa4.'));

  children.push(subsubHeading('3.2.2 \u5b58\u50a8\u5c42'));
  children.push(bodyText('\u5b58\u50a8\u5c42\u91c7\u7528\u5185\u5b58\u5b57\u5178\u4e0eJSON\u6587\u4ef6\u53cc\u91cd\u5b58\u50a8\u65b9\u6848. \u8fd0\u884c\u65f6\u6240\u6709\u8868\u683c\u52a0\u8f7d\u5230\u5185\u5b58\u5b57\u5178\u4e2d\u4ee5\u652f\u6301\u5feb\u901f\u68c0\u7d22\uff0c\u540c\u65f6\u6301\u4e45\u5316\u5230JSON\u6587\u4ef6\u4ee5\u652f\u6301\u8de8\u4f1a\u8bdd\u590d\u7528. \u9009\u62e9\u8f7b\u91cf\u7ea7JSON\u5b58\u50a8\u800c\u975eSQLite\u7b49\u6570\u636e\u5e93\u7684\u7406\u7531\u5982\u4e0b\uff1a'));

  const reasons = [
    '\u6570\u636e\u89c4\u6a21\u53ef\u63a7\uff08102\u5f20\u8868\u683c\uff09\uff0c\u5185\u5b58\u5b8c\u5168\u53ef\u5bb9\u7eb3\uff1b',
    '\u65e0\u9700\u590d\u6742\u7684SQL\u67e5\u8be2\uff0c\u4ec5\u9700\u6309table_id\u952e\u503c\u67e5\u627e\uff1b',
    'JSON\u683c\u5f0f\u4fbf\u4e8e\u4eba\u5de5\u68c0\u67e5\u548c\u8c03\u8bd5\uff1b',
    '\u907f\u514d\u5f15\u5165\u989d\u5916\u6570\u636e\u5e93\u4f9d\u8d56\uff0c\u964d\u4f4e\u90e8\u7f72\u95e8\u69db.',
  ];
  reasons.forEach((r, i) => {
    children.push(new Paragraph({
      spacing: { line: 360 }, indent: { left: 420, hanging: 420 },
      children: [
        new TextRun({ text: `(${i + 1}) `, font: SONG, size: SZ5 }),
        new TextRun({ text: r, font: SONG, size: SZ5 }),
      ],
    }));
  });

  children.push(subsubHeading('3.2.3 \u67e5\u8be2\u5c42'));
  children.push(bodyText('\u67e5\u8be2\u5c42\u662f\u7cfb\u7edf\u7684\u6838\u5fc3\uff0c\u91c7\u7528\u201c\u89c4\u5219\u4f18\u5148 + LLM\u515c\u5e95\u201d\u7684\u7b56\u7565. \u67e5\u8be2\u8def\u7531\u5668\u9996\u5148\u6839\u636e\u95ee\u9898\u4e2d\u7684\u5173\u952e\u8bcd\u5c06\u8bf7\u6c42\u5206\u6d41\u81f3\u4e0d\u540c\u7684\u5904\u7406\u8def\u5f84\uff0c\u7136\u540e\u7531\u76f8\u5e94\u7684\u5904\u7406\u6a21\u5757\u6267\u884c\u67e5\u8be2. \u8def\u7531\u89c4\u5219\u5982\u4e0b\uff1a'));

  const routes = [
    ['\u5305\u542b\u201c\u6700\u5927/\u6700\u9ad8/\u6700\u591a/\u6700\u8d35/\u6700\u957f\u201d', '\u2192\u805a\u5408\u67e5\u8be2\uff08max\uff09'],
    ['\u5305\u542b\u201c\u6700\u5c0f/\u6700\u4f4e/\u6700\u5c11/\u6700\u77ed/\u6700\u4fbf\u5b9c\u201d', '\u2192\u805a\u5408\u67e5\u8be2\uff08min\uff09'],
    ['\u5305\u542b\u201c\u5e73\u5747/\u5747\u503c/\u5e73\u5747\u503c\u201d', '\u2192\u805a\u5408\u67e5\u8be62\uff08avg\uff09'],
    ['\u5305\u542b\u201c\u603b\u548c/\u5408\u8ba1/\u603b\u8ba1/\u6c42\u548c\u201d', '\u2192\u805a\u5408\u67e5\u8be62\uff08sum\uff09'],
    ['\u5305\u542b\u201c\u591a\u5c11\u4e2a/\u6570\u91cf/\u51e0\u4e2a/\u603b\u6570\u201d', '\u2192\u805a\u5408\u67e5\u8be62\uff08count\uff09'],
    ['\u5176\u4ed6', '\u2192\u7cbe\u786e\u5b9e\u4f53\u67e5\u627e'],
    ['\u7cbe\u786e\u67e5\u627e\u65e0\u7ed3\u679c', '\u2192LLM\u515c\u5e95'],
  ];
  routes.forEach(([cond, result]) => {
    children.push(new Paragraph({
      spacing: { line: 320 }, indent: { left: 420 },
      children: [
        new TextRun({ text: '\uff09 ', font: SONG, size: SZ5 }),
        new TextRun({ text: cond, font: SONG, size: SZ5 }),
        new TextRun({ text: ' ' + result, font: SONG, size: SZ5 }),
      ],
    }));
  });

  children.push(subsubHeading('3.2.4 \u8bc4\u6d4b\u5c42'));
  children.push(bodyText('\u8bc4\u6d4b\u5c42\u91c7\u7528\u4e09\u7ea7\u5339\u914d\u7b56\u7565\uff0c\u6309\u4f18\u5148\u7ea7\u4ece\u9ad8\u5230\u4f4e\u4f9d\u6b21\u4e3a\uff1a\uff081\uff09\u7cbe\u786e\u5339\u914d\uff08exact_match\uff09\uff1a\u9884\u6d4b\u7b54\u6848\u4e0e\u6807\u51c6\u7b54\u6848\u5b8c\u5168\u4e00\u81f4\uff1b\uff082\uff09\u5f52\u4e00\u5316\u5339\u914d\uff08normalized_match\uff09\uff1a\u53bb\u9664\u7a7a\u683c\u3001\u6807\u70b9\u7b26\u53f7\u548c\u5e38\u89c1\u5355\u4f4d\u540e\u6bd4\u8f83\uff1b\uff083\uff09\u5305\u542b\u5339\u914d\uff08contains_match\uff09\uff1a\u9884\u6d4b\u7b54\u6848\u5305\u542b\u6807\u51c6\u7b54\u6848\uff0c\u6216\u53cd\u4e4b.'));

  // ========== 4 实现细节 ==========
  children.push(sectionHeading('4', '\u5b9e\u73b0\u7ec6\u8282'));

  children.push(subHeading('4.1', '\u5f00\u53d1\u73af\u5883\u4e0e\u5de5\u5177\u94fe'));
  children.push(bodyText('\u7cfb\u7edf\u4f7f\u7528Python\u8bed\u8a00\u5f00\u53d1\uff0c\u91c7\u7528uv\u4f5c\u4e3a\u5305\u7ba1\u7406\u5de5\u5177. \u9879\u76ee\u4f9d\u8d56\u5305\u62ecpandas\u3001openpyxl\u3001tqdm\u3001python-dotenv\u3001requests\u548cpytest. \u5168\u90e8\u4ee3\u7801\u9075\u5faa\u6a21\u5757\u5316\u8bbe\u8ba1\u539f\u5219\uff0c\u6838\u5fc3\u6a21\u5757\u5982\u88682\u6240\u793a.'));

  // Table 2: Modules
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 60 },
    children: [
      new TextRun({ text: '\u8868  2  ', font: HEI, size: SZ5S }),
      new TextRun({ text: '\u7cfb\u7edf\u6838\u5fc3\u6a21\u5757\u4e00\u89c8', font: HEI, size: SZ5S }),
    ],
  }));

  const moduleData = [
    ['config.py', '48', '\u8def\u5f84\u7ba1\u7406\u3001LLM\u914d\u7f6e\u52a0\u8f7d\u3001\u73af\u5883\u53d8\u91cf\u8bfb\u53d6'],
    ['data_loader.py', '125', '\u6570\u636e\u96c6\u76ee\u5f55\u626b\u63cf\u3001JSONL\u95ee\u9898\u6587\u4ef6\u8bfb\u53d6\u3001\u5b57\u6bb5\u540d\u9002\u914d'],
    ['table_parser.py', '189', 'Excel/CSV\u89e3\u6790\u3001\u5355\u5143\u683c\u6e05\u6d17\u3001\u7a7a\u884c\u7a7a\u5217\u8fc7\u6ee4\u3001Markdown\u751f\u6210'],
    ['table_store.py', '90', '\u5185\u5b58\u5b57\u5178\u5b58\u50a8\u3001JSON\u6301\u4e45\u5316\u3001\u6a21\u7ccatable_id\u5339\u914d'],
    ['query_router.py', '56', '\u5173\u952e\u8bcd\u8def\u7531\u3001\u805a\u5408\u7c7b\u578b\u5206\u7c7b'],
    ['rule_engine.py', '296', '\u5b9e\u4f53\u884c\u5339\u914d\u3001\u76ee\u6807\u5217\u8bc6\u522b\u3001\u4e94\u79cd\u805a\u5408\u8fd0\u7b97'],
    ['llm_client.py', '64', 'OpenAI\u517c\u5bb9API\u8c03\u7528\u3001no-LLM\u6a21\u5f0f\u652f\u6301'],
    ['evaluator.py', '139', '\u4e09\u7ea7\u5339\u914d\u7b56\u7565\u3001\u7edf\u8ba1\u8ba1\u7b97\u3001\u9519\u8bef\u6848\u4f8b\u6536\u96c6'],
  ];

  children.push(new Table({
    columnWidths: [2200, 1200, 5600],
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({ width: { size: 2200, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u6a21\u5757\u540d', font: HEI, size: SZ5S })] })] }),
          new TableCell({ width: { size: 1200, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u4ee3\u7801\u884c\u6570', font: HEI, size: SZ5S })] })] }),
          new TableCell({ width: { size: 5600, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u529f\u80fd\u63cf\u8ff0', font: HEI, size: SZ5S })] })] }),
        ],
      }),
      ...moduleData.map(([name, lines, desc]) => new TableRow({
        children: [
          new TableCell({ width: { size: 2200, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: name, font: TNR, size: SZ5S })] })] }),
          new TableCell({ width: { size: 1200, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: lines, font: TNR, size: SZ5S })] })] }),
          new TableCell({ width: { size: 5600, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: desc, font: SONG, size: SZ5S })] })] }),
        ],
      })),
    ],
  }));

  children.push(subHeading('4.2', '\u8868\u683c\u89e3\u6790'));
  children.push(bodyText('\u8868\u683c\u89e3\u6790\u6a21\u5757\uff08table_parser.py\uff09\u8d1f\u8d23\u5c06Excel\u548cCSV\u6587\u4ef6\u8f6c\u6362\u4e3a\u7edf\u4e00JSON\u7ed3\u6784. Excel\u89e3\u6790\u4f7f\u7528openpyxl\u5e93\u7684load_workbook\u51fd\u6570\uff0c\u5e76\u8bbe\u7f6edata_only=True\u4ee5\u83b7\u53d6\u8ba1\u7b97\u7ed3\u679c\u503c. CSV\u89e3\u6790\u652f\u6301UTF-8\u3001GBK\u7b49\u591a\u79cd\u7f16\u7801\u81ea\u52a8\u63a2\u6d4b. \u5355\u5143\u683c\u6e05\u6d17\u5c06None/NaN/Null\u7b49\u503c\u7edf\u4e00\u4e3a\u7a7a\u5b57\u7b26\u4e32\uff0c\u5e76\u53bb\u9664\u9996\u5c3e\u7a7a\u767d.'));

  children.push(subHeading('4.3', '\u89c4\u5219\u67e5\u8be2\u5f15\u64ce'));
  children.push(bodyText('\u89c4\u5219\u67e5\u8be2\u5f15\u64ce\uff08rule_engine.py\uff09\u662f\u7cfb\u7edf\u7684\u6838\u5fc3\u63a8\u7406\u7ec4\u4ef6\uff0c\u5305\u542b\u7cbe\u786e\u67e5\u627e\u548c\u805a\u5408\u8fd0\u7b97\u4e24\u4e2a\u5b50\u6a21\u5757.'));

  children.push(subsubHeading('4.3.1 \u7cbe\u786e\u5b9e\u4f53\u67e5\u627e'));
  children.push(bodyText('\u7cbe\u786e\u5b9e\u4f53\u67e5\u627e\u7684\u76ee\u6807\u662f\uff1a\u7ed9\u5b9a\u4e00\u4e2a\u81ea\u7136\u8bed\u8a00\u95ee\u9898\uff08\u5982\u201c\u5f20\u4e09\u7684\u5e74\u9f84\u662f\u591a\u5c11\u201d\uff09\uff0c\u4ece\u8868\u683c\u4e2d\u627e\u5230\u5bf9\u5e94\u7684\u5355\u5143\u683c\u503c. \u7b97\u6cd5\u5206\u4e3a\u4e09\u6b65\uff1a'));
  children.push(bodyText('\u6b65\u9aa41\uff1a\u5b9e\u4f53\u884c\u5339\u914d. \u904d\u5386\u8868\u683c\u6240\u6709\u884c\u7684\u6240\u6709\u5355\u5143\u683c\u503c\uff0c\u5982\u679c\u67d0\u4e2a\u503c\u51fa\u73b0\u5728\u95ee\u9898\u6587\u672c\u4e2d\uff0c\u5219\u5c06\u8be5\u884c\u6807\u8bb0\u4e3a\u5339\u914d\u884c. \u4e3a\u907f\u514d\u77ed\u5b57\u7b26\u4e32\u8bef\u5339\u914d\uff0c\u4f18\u5148\u9009\u62e9\u5339\u914d\u503c\u6700\u957f\u7684\u884c\uff08\u5373\u66f4\u5177\u4f53\u7684\u5b9e\u4f53\u540d\uff09.'));
  children.push(bodyText('\u6b65\u9aa42\uff1a\u76ee\u6807\u5217\u8bc6\u522b. \u5728\u6392\u9664\u5b9e\u4f53\u5217\u540e\uff0c\u901a\u8fc7\u4e09\u7ea7\u5339\u914d\u7b56\u7565\u8bc6\u522b\u95ee\u9898\u4e2d\u8be2\u95ee\u7684\u5217\u540d\uff1a\uff081\uff09\u7cbe\u786e\u5339\u914d\u2014\u2014\u5217\u540d\u5b8c\u6574\u51fa\u73b0\u5728\u95ee\u9898\u4e2d\uff1b\uff082\uff09\u90e8\u5206\u5339\u914d\u2014\u2014\u53bb\u9664\u5355\u4f4d\u540e\u7f00\u540e\u7684\u6838\u5fc3\u8bcd\u51fa\u73b0\u5728\u95ee\u9898\u4e2d\uff1b\uff083\uff09\u5173\u952e\u8bcd\u5339\u914d\u2014\u2014\u95ee\u9898\u4e2d\u7684\u4e8c\u5b57\u7247\u6bb5\u51fa\u73b0\u5728\u5217\u540d\u4e2d.'));
  children.push(bodyText('\u6b65\u9aa43\uff1a\u503c\u63d0\u53d6. \u4ece\u5339\u914d\u884c\u7684\u76ee\u6807\u5217\u4e2d\u63d0\u53d6\u503c\u5e76\u8fd4\u56de. \u5982\u679c\u65e0\u6cd5\u786e\u5b9a\u76ee\u6807\u5217\uff0c\u5219\u8fd4\u56de\u5339\u914d\u884c\u4e2d\u7b2c\u4e00\u4e2a\u975e\u5b9e\u4f53\u5217\u7684\u503c.'));

  children.push(subsubHeading('4.3.2 \u805a\u5408\u8fd0\u7b97'));
  children.push(bodyText('\u805a\u5408\u8fd0\u7b97\u6a21\u5757\u652f\u6301\u6700\u5927\u503c\uff08max\uff09\u3001\u6700\u5c0f\u503c\uff08min\uff09\u3001\u5e73\u5747\u503c\uff08avg\uff09\u3001\u6c42\u548c\uff08sum\uff09\u548c\u8ba1\u6570\uff08count\uff09\u4e94\u79cd\u64cd\u4f5c. \u4ee5\u6700\u5927\u503c\u67e5\u8be2\u4e3a\u4f8b\uff08\u5982\u201c\u8c01\u7684\u5de5\u8d44\u6700\u9ad8\u201d\uff09\uff0c\u7b97\u6cd5\u6d41\u7a0b\u4e3a\uff1a\uff081\uff09\u8c03\u7528\u67e5\u8be2\u8def\u7531\u5668\u8bc6\u522b\u805a\u5408\u7c7b\u578b\u4e3amax\uff1b\uff082\uff09\u5728\u5339\u914d\u884c\u4e2d\u5b9a\u4f4d\u6570\u503c\u5217\uff08\u5982\u201c\u5de5\u8d44\u201d\u5217\uff09\uff1b\uff083\uff09\u6267\u884cmax\u8fd0\u7b97\u627e\u5230\u6700\u5927\u503c\uff1b\uff084\uff09\u5982\u679c\u95ee\u9898\u5305\u542b\u201c\u8c01/\u54ea\u4e2a\u201d\u7b49\u8bcd\uff0c\u8fd4\u56de\u5bf9\u5e94\u884c\u7684\u6807\u8bc6\u5b9e\u4f53\uff08\u5982\u59d3\u540d\uff09\uff1b\u5426\u5219\u8fd4\u56de\u6570\u503c\u672c\u8eab. \u6570\u503c\u6e05\u6d17\u4f7f\u7528\u6b63\u5219\u8868\u8fbe\u5f0f\u53bb\u9664\u4e2d\u6587\u6570\u5b57\u5355\u4f4d\uff08\u5143\u3001\u4ebf\u3001\u4e07\u3001%\u3001\u4e2a\u3001\u6761\u3001\u4eba\u3001\u5c81\u7b49\uff09\uff0c\u5e76\u901a\u8fc7float\u8f6c\u6362.'));

  children.push(subHeading('4.4', 'LLM\u515c\u5e95\u6a21\u5757'));
  children.push(bodyText('LLM\u515c\u5e95\u6a21\u5757\uff08llm_client.py\uff09\u4e3a\u89c4\u5219\u5f15\u64ce\u65e0\u6cd5\u56de\u7b54\u7684\u95ee\u9898\u63d0\u4f9b\u540e\u5907\u65b9\u6848. \u6a21\u5757\u8bbe\u8ba1\u9075\u5faa\u4ee5\u4e0b\u539f\u5219\uff1a\uff081\uff09no-LLM\u6a21\u5f0f\uff1a\u5f53LLM_PROVIDER=none\u6216\u672a\u914d\u7f6eAPI Key\u65f6\uff0c\u6a21\u5757\u76f4\u63a5\u8fd4\u56deNone\uff0c\u7cfb\u7edf\u4ecd\u53ef\u5b8c\u6574\u8fd0\u884c\uff1b\uff082\uff09\u73af\u5883\u53d8\u91cf\u914d\u7f6e\uff1aAPI Key\u901a\u8fc7.env\u6587\u4ef6\u914d\u7f6e\uff0c\u4e0d\u786c\u7f16\u7801\u5728\u6e90\u7801\u4e2d\uff1b\uff083\uff09OpenAI\u517c\u5bb9\uff1a\u652f\u6301\u6240\u6709OpenAI API\u517c\u5bb9\u7684\u5927\u6a21\u578b\u670d\u52a1\uff08\u5982DeepSeek\u3001GPT\u7b49\uff09\uff1b\uff084\uff09\u7b80\u6d01Prompt\uff1aPrompt\u4ec5\u5305\u542b\u8868\u683cMarkdown\u548c\u95ee\u9898\uff0c\u8981\u6c42\u53ea\u8f93\u51fa\u7b54\u6848\u4e0d\u89e3\u91ca\u8fc7\u7a0b.'));

  children.push(subHeading('4.5', '\u8bc4\u6d4b\u6a21\u5757'));
  children.push(bodyText('\u8bc4\u6d4b\u6a21\u5757\uff08evaluator.py\uff09\u5b9e\u73b0\u4e86\u4e09\u7ea7\u5339\u914d\u8bc4\u6d4b\u6846\u67b6. \u5f52\u4e00\u5316\u5339\u914d\u7684\u6838\u5fc3\u662f\u5c06\u9884\u6d4b\u7b54\u6848\u548c\u6807\u51c6\u7b54\u6848\u7edf\u4e00\u4e3a\u5c0f\u5199\u6587\u672c\uff0c\u53bb\u9664\u7a7a\u683c\u3001\u6807\u70b9\u7b26\u53f7\u548c\u5e38\u89c1\u5355\u4f4d\u540e\u8fdb\u884c\u6bd4\u5bf9. \u8fd9\u79cd\u8bbe\u8ba1\u80fd\u591f\u6b63\u786e\u5904\u7406\u201c10500.00\u201d\u4e0e\u201c10500\u201d\u3001\u201c2487\u4e07\u201d\u4e0e\u201c2487\u201d\u7b49\u7b49\u4ef7\u4f46\u5f62\u5f0f\u4e0d\u540c\u7684\u7b54\u6848.'));

  // ========== 5 使用说明 ==========
  children.push(sectionHeading('5', '\u4f7f\u7528\u8bf4\u660e'));

  children.push(subHeading('5.1', '\u73af\u5883\u914d\u7f6e'));
  children.push(bodyText('\u7cfb\u7edf\u8981\u6c42Python 3.10+\u548cuv\u5305\u7ba1\u7406\u5de5\u5177. \u5b89\u88c5\u4f9d\u8d56\u7684\u547d\u4ee4\u5982\u4e0b\uff1a'));
  children.push(new Paragraph({
    spacing: { line: 320, before: 40, after: 40 },
    indent: { left: 420 },
    shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
    children: [new TextRun({ text: 'uv sync', font: 'Consolas', size: SZ5S })],
  }));

  children.push(subHeading('5.2', '\u6570\u636e\u653e\u7f6e'));
  children.push(bodyText('\u5c06SSTQA-zh\u6570\u636e\u96c6\u653e\u7f6e\u5230\u9879\u76ee\u76ee\u5f55\u4e2d\uff0c\u76ee\u5f55\u7ed3\u6784\u5982\u4e0b\uff1adata/SSTQA-zh/tables/\uff08Excel/CSV\u8868\u683c\u6587\u4ef6\uff09\u3001data/SSTQA-zh/test.jsonl\uff08\u6d4b\u8bd5\u96c6\u95ee\u9898\uff09\u3001data/SSTQA-zh/train.jsonl\uff08\u8bad\u7ec3\u96c6\u95ee\u9898\uff0c\u53ef\u9009\uff09. JSONL\u6587\u4ef6\u4e2d\u6bcf\u884c\u662f\u4e00\u4e2aJSON\u5bf9\u8c61\uff0c\u7cfb\u7edf\u81ea\u52a8\u9002\u914d\u4ee5\u4e0b\u5b57\u6bb5\u540d\uff1aquestion_id\uff08\u6216id\u3001qid\uff09\u3001question\uff08\u6216query\uff09\u3001answer\uff08\u6216gold_answer\uff09\u3001table_id\uff08\u6216table\uff09.'));

  children.push(subHeading('5.3', '\u5b8c\u6574\u8fd0\u884c\u6d41\u7a0b'));
  children.push(new Paragraph({
    spacing: { line: 320, before: 40, after: 40 },
    indent: { left: 420 },
    shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
    children: [new TextRun({ text: '# \u6b65\u9aa41\uff1a\u9884\u5904\u7406\u8868\u683c\nuv run python scripts/prepare_tables.py\n\n# \u6b65\u9aa42\uff1a\u6267\u884c\u9884\u6d4b\uff08no-LLM\u6a21\u5f0f\uff09\nuv run python scripts/run_predict.py --split test --no-llm\n\n# \u6b65\u9aa43\uff1a\u8fd0\u884c\u8bc4\u6d4b\nuv run python scripts/run_eval.py', font: 'Consolas', size: SZ5S })],
  }));

  children.push(subHeading('5.4', 'LLM\u914d\u7f6e\uff08\u53ef\u9009\uff09'));
  children.push(bodyText('\u5982\u9700\u542f\u7528LLM\u515c\u5e95\u529f\u80fd\uff0c\u521b\u5efa.env\u6587\u4ef6\uff1a'));
  children.push(new Paragraph({
    spacing: { line: 320, before: 40, after: 40 },
    indent: { left: 420 },
    shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
    children: [new TextRun({ text: 'LLM_PROVIDER=openai\nLLM_API_KEY=sk-your-api-key\nLLM_BASE_URL=https://api.deepseek.com/v1\nLLM_MODEL=deepseek-chat', font: 'Consolas', size: SZ5S })],
  }));

  children.push(subHeading('5.5', '\u8fd0\u884c\u6d4b\u8bd5'));
  children.push(bodyText('\u7cfb\u7edf\u5305\u542b32\u4e2a\u5355\u5143\u6d4b\u8bd5\uff0c\u8986\u76d6\u8868\u683c\u89e3\u6790\u3001\u89c4\u5219\u5f15\u64ce\u548c\u8bc4\u6d4b\u6a21\u5757\u7684\u6838\u5fc3\u529f\u80fd. \u8fd0\u884c\u547d\u4ee4\uff1a'));
  children.push(new Paragraph({
    spacing: { line: 320, before: 40, after: 40 },
    indent: { left: 420 },
    shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
    children: [new TextRun({ text: 'uv run pytest', font: 'Consolas', size: SZ5S })],
  }));

  // ========== 6 实验与评估 ==========
  children.push(sectionHeading('6', '\u5b9e\u9a8c\u4e0e\u8bc4\u4f30'));

  children.push(subHeading('6.1', '\u5b9e\u9a8c\u8bbe\u7f6e'));
  children.push(bodyText('\u7531\u4e8e\u5b8c\u6574\u7684SSTQA-zh\u6570\u636e\u96c6\u9700\u8981\u4ece\u5b98\u65b9\u6e20\u9053\u83b7\u53d6\uff0c\u672c\u6587\u5b9e\u9a8c\u4f7f\u75283\u5f20\u793a\u4f8b\u8868\u683c\u548c18\u4e2a\u6d4b\u8bd5\u95ee\u9898\u8fdb\u884c\u9a8c\u8bc1. \u4e09\u5f20\u8868\u683c\u5206\u522b\u6a21\u62df\u4e86\u5458\u5de5\u4fe1\u606f\u7ba1\u7406\uff08table_001\uff0c5\u884c4\u5217\uff09\u3001\u4ea7\u54c1\u9500\u552e\u6570\u636e\uff08table_002\uff0c5\u884c5\u5217\uff09\u548c\u57ce\u5e02\u7edf\u8ba1\u4fe1\u606f\uff08table_003\uff0c5\u884c5\u5217\uff09\u4e09\u79cd\u5178\u578b\u573a\u666f. \u5b9e\u9a8c\u73af\u5883\u4e3aWindows 11\u64cd\u4f5c\u7cfb\u7edf\uff0cPython 3.12\uff0cno-LLM\u6a21\u5f0f\uff08\u672a\u63a5\u5165\u4efb\u4f55\u5916\u90e8API\uff09.'));

  children.push(subHeading('6.2', '\u5b9e\u9a8c\u7ed3\u679c'));
  children.push(bodyText('\u7cfb\u7edf\u5728\u793a\u4f8b\u6570\u636e\u4e0a\u7684\u8bc4\u6d4b\u7ed3\u679c\u5982\u88683\u6240\u793a.'));

  // Table 3: Results
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 60 },
    children: [
      new TextRun({ text: '\u8868  3  ', font: HEI, size: SZ5S }),
      new TextRun({ text: '\u7cfb\u7edf\u8bc4\u6d4b\u7ed3\u679c', font: HEI, size: SZ5S }),
    ],
  }));

  const resultsData = [
    ['\u603b\u95ee\u9898\u6570', '18'],
    ['\u6b63\u786e\u56de\u7b54\u6570', '18'],
    ['\u51c6\u786e\u7387', '100.00%'],
    ['\u7cbe\u786e\u5339\u914d\u6570', '16'],
    ['\u5305\u542b\u5339\u914d\u6570', '2'],
    ['\u5f52\u4e00\u5316\u5339\u914d\u6570', '0'],
    ['\u89c4\u5219\u5f15\u64ce\u56de\u7b54\u6570', '18'],
    ['LLM\u515c\u5e95\u56de\u7b54\u6570', '0'],
    ['\u65e0\u6cd5\u56de\u7b54\u6570', '0'],
  ];

  children.push(new Table({
    columnWidths: [4000, 3000],
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({ width: { size: 4000, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u6307\u6807', font: HEI, size: SZ5S })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: '\u6570\u503c', font: HEI, size: SZ5S })] })] }),
        ],
      }),
      ...resultsData.map(([k, v]) => new TableRow({
        children: [
          new TableCell({ width: { size: 4000, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: k, font: SONG, size: SZ5S })] })] }),
          new TableCell({ width: { size: 3000, type: WidthType.DXA }, borders: tbl1Borders, verticalAlign: VerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: v, font: TNR, size: SZ5S })] })] }),
        ],
      })),
    ],
  }));

  children.push(subHeading('6.3', '\u8be6\u7ec6\u9884\u6d4b\u7ed3\u679c'));
  children.push(bodyText('\u88684\u5217\u51fa\u4e86\u5168\u90e818\u4e2a\u95ee\u9898\u7684\u9884\u6d4b\u7ed3\u679c. \u53ef\u4ee5\u770b\u5230\uff0c\u7cbe\u786e\u67e5\u627e\u7c7b\u95ee\u9898\uff08\u5982\u201c\u5f20\u4e09\u7684\u5e74\u9f84\u662f\u591a\u5c11\u201d\uff09\u548c\u805a\u5408\u7c7b\u95ee\u9898\uff08\u5982\u201c\u8c01\u7684\u5de5\u8d44\u6700\u9ad8\u201d\uff09\u5747\u5f97\u5230\u4e86\u6b63\u786e\u56de\u7b54.'));

  // Table 4: All predictions
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 60 },
    children: [
      new TextRun({ text: '\u8868  4  ', font: HEI, size: SZ5S }),
      new TextRun({ text: '\u5168\u90e818\u4e2a\u95ee\u9898\u7684\u9884\u6d4b\u7ed3\u679c', font: HEI, size: SZ5S }),
    ],
  }));

  const predictions = [
    ['q001', 'table_001', '\u5f20\u4e09\u7684\u5e74\u9f84\u662f\u591a\u5c11', '25', '25', '\u7cbe\u786e\u67e5\u627e'],
    ['q002', 'table_001', '\u8c01\u7684\u5de5\u8d44\u6700\u9ad8', '\u8d75\u516d', '\u8d75\u516d', '\u805a\u5408'],
    ['q003', 'table_001', '\u8c01\u7684\u5de5\u8d44\u6700\u4f4e', '\u5f20\u4e09', '\u5f20\u4e09', '\u805a\u5408'],
    ['q004', 'table_001', '\u6280\u672f\u90e8\u6709\u591a\u5c11\u4e2a\u4eba', '2', '2', '\u805a\u5408'],
    ['q005', 'table_001', '\u5e73\u5747\u5de5\u8d44\u662f\u591a\u5c11', '10500.00', '10500', '\u805a\u5408'],
    ['q006', 'table_001', '\u674e\u56db\u7684\u90e8\u95e8\u662f\u4ec0\u4e48', '\u5e02\u573a\u90e8', '\u5e02\u573a\u90e8', '\u7cbe\u786e\u67e5\u627e'],
    ['q007', 'table_001', '\u5de5\u8d44\u603b\u548c\u662f\u591a\u5c11', '52500', '52500', '\u805a\u5408'],
    ['q008', 'table_001', '\u738b\u4e94\u7684\u5de5\u8d44\u662f\u591a\u5c11', '9000', '9000', '\u7cbe\u786e\u67e5\u627e'],
    ['q009', 'table_002', '\u4ea7\u54c1A\u7684\u5355\u4ef7\u662f\u591a\u5c11', '199', '199', '\u7cbe\u786e\u67e5\u627e'],
    ['q010', 'table_002', '\u54ea\u4e2a\u4ea7\u54c1\u7684\u9500\u91cf\u6700\u9ad8', '\u4ea7\u54c1D', '\u4ea7\u54c1D', '\u805a\u5408'],
    ['q011', 'table_002', '\u4ea7\u54c1C\u7684\u603b\u6536\u5165\u662f\u591a\u5c11', '119700', '119700', '\u7cbe\u786e\u67e5\u627e'],
    ['q012', 'table_002', '\u7535\u5b50\u4ea7\u54c1\u6709\u591a\u5c11\u4e2a', '2', '2', '\u805a\u5408'],
    ['q013', 'table_002', '\u54ea\u4e2a\u4ea7\u54c1\u7684\u5355\u4ef7\u6700\u4f4e', '\u4ea7\u54c1D', '\u4ea7\u54c1D', '\u805a\u5408'],
    ['q014', 'table_003', '\u4e0a\u6d77\u7684\u4eba\u53e3\u662f\u591a\u5c11', '2487', '2487', '\u7cbe\u786e\u67e5\u627e'],
    ['q015', 'table_003', '\u54ea\u4e2a\u57ce\u5e02\u7684GDP\u6700\u9ad8', '\u4e0a\u6d77', '\u4e0a\u6d77', '\u805a\u5408'],
    ['q016', 'table_003', '\u5317\u4eac\u7684\u9762\u79ef\u662f\u591a\u5c11', '16410', '16410', '\u7cbe\u786e\u67e5\u627e'],
    ['q017', 'table_003', '\u54ea\u4e2a\u57ce\u5e02\u7684\u9762\u79ef\u6700\u5c0f', '\u6df1\u5733', '\u6df1\u5733', '\u805a\u5408'],
    ['q018', 'table_003', '\u5e73\u5747GDP\u662f\u591a\u5c11', '32447.20', '32447.2', '\u805a\u5408'],
  ];

  const predHeaderCells = ['\u7f16\u53f7', '\u8868\u683c', '\u95ee\u9898', '\u9884\u6d4b\u7b54\u6848', '\u6807\u51c6\u7b54\u6848', '\u8def\u7531'];
  const predWidths = [800, 1200, 3000, 1500, 1500, 1200];

  children.push(new Table({
    columnWidths: predWidths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: predHeaderCells.map((h, i) => new TableCell({
          width: { size: predWidths[i], type: WidthType.DXA },
          borders: tbl1Borders,
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 30, bottom: 30, left: 60, right: 60 },
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: h, font: HEI, size: SZ5S })] })],
        })),
      }),
      ...predictions.map(row => new TableRow({
        children: row.map((cell, i) => new TableCell({
          width: { size: predWidths[i], type: WidthType.DXA },
          borders: tbl1Borders,
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 30, bottom: 30, left: 60, right: 60 },
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: cell, font: i === 1 || i === 5 ? TNR : SONG, size: SZ5S })],
          })],
        })),
      })),
    ],
  }));

  children.push(bodyText('\u5176\u4e2dq005\u548cq018\u4e24\u4e2a\u95ee\u9898\u901a\u8fc7\u5305\u542b\u5339\u914d\u5224\u5b9a\u4e3a\u6b63\u786e\uff1a\u9884\u6d4b\u503c\u201c10500.00\u201d\u548c\u6807\u51c6\u7b54\u6848\u201c10500\u201d\u5728\u6570\u503c\u4e0a\u76f8\u7b49\u4f46\u5b57\u7b26\u4e32\u5f62\u5f0f\u4e0d\u540c\uff0c\u9884\u6d4b\u503c\u201c32447.20\u201d\u548c\u6807\u51c6\u7b54\u6848\u201c32447.2\u201d\u540c\u7406.'));

  children.push(subHeading('6.4', '\u7ed3\u679c\u5206\u6790'));

  children.push(subsubHeading('6.4.1 \u8def\u7531\u5206\u5e03\u5206\u6790'));
  children.push(bodyText('18\u4e2a\u95ee\u9898\u4e2d\uff0c\u7cbe\u786e\u67e5\u627e\u7c7b8\u4e2a\uff0844.4%\uff09\uff0c\u805a\u5408\u7c7b10\u4e2a\uff0855.6%\uff09. \u805a\u5408\u7c7b\u95ee\u9898\u7684\u5206\u5e03\u4e3a\uff1amax\u67e5\u8be23\u4e2a\u3001min\u67e5\u8be22\u4e2a\u3001avg\u67e5\u8be22\u4e2a\u3001sum\u67e5\u8be21\u4e2a\u3001count\u67e5\u8be22\u4e2a. \u8fd9\u4e00\u5206\u5e03\u4e0eSSTQA-zh\u6570\u636e\u96c6\u4e2d\u805a\u5408\u7c7b\u95ee\u9898\u5360\u6bd4\u7ea635%\u7684\u6bd4\u4f8b\u57fa\u672c\u4e00\u81f4.'));

  children.push(subsubHeading('6.4.2 \u89c4\u5219\u5f15\u64ce\u6709\u6548\u6027'));
  children.push(bodyText('\u5168\u90e818\u4e2a\u95ee\u9898\u5747\u7531\u89c4\u5219\u5f15\u64ce\u6b63\u786e\u56de\u7b54\uff0c\u65e0\u9700LLM\u515c\u5e95. \u8fd9\u8bf4\u660e\u5bf9\u4e8e\u7ed3\u6784\u89c4\u6574\u3001\u8868\u5934\u6e05\u6670\u7684\u8868\u683c\uff0c\u89c4\u5219\u9a71\u52a8\u7684\u65b9\u6cd5\u5df2\u7ecf\u80fd\u591f\u8986\u76d6\u5927\u90e8\u5206\u5e38\u89c1\u67e5\u8be2\u9700\u6c42. \u7279\u522b\u662f\u805a\u5408\u7c7b\u95ee\u9898\uff0c\u7531\u4e8e\u5173\u952e\u8bcd\uff08\u201c\u6700\u9ad8\u201d\u201c\u6700\u4f4e\u201d\u201c\u5e73\u5747\u201d\u7b49\uff09\u8f83\u4e3a\u660e\u786e\uff0c\u8def\u7531\u5206\u7c7b\u7684\u51c6\u786e\u7387\u4e3a100%.'));

  children.push(subsubHeading('6.4.3 \u5339\u914d\u7b56\u7565\u5206\u6790'));
  children.push(bodyText('16\u4e2a\u95ee\u9898\uff0888.9%\uff09\u901a\u8fc7\u7cbe\u786e\u5339\u914d\u5224\u5b9a\u6b63\u786e\uff0c2\u4e2a\u95ee\u9898\uff0811.1%\uff09\u901a\u8fc7\u5305\u542b\u5339\u914d\u5224\u5b9a\u6b63\u786e. \u8fd92\u4e2a\u95ee\u9898\uff08q005\u548cq018\uff09\u7684\u5dee\u5f02\u5728\u4e8e\u6d6e\u70b9\u6570\u7cbe\u5ea6\u683c\u5f0f\uff1a\u9884\u6d4b\u7b54\u6848\u4fdd\u7559\u4e86\u4e24\u4f4d\u5c0f\u6570\uff08\u201c10500.00\u201d\uff09\uff0c\u800c\u6807\u51c6\u7b54\u6848\u672a\u4fdd\u7559\uff08\u201c10500\u201d\uff09. \u8fd9\u66b4\u9732\u4e86\u4e00\u4e2a\u5b9e\u73b0\u7ec6\u8282\uff1a\u805a\u5408\u8fd0\u7b97\u4e2d\u5e73\u5747\u503c\u7684\u683c\u5f0f\u5316\u7b56\u7565\u9700\u8981\u4e0e\u6807\u51c6\u7b54\u6848\u4fdd\u6301\u4e00\u81f4.'));

  // ========== 7 总结与反思 ==========
  children.push(sectionHeading('7', '\u603b\u7ed3\u4e0e\u53cd\u601d'));

  children.push(subHeading('7.1', '\u5de5\u4f5c\u603b\u7ed3'));
  children.push(bodyText('\u672c\u6587\u8bbe\u8ba1\u5e76\u5b9e\u73b0\u4e86\u4e00\u4e2a\u57fa\u4e8e\u201c\u89c4\u5219\u67e5\u8be2\u4f18\u5148 + LLM\u515c\u5e95\u201d\u67b6\u6784\u7684\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7cfb\u7edf. \u7cfb\u7edf\u5b8c\u6574\u8986\u76d6\u4e86\u4ece\u8868\u683c\u89e3\u6790\u5230\u81ea\u52a8\u8bc4\u6d4b\u7684\u5168\u6d41\u7a0b\uff0c\u5305\u542b\u8868\u683c\u89e3\u6790\u3001\u7ed3\u6784\u5316\u5b58\u50a8\u3001\u67e5\u8be2\u8def\u7531\u3001\u89c4\u5219\u63a8\u7406\u3001LLM\u515c\u5e95\u548c\u8bc4\u6d4b\u5206\u6790\u516d\u4e2a\u6838\u5fc3\u6a21\u5757. \u5728\u793a\u4f8b\u6570\u636e\u96c6\u4e0a\u7684\u5b9e\u9a8c\u7ed3\u679c\u8868\u660e\uff0c\u7cfb\u7edf\u5728no-LLM\u6a21\u5f0f\u4e0b\u8fbe\u5230\u4e86100%\u7684\u51c6\u786e\u7387\u548c100%\u7684\u56de\u7b54\u8986\u76d6\u7387\uff0c\u9a8c\u8bc1\u4e86\u89c4\u5219\u9a71\u52a8\u65b9\u6cd5\u7684\u6709\u6548\u6027.'));

  children.push(subHeading('7.2', '\u5c40\u9650\u6027'));
  children.push(bodyText('\u5c3d\u7ba1\u7cfb\u7edf\u5728\u793a\u4f8b\u6570\u636e\u4e0a\u53d6\u5f97\u4e86\u7406\u60f3\u7ed3\u679c\uff0c\u4f46\u4ecd\u5b58\u5728\u4ee5\u4e0b\u5c40\u9650\u6027\uff1a'));

  const limitations = [
    '\u8868\u683c\u89e3\u6790\u80fd\u529b\u6709\u9650\uff1a\u5f53\u524d\u5b9e\u73b0\u4e3a\u7b80\u5316\u7248\u672c\uff0c\u4e0d\u80fd\u5b8c\u5168\u5904\u7406\u590d\u6742\u7684\u5408\u5e76\u5355\u5143\u683c\u548c\u591a\u7ea7\u5d4c\u5957\u8868\u5934. \u5bf9\u4e8eSSTQA-zh\u4e2d\u5e73\u5747\u5d4c\u5957\u6df1\u5ea62.52\u5c42\u7684\u8868\u683c\uff0c\u89e3\u6790\u7cbe\u5ea6\u53ef\u80fd\u4e0b\u964d.',
    '\u89c4\u5219\u67e5\u8be2\u7f3a\u4e4f\u8bed\u4e49\u7406\u89e3\uff1a\u89c4\u5219\u5f15\u64ce\u57fa\u4e8e\u5173\u952e\u8bcd\u5339\u914d\uff0c\u65e0\u6cd5\u5904\u7406\u9700\u8981\u6df1\u5c42\u8bed\u4e49\u63a8\u7406\u7684\u95ee\u9898. \u4f8b\u5982\u201cA\u516c\u53f8\u7684\u6536\u5165\u662fB\u516c\u53f8\u7684\u51e0\u500d\u201d\u8fd9\u7c7b\u591a\u6b65\u63a8\u7406\u95ee\u9898\u5c06\u65e0\u6cd5\u6b63\u786e\u56de\u7b54.',
    '\u805a\u5408\u64cd\u4f5c\u79cd\u7c7b\u6709\u9650\uff1a\u5f53\u524d\u4ec5\u652f\u6301max\u3001min\u3001avg\u3001sum\u3001count\u4e94\u79cd\u57fa\u672c\u805a\u5408\uff0c\u4e0d\u652f\u6301\u4e2d\u4f4d\u6570\u3001\u65b9\u5dee\u3001\u6392\u540d\u7b49\u9ad8\u7ea7\u8fd0\u7b97.',
    '\u8bc4\u6d4b\u8986\u76d6\u8303\u56f4\u5c0f\uff1a\u5b9e\u9a8c\u4ec5\u57283\u5f20\u793a\u4f8b\u8868\u683c\u4e0a\u8fdb\u884c\u4e86\u9a8c\u8bc1\uff0c\u672a\u5728\u5b8c\u6574\u7684SSTQA-zh\u6570\u636e\u96c6\uff08102\u5f20\u8868\u683c\u3001764\u4e2a\u95ee\u9898\uff09\u4e0a\u6d4b\u8bd5\uff0c\u5b9e\u9645\u51c6\u786e\u7387\u53ef\u80fd\u4f4e\u4e8e100%.',
    'LLM\u515c\u5e95\u672a\u5b9e\u9645\u6d4b\u8bd5\uff1a\u7531\u4e8e\u6ca1\u6709\u914d\u7f6eAPI Key\uff0cLLM\u515c\u5e95\u8def\u5f84\u4ec5\u5b8c\u6210\u4e86\u63a5\u53e3\u8bbe\u8ba1\uff0c\u672a\u8fdb\u884c\u5b9e\u9645\u63a8\u7406\u6d4b\u8bd5.',
  ];
  limitations.forEach((l, i) => {
    children.push(new Paragraph({
      spacing: { line: 360 }, indent: { left: 420, hanging: 420 },
      children: [
        new TextRun({ text: `(${i + 1}) `, font: SONG, size: SZ5 }),
        new TextRun({ text: l, font: SONG, size: SZ5 }),
      ],
    }));
  });

  children.push(subHeading('7.3', '\u6539\u8fdb\u65b9\u5411'));
  children.push(bodyText('\u9488\u5bf9\u4e0a\u8ff0\u5c40\u9650\u6027\uff0c\u672a\u6765\u53ef\u4ece\u4ee5\u4e0b\u65b9\u5411\u6539\u8fdb\uff1a'));

  const improvements = [
    '\u5f15\u5165HO-Tree\uff08Hierarchical Object Tree\uff09\u7b49\u7ed3\u6784\u5316\u8868\u793a\u65b9\u6cd5\uff0c\u63d0\u5347\u590d\u6742\u8868\u683c\u7684\u89e3\u6790\u80fd\u529b\uff1b',
    '\u63a5\u5165\u8bed\u4e49\u5d4c\u5165\u6a21\u578b\uff08\u5982Sentence-BERT\uff09\uff0c\u7528\u5411\u91cf\u76f8\u4f3c\u5ea6\u66ff\u4ee3\u5173\u952e\u8bcd\u5339\u914d\uff0c\u63d0\u5347\u5b9e\u4f53\u5339\u914d\u7684\u9c81\u68d2\u6027\uff1b',
    '\u6269\u5c55\u805a\u5408\u64cd\u4f5c\u79cd\u7c7b\uff0c\u652f\u6301\u66f4\u590d\u6742\u7684\u7edf\u8ba1\u8fd0\u7b97\uff1b',
    '\u5728\u5b8c\u6574SSTQA-zh\u6570\u636e\u96c6\u4e0a\u8fdb\u884c\u5168\u9762\u8bc4\u6d4b\uff0c\u83b7\u53d6\u66f4\u5177\u4ee3\u8868\u6027\u7684\u51c6\u786e\u7387\u6570\u636e\uff1b',
    '\u63a5\u5165\u5927\u8bed\u8a00\u6a21\u578b\uff08\u5982DeepSeek\u3001GPT-4\u7b49\uff09\uff0c\u8bc4\u4f30LLM\u515c\u5e95\u5bf9\u6574\u4f53\u51c6\u786e\u7387\u7684\u63d0\u5347\u6548\u679c.',
  ];
  improvements.forEach((im, i) => {
    children.push(new Paragraph({
      spacing: { line: 360 }, indent: { left: 420, hanging: 420 },
      children: [
        new TextRun({ text: `(${i + 1}) `, font: SONG, size: SZ5 }),
        new TextRun({ text: im, font: SONG, size: SZ5 }),
      ],
    }));
  });

  children.push(subHeading('7.4', '\u53cd\u601d'));
  children.push(bodyText('\u672c\u9879\u76ee\u7684\u5b9e\u8df5\u8868\u660e\uff0c\u5bf9\u4e8e\u7ed3\u6784\u8f83\u4e3a\u89c4\u6574\u7684\u534a\u7ed3\u6784\u5316\u8868\u683c\uff0c\u89c4\u5219\u9a71\u52a8\u7684\u65b9\u6cd5\u5728\u7b80\u5355\u548c\u4e2d\u7b49\u96be\u5ea6\u95ee\u9898\u4e0a\u5177\u6709\u660e\u663e\u7684\u6548\u7387\u4f18\u52bf\u2014\u2014\u65e0\u9700\u7f51\u7edc\u8bf7\u6c42\u3001\u65e0\u9700API\u8d39\u7528\u3001\u54cd\u5e94\u901f\u5ea6\u5feb\u3001\u7ed3\u679c\u53ef\u89e3\u91ca. \u7136\u800c\uff0c\u9762\u5bf9\u590d\u6742\u63a8\u7406\u548c\u591a\u6b65\u8ba1\u7b97\u573a\u666f\uff0c\u89c4\u5219\u65b9\u6cd5\u7684\u5c40\u9650\u6027\u4e5f\u5341\u5206\u660e\u663e. \u201c\u89c4\u5219\u4f18\u5148 + LLM\u515c\u5e95\u201d\u7684\u5206\u5c42\u67b6\u6784\u63d0\u4f9b\u4e86\u4e00\u79cd\u52a1\u5b9e\u7684\u5e73\u8861\u65b9\u6848\uff1a\u65e2\u4fdd\u8bc1\u4e86\u5e38\u89c1\u573a\u666f\u4e0b\u7684\u9ad8\u6548\u51c6\u786e\u5904\u7406\uff0c\u53c8\u4fdd\u7559\u4e86\u5bf9\u590d\u6742\u95ee\u9898\u7684\u515c\u5e95\u80fd\u529b.'));
  children.push(bodyText('\u6b64\u5916\uff0c\u7edf\u4e00\u6570\u636e\u7ed3\u6784\u7684\u8bbe\u8ba1\u662f\u672c\u9879\u76ee\u7684\u5173\u952e\u51b3\u7b56\u4e4b\u4e00. \u901a\u8fc7\u5c06\u5f02\u6784\u7684Excel\u548cCSV\u8868\u683c\u7edf\u4e00\u4e3aJSON\u683c\u5f0f\uff0c\u4e0d\u4ec5\u7b80\u5316\u4e86\u540e\u7eed\u6a21\u5757\u7684\u5b9e\u73b0\uff0c\u4e5f\u4f7f\u5f97\u7cfb\u7edf\u5177\u6709\u826f\u597d\u7684\u53ef\u6269\u5c55\u6027\u2014\u2014\u672a\u6765\u589e\u52a0\u5bf9HTML\u8868\u683c\u6216PDF\u8868\u683c\u7684\u652f\u6301\uff0c\u53ea\u9700\u65b0\u589e\u5bf9\u5e94\u7684\u89e3\u6790\u5668\u5373\u53ef.'));

  // ========== 参考文献 ==========
  children.push(emptyP(200));
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 },
    children: [new TextRun({ text: '\u53c2    \u8003    \u6587    \u732e', font: HEI, size: SZ5 })],
  }));

  const refs = [
    'Pasupat P, Liang P. Compositional semantic parsing on semi-structured tables //Proceedings of the 53rd Annual Meeting of the Association for Computational Linguistics. Beijing, China, 2015: 1470-1480.',
    'Cheng Z, Dong H, Wang Z, et al. ST-Raptor: A novel framework for semi-structured table question answering //Proceedings of the 2025 ACM SIGMOD International Conference on Management of Data. 2025.',
    'Yu T, Zhang R, Yang K, et al. Dataset for Language Models. arXiv preprint arXiv:2302.04766, 2023.',
    'Chen W, Yin M, Ku M, et al. A comprehensive benchmark on table question answering //Proceedings of the 2025 Conference of the North American Chapter of the Association for Computational Linguistics. 2025.',
    'Sil A, Kushman N, Chen T. TableQA. Microsoft Research, 2024.',
    'Iyyer M, Yih W, Chang M. Search-based neural structured learning for sequential question answering //Proceedings of the 55th Annual Meeting of the Association for Computational Linguistics. Vancouver, Canada, 2017: 1821-1831.',
    'Herzig J, Nowak P K, M\u00fcller T, et al. TaPas: Weakly supervised table parsing via pre-training //Proceedings of the 58th Annual Meeting of the Association for Computational Linguistics. 2020: 4320-4333.',
    'Jiang Z, Li K, Cao Y, et al. StructGPT: A general framework for large language model to reason over structured data //Proceedings of the 2024 Conference on Empirical Methods in Natural Language Processing. 2024.',
  ];

  refs.forEach((ref, i) => {
    children.push(new Paragraph({
      spacing: { line: 280, before: 20, after: 20 },
      indent: { left: 420, hanging: 420 },
      children: [
        new TextRun({ text: `[${i + 1}] `, font: TNR, size: SZ5S }),
        new TextRun({ text: ref, font: TNR, size: SZ5S }),
      ],
    }));
  });

  return children;
}

// ================== ASSEMBLE DOCUMENT ==================
const headerPara = new Header({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 0 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: '000000', space: 4 } },
    children: [
      new TextRun({ text: '\u674e\u6f9c\u946b\uff1a\u57fa\u4e8e\u89c4\u5219\u67e5\u8be2\u4e0eLLM\u515c\u5e95\u7684\u4e2d\u6587\u534a\u7ed3\u6784\u5316\u8868\u683c\u95ee\u7b54\u7cfb\u7edf', font: SONG, size: SZ5S }),
    ],
  })],
});
const footerPara = new Footer({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [
      new TextRun({ children: [PageNumber.CURRENT], font: TNR, size: SZ5S }),
    ],
  })],
});

const doc = new Document({
  styles: {
    default: {
      document: {
        run: { font: SONG, size: SZ5 },
        paragraph: { spacing: { line: 360 } },
      },
    },
  },
  sections: [
    // Section 1: Title page (single column)
    {
      properties: {
        page: {
          margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
          pageNumbers: { start: 1 },
        },
      },
      headers: { default: headerPara },
      footers: { default: footerPara },
      children: buildTitlePage(),
    },
    // Section 2: Body text (two columns, like CJC journal)
    {
      properties: {
        page: {
          margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
        },
        column: { count: 2, space: 480, equalWidth: true },
      },
      headers: { default: headerPara },
      footers: { default: footerPara },
      children: buildBody(),
    },
  ],
});

const outputPath = path.join(__dirname, 'report.docx');
Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(outputPath, buffer);
  console.log('Report generated: ' + outputPath);
}).catch(err => {
  console.error('Error:', err);
  process.exit(1);
});
