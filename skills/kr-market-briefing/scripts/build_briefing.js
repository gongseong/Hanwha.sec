const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, AlignmentType, VerticalAlign, ImageRun, Footer,
  TabStopType,
} = require("docx");
const fs = require("fs");

// Hanwha Investment & Securities CI palette (from github.com/gongseong/Hanwha.sec
// -> "한화투자증권 애널리스트 세미나 템플릿.dc.html")
const ORANGE = "F37321"; // primary brand accent
const NAVY = "353968";   // secondary / structural
const BODY = "3A3A3A";   // body text
const CAPTION = "8A8A8A"; // captions / source lines
const PAGE_NO = "9A9A9A"; // page numbers, muted labels
const BORDER = "C7C9CC"; // table/box borders
const TITLE_BLACK = "111111";

// Up/down convention kept separate from brand color for readability (red=상승, blue=하락)
const UP = "C00000";
const DOWN = "1F4E79";

function sectionHeading(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 220, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ORANGE, space: 1 } },
    children: [new TextRun({ font: FONT, text, bold: true, color: ORANGE, size: 24 })],
  });
}

function bodyPara(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 130, line: 300, lineRule: "auto" },
    children: [new TextRun({ font: FONT, text, size: 20, color: BODY, ...opts })],
  });
}

function bullet(text, opts = {}) {
  return new Paragraph({
    numbering: { reference: "briefing-bullets", level: 0 },
    spacing: { after: 70, line: 180, lineRule: "auto" },
    children: [new TextRun({ font: FONT, text, size: 16, color: BODY, ...opts })],
  });
}

function bulletRuns(children) {
  return new Paragraph({
    numbering: { reference: "briefing-bullets", level: 0 },
    spacing: { after: 70, line: 180, lineRule: "auto" },
    children,
  });
}

function subLabel(text) {
  return new Paragraph({
    spacing: { before: 90, after: 50, line: 180, lineRule: "auto" },
    children: [new TextRun({ font: FONT, text, bold: true, size: 16, color: NAVY })],
  });
}

function upDown(text) {
  const isUp = text.includes("+");
  return new TextRun({ font: FONT, text, bold: true, color: isUp ? UP : DOWN, size: 16 });
}

const PAGE_MARGIN = 1080; // 0.75in left/right
const PAGE_MARGIN_V = 600; // top; loosened when content is light, tighten back toward 340 if pages start overflowing
const PAGE_MARGIN_BOTTOM = 1300; // body bottom margin, reserves room for the fixed footer
const FOOTER_DISTANCE = 260; // gap from page bottom edge to footer content
const CONTENT_WIDTH = 11906 - PAGE_MARGIN * 2; // 9746 DXA usable width on A4
const INDEX_TABLE_WIDTH = 9700;
const INDEX_COL_WIDTH = INDEX_TABLE_WIDTH / 4; // 2425

function makeIndexTable() {
  const NAME_W = 1400, CLOSE_W = 1150, CHG_W = 1150, PCT_W = 1150;
  const COLW = [NAME_W, CLOSE_W, CHG_W, PCT_W, NAME_W, CLOSE_W, CHG_W, PCT_W];

  const DIVIDER = { style: BorderStyle.DOUBLE, size: 6, color: BORDER };

  const header = ["구분", "종가", "전일대비", "등락률", "구분", "종가", "전일대비", "등락률"].map(
    (t, i) =>
      new TableCell({
        width: { size: COLW[i], type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: NAVY },
        verticalAlign: VerticalAlign.CENTER,
        borders: i === 3 ? { right: DIVIDER } : i === 4 ? { left: DIVIDER } : undefined,
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ font: FONT, text: t, bold: true, color: "FFFFFF", size: 16 })],
          }),
        ],
      })
  );

  const cellBorder = {
    top: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    left: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    right: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
  };

  function cell(text, width, color, align, borderOverride) {
    return new TableCell({
      width: { size: width, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      borders: borderOverride ? { ...cellBorder, ...borderOverride } : cellBorder,
      children: [
        new Paragraph({
          alignment: align,
          children: [new TextRun({ font: FONT, text, size: 16, color })],
        }),
      ],
    });
  }

  // item: [name, close, chg, pct, up] — up: true=상승(빨강)/false=하락(파랑)/null=휴장·개장전 등 비영업(회색)
  function row2(l, r) {
    const lColor = l[4] === null ? CAPTION : l[4] ? UP : DOWN;
    const rColor = r[4] === null ? CAPTION : r[4] ? UP : DOWN;
    return new TableRow({
      children: [
        cell(l[0], NAME_W, TITLE_BLACK, AlignmentType.CENTER),
        cell(l[1], CLOSE_W, lColor, AlignmentType.CENTER),
        cell(l[2], CHG_W, lColor, AlignmentType.CENTER),
        cell(l[3], PCT_W, lColor, AlignmentType.CENTER, { right: DIVIDER }),
        cell(r[0], NAME_W, TITLE_BLACK, AlignmentType.CENTER, { left: DIVIDER }),
        cell(r[1], CLOSE_W, rColor, AlignmentType.CENTER),
        cell(r[2], CHG_W, rColor, AlignmentType.CENTER),
        cell(r[3], PCT_W, rColor, AlignmentType.CENTER),
      ],
    });
  }

  const left = [
    ["KOSPI", "6,472.9pt", "▼397.0", "-5.78%", false],
    ["KOSPI200", "1,014.2pt", "▼67.9", "-6.27%", false],
    ["KOSDAQ", "829.5pt", "▼4.7", "-0.56%", false],
    ["원/달러 환율", "1,409.0원", "▼4.5", "-0.32%", false],
    ["국고채 10년물", "4.303%", "-", "0.00%", null],
  ];
  const right = [
    ["일본 NIKKEI225", "65,424.0pt", "▼2,036.7", "-3.02%", false],
    ["중국 상해종합", "3,990.3pt", "▲7.7", "+0.19%", true],
    ["홍콩 항셍", "25,471.2pt", "▲17.9", "+0.07%", true],
    ["WTI 원유(배럴)", "84.9달러", "▲0.44", "+0.52%", true],
    ["국제 금($/온스)", "4,334.5달러", "▼82.20", "-1.86%", false],
  ];

  return new Table({
    width: { size: INDEX_TABLE_WIDTH, type: WidthType.DXA },
    columnWidths: COLW,
    rows: [
      new TableRow({ children: header }),
      ...left.map((l, i) => row2(l, right[i])),
    ],
  });
}

function makeSectorTable() {
  const RANK_W = 700, NAME_W = 3000, PCT_W = 1400, NAME2_W = 3000, PCT2_W = 1600;
  const HEADER_ALIGN = [
    AlignmentType.CENTER,
    AlignmentType.CENTER,
    AlignmentType.CENTER,
    AlignmentType.CENTER,
    AlignmentType.CENTER,
  ];
  const DIVIDER = { style: BorderStyle.DOUBLE, size: 6, color: BORDER };

  const header = ["순위", "상승 상위 업종", "등락률", "하락 하위 업종", "등락률"].map(
    (t, i) =>
      new TableCell({
        width: { size: [RANK_W, NAME_W, PCT_W, NAME2_W, PCT2_W][i], type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: NAVY },
        verticalAlign: VerticalAlign.CENTER,
        borders: i === 2 ? { right: DIVIDER } : i === 3 ? { left: DIVIDER } : undefined,
        children: [
          new Paragraph({
            alignment: HEADER_ALIGN[i],
            children: [new TextRun({ font: FONT, text: t, bold: true, color: "FFFFFF", size: 16 })],
          }),
        ],
      })
  );

  const gainers = [
    ["인터넷과카탈로그소매", "+3.05%"],
    ["생물공학", "+0.95%"],
    ["독립전력생산및에너지거래", "0.00%"],
    ["기타금융", "-0.47%"],
  ];
  const losers = [
    ["반도체와반도체장비", "-7.73%"],
    ["생명보험", "-7.38%"],
    ["복합기업", "-6.25%"],
    ["전기장비", "-5.86%"],
  ];

  const cellBorder = {
    top: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    left: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    right: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
  };

  const dataRows = gainers.map((g, i) => {
    const l = losers[i];
    return new TableRow({
      children: [
        new TableCell({
          width: { size: RANK_W, type: WidthType.DXA },
          borders: cellBorder,
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ font: FONT, text: String(i + 1), size: 16, color: BODY })] })],
        }),
        new TableCell({
          width: { size: NAME_W, type: WidthType.DXA },
          borders: cellBorder,
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ font: FONT, text: g[0], size: 16, color: BODY })] })],
        }),
        new TableCell({
          width: { size: PCT_W, type: WidthType.DXA },
          borders: { ...cellBorder, right: DIVIDER },
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ font: FONT, text: g[1], size: 16, bold: true, color: UP })] })],
        }),
        new TableCell({
          width: { size: NAME2_W, type: WidthType.DXA },
          borders: { ...cellBorder, left: DIVIDER },
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ font: FONT, text: l[0], size: 16, color: BODY })] })],
        }),
        new TableCell({
          width: { size: PCT2_W, type: WidthType.DXA },
          borders: cellBorder,
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ font: FONT, text: l[1], size: 16, bold: true, color: DOWN })] })],
        }),
      ],
    });
  });

  return new Table({
    width: { size: RANK_W + NAME_W + PCT_W + NAME2_W + PCT2_W, type: WidthType.DXA },
    columnWidths: [RANK_W, NAME_W, PCT_W, NAME2_W, PCT2_W],
    rows: [new TableRow({ children: header }), ...dataRows],
  });
}

// 1번 지수 표와 동일한 좌우 2단 구조: 왼쪽=외국인 순매수 상위, 오른쪽=기관 순매수 상위
// item: [종목, 종가, 등락률, 순매수(억원 표기 문자열)]
function makeFlowTableSideBySide(foreignItems, instItems) {
  const NAME_W = 2250, CLOSE_W = 1400, PCT_W = 1200;
  const COLW = [NAME_W, CLOSE_W, PCT_W, NAME_W, CLOSE_W, PCT_W];

  const DIVIDER = { style: BorderStyle.DOUBLE, size: 6, color: BORDER };

  const groupLabelRow = new TableRow({
    children: [
      new TableCell({
        width: { size: NAME_W + CLOSE_W + PCT_W, type: WidthType.DXA },
        columnSpan: 3,
        shading: { type: ShadingType.CLEAR, fill: "EDEEF2" },
        verticalAlign: VerticalAlign.CENTER,
        borders: { right: DIVIDER },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ font: FONT, text: "외국인 순매수 상위", bold: true, color: NAVY, size: 16 })],
          }),
        ],
      }),
      new TableCell({
        width: { size: NAME_W + CLOSE_W + PCT_W, type: WidthType.DXA },
        columnSpan: 3,
        shading: { type: ShadingType.CLEAR, fill: "EDEEF2" },
        verticalAlign: VerticalAlign.CENTER,
        borders: { left: DIVIDER },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ font: FONT, text: "기관 순매수 상위", bold: true, color: NAVY, size: 16 })],
          }),
        ],
      }),
    ],
  });

  const header = ["종목", "종가", "등락률", "종목", "종가", "등락률"].map(
    (t, i) =>
      new TableCell({
        width: { size: COLW[i], type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: NAVY },
        verticalAlign: VerticalAlign.CENTER,
        borders: i === 2 ? { right: DIVIDER } : i === 3 ? { left: DIVIDER } : undefined,
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ font: FONT, text: t, bold: true, color: "FFFFFF", size: 16 })],
          }),
        ],
      })
  );

  const cellBorder = {
    top: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    left: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    right: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
  };

  function cell(text, width, color, align, borderOverride) {
    return new TableCell({
      width: { size: width, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      borders: borderOverride ? { ...cellBorder, ...borderOverride } : cellBorder,
      children: [
        new Paragraph({
          alignment: align,
          children: [new TextRun({ font: FONT, text, size: 16, color })],
        }),
      ],
    });
  }

  function pctColor(pct) {
    return pct.startsWith("+") ? UP : pct.startsWith("-") ? DOWN : CAPTION;
  }

  function row2(l, r) {
    return new TableRow({
      children: [
        cell(l[0], NAME_W, TITLE_BLACK, AlignmentType.LEFT),
        cell(l[1], CLOSE_W, BODY, AlignmentType.RIGHT),
        cell(l[2], PCT_W, pctColor(l[2]), AlignmentType.CENTER, { right: DIVIDER }),
        cell(r[0], NAME_W, TITLE_BLACK, AlignmentType.LEFT, { left: DIVIDER }),
        cell(r[1], CLOSE_W, BODY, AlignmentType.RIGHT),
        cell(r[2], PCT_W, pctColor(r[2]), AlignmentType.CENTER),
      ],
    });
  }

  return new Table({
    width: { size: INDEX_TABLE_WIDTH, type: WidthType.DXA },
    columnWidths: COLW,
    rows: [
      groupLabelRow,
      new TableRow({ children: header }),
      ...foreignItems.map((l, i) => row2(l, instItems[i])),
    ],
  });
}

// 4. 특징주 동향 — 당번이 직접 채워 넣도록 전부 공란인 표. 열: 종목/종가/등락률/비고
function makeBlankFeatureTable(numRows = 5) {
  const COL_W = [2200, 1800, 1400, 4300]; // 종목/종가/등락률/비고, sums to 9700
  const cellBorder = {
    top: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    left: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    right: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
  };
  const header = new TableRow({
    children: ["종목", "종가", "등락률", "비고"].map(
      (t, i) =>
        new TableCell({
          width: { size: COL_W[i], type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, fill: NAVY },
          verticalAlign: VerticalAlign.CENTER,
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ font: FONT, text: t, bold: true, size: 16, color: "FFFFFF" })],
            }),
          ],
        })
    ),
  });
  const blankRow = new TableRow({
    children: COL_W.map(
      (w) =>
        new TableCell({
          width: { size: w, type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          borders: cellBorder,
          children: [new Paragraph({ children: [new TextRun({ font: FONT, text: "", size: 16, color: BODY })] })],
        })
    ),
  });
  return new Table({
    width: { size: 9700, type: WidthType.DXA },
    columnWidths: COL_W,
    rows: [header, ...Array.from({ length: numRows }, () => blankRow)],
  });
}

// 4. 특징주 동향 — 종목/종가/등락률은 미리 채워 넣고, 비고 열만 당번이 직접 입력하도록 비워둔 표.
// items: [[종목, 종가, 등락률], ...] — 등락률 부호(+/-)로 색상 자동 판정
function makeFeatureTablePrefilled(items, numRows = 5) {
  const COL_W = [2200, 1800, 1400, 4300]; // 종목/종가/등락률/비고, sums to 9700
  const cellBorder = {
    top: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    left: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
    right: { style: BorderStyle.SINGLE, size: 2, color: BORDER },
  };
  const header = new TableRow({
    children: ["종목", "종가", "등락률", "비고"].map(
      (t, i) =>
        new TableCell({
          width: { size: COL_W[i], type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, fill: NAVY },
          verticalAlign: VerticalAlign.CENTER,
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ font: FONT, text: t, bold: true, size: 16, color: "FFFFFF" })],
            }),
          ],
        })
    ),
  });

  function filledCell(text, width, align, color) {
    return new TableCell({
      width: { size: width, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      borders: cellBorder,
      children: [
        new Paragraph({
          alignment: align,
          children: [new TextRun({ font: FONT, text, size: 16, color: color || BODY })],
        }),
      ],
    });
  }

  function blankCell(width) {
    return new TableCell({
      width: { size: width, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      borders: cellBorder,
      children: [new Paragraph({ children: [new TextRun({ font: FONT, text: "", size: 16, color: BODY })] })],
    });
  }

  // 4번째 값(비고)은 선택 사항 — 사용자가 종목을 직접 지정한 경우처럼 당번이 채워야 하면 생략(공란),
  // 뉴스 근거로 자동 선정한 기본 케이스면 비고 문구를 넣어서 채운다 (작성규칙.md 3번 섹션 참고)
  const dataRows = items.map(([name, close, pct, note]) => {
    const pctColor = pct.startsWith("+") ? UP : pct.startsWith("-") ? DOWN : CAPTION;
    return new TableRow({
      children: [
        filledCell(name, COL_W[0], AlignmentType.LEFT, TITLE_BLACK),
        filledCell(close, COL_W[1], AlignmentType.RIGHT),
        filledCell(pct, COL_W[2], AlignmentType.CENTER, pctColor),
        note ? filledCell(note, COL_W[3], AlignmentType.LEFT) : blankCell(COL_W[3]),
      ],
    });
  });

  const blankRow = new TableRow({ children: COL_W.map((w) => blankCell(w)) });
  const extraRows = Math.max(0, numRows - items.length);

  return new Table({
    width: { size: 9700, type: WidthType.DXA },
    columnWidths: COL_W,
    rows: [header, ...dataRows, ...Array.from({ length: extraRows }, () => blankRow)],
  });
}

const logoBuf = fs.readFileSync("hanwha-logo.png");

const FONT = "나눔고딕";

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: FONT } },
      heading1: { run: { font: FONT } },
      heading2: { run: { font: FONT } },
    },
  },
  numbering: {
    config: [
      {
        reference: "briefing-bullets",
        levels: [
          {
            level: 0,
            format: "bullet",
            text: "•",
            color: ORANGE,
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 340, hanging: 200 } } },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 11906, height: 16838 }, // A4
          margin: {
            top: PAGE_MARGIN_V,
            bottom: PAGE_MARGIN_BOTTOM,
            left: PAGE_MARGIN,
            right: PAGE_MARGIN,
            footer: FOOTER_DISTANCE,
          },
        },
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              border: { top: { style: BorderStyle.SINGLE, size: 4, color: BORDER, space: 4 } },
              spacing: { before: 0, after: 30 },
              children: [
                new TextRun({ font: FONT,
                  text: "[Compliance Notice]",
                  size: 15,
                  bold: true,
                  color: CAPTION,
                }),
              ],
            }),
            new Paragraph({
              spacing: { line: 210, lineRule: "auto" },
              children: [
                new TextRun({ font: FONT,
                  text: "이 자료는 투자자의 증권투자를 돕기 위해 당사 직원에 한하여 배포되는 자료로서 저작권이 당사에 있으며 불법 복제 및 배포를 금합니다. 이 자료에 수록된 내용은 당사가 신뢰할 만한 자료나 정보 출처로부터 얻은 것이지만, 당사는 그 정확성이나 완전성을 보장할 수 없습니다. 따라서 이 자료는 어떠한 경우에도 고객의 증권투자 결과와 관련된 법적 책임 소재에 대한 증빙으로 사용될 수 없습니다.",
                  size: 15,
                  italics: true,
                  color: CAPTION,
                }),
              ],
            }),
          ],
        }),
      },
      children: [
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { after: 60 },
          children: [
            new ImageRun({
              type: "png",
              data: logoBuf,
              transformation: { width: 104, height: 33 },
            }),
          ],
        }),
        new Paragraph({
          tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_WIDTH }],
          spacing: { after: 30 },
          children: [
            new TextRun({ font: FONT, text: "국내 증시 시황 브리핑", bold: true, size: 32, color: TITLE_BLACK }),
            new TextRun({ font: FONT, text: "\tWM지원팀", size: 22, color: CAPTION }),
          ],
        }),
        new Paragraph({
          spacing: { after: 100 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 16, color: ORANGE, space: 4 } },
          children: [
            new TextRun({ font: FONT,
              text: "2026년 8월 19일(수) · 09:30 KST 기준 — 장중 실시간 업데이트",
              size: 19,
              color: CAPTION,
            }),
          ],
        }),

        sectionHeading("1. 지수 동향 (금일 장중 실시간)"),
        makeIndexTable(),
        new Paragraph({
          spacing: { before: 20, after: 20, line: 80, lineRule: "exact" },
          children: [new TextRun({ font: FONT, text: "", size: 2 })],
        }),
        bullet(""),
        bullet(""),
        bullet(""),
        subLabel("[주체별 수급 동향]"),
        bulletRuns([
          new TextRun({ font: FONT, text: "KOSPI: ", bold: true, size: 16, color: BODY }),
          new TextRun({ font: FONT, text: "외국인 ", size: 16, color: BODY }),
          upDown("-12,011억원"),
          new TextRun({ font: FONT, text: ", 기관 ", size: 16, color: BODY }),
          upDown("-3,605억원"),
          new TextRun({ font: FONT, text: ", 개인 ", size: 16, color: BODY }),
          upDown("+15,212억원"),
        ]),
        bulletRuns([
          new TextRun({ font: FONT, text: "KOSDAQ: ", bold: true, size: 16, color: BODY }),
          new TextRun({ font: FONT, text: "외국인 ", size: 16, color: BODY }),
          upDown("+960억원"),
          new TextRun({ font: FONT, text: ", 기관 ", size: 16, color: BODY }),
          upDown("-538억원"),
          new TextRun({ font: FONT, text: ", 개인 ", size: 16, color: BODY }),
          upDown("-401억원"),
        ]),
        subLabel("[주요뉴스]"),
        bullet("삼성전자·SK하이닉스 8%대 하락…美 국채금리 쇼크 (아이뉴스24)"),
        bullet("코스피, 미국 반도체주 찬바람에 6%대 하락...매도 사이드카 발동 (조선일보)"),
        bullet("20년 만의 금리 충격…엔비디아는 50% 저평가? (이데일리)"),
        bullet("'칠천피' 겨우 회복했다가 와르르…\"계좌 또 털렸다\" 날벼락 (한국경제)"),
        bullet("코스닥 급반등에 차익실현 나선 외국인들...상승세 이어질까? (조선일보)"),

        sectionHeading("2. 섹터/업종 동향 (WICS 기준, 금일 장중)"),
        makeSectorTable(),

        sectionHeading("3. 외국인·기관 순매수 상위 종목"),
        makeFlowTableSideBySide(
          [
            ["SK하이닉스", "1,519,000원", "-8.60%"],
            ["삼성전자", "249,750원", "-6.98%"],
            ["SK스퀘어", "1,008,000원", "-11.19%"],
            ["LS ELECTRIC", "197,300원", "-5.60%"],
            ["효성중공업", "2,843,000원", "-4.73%"],
          ],
          [
            ["KODEX SK하이닉스레버리지", "8,260원", "-16.65%"],
            ["KODEX 코스닥150레버리지", "7,095원", "-0.84%"],
            ["HMM", "21,900원", "-3.31%"],
            ["KODEX 200타겟위클리커버드콜", "19,230원", "-6.03%"],
            ["SK텔레콤", "93,900원", "-5.91%"],
          ]
        ),

        sectionHeading("4. 특징주 동향"),
        makeFeatureTablePrefilled(
          [
            ["삼성공조", "15,130원", "+0.13%"],
            ["실리콘투", "46,650원", "+4.83%"],
            ["한화에어로스페이스", "1,173,000원", "+2.36%"],
            ["로보티즈", "289,500원", "+3.76%"],
          ],
          5
        ),
      ],
    },
  ],
});

// 파일명 규칙: YYMMDD_시황브리핑_오전.docx (09:30 발간) / YYMMDD_시황브리핑_오후.docx (13:30 발간)
// KST 기준 정오(12시) 이전이면 오전, 이후면 오후로 판단
function kstOutputFilename() {
  const now = new Date();
  const kst = new Date(now.getTime() + 9 * 60 * 60 * 1000); // UTC -> KST
  const yy = String(kst.getUTCFullYear()).slice(2);
  const mm = String(kst.getUTCMonth() + 1).padStart(2, "0");
  const dd = String(kst.getUTCDate()).padStart(2, "0");
  const ampm = kst.getUTCHours() < 12 ? "오전" : "오후";
  return `${yy}${mm}${dd}_시황브리핑_${ampm}.docx`;
}

Packer.toBuffer(doc).then((buf) => {
  const outFile = kstOutputFilename();
  fs.writeFileSync(outFile, buf);
  console.log("done: " + outFile);
});
