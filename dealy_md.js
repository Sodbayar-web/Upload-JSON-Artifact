const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageNumber, PageBreak, VerticalAlign, Header, Footer,
  TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

const BRAND_BLUE = "1A56DB";
const BRAND_DARK = "0F172A";
const BRAND_LIGHT = "EFF6FF";
const BRAND_ACCENT = "3B82F6";
const GRAY_BG = "F8FAFC";
const GRAY_TEXT = "64748B";
const SUCCESS = "059669";
const WARNING = "D97706";
const DANGER = "DC2626";

const border = { style: BorderStyle.SINGLE, size: 1, color: "DBEAFE" };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 480, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: BRAND_BLUE, space: 4 } },
    children: [new TextRun({ text, bold: true, size: 40, color: BRAND_DARK, font: "Arial" })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 360, after: 160 },
    children: [new TextRun({ text, bold: true, size: 30, color: BRAND_BLUE, font: "Arial" })]
  });
}

function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 280, after: 120 },
    children: [new TextRun({ text, bold: true, size: 26, color: BRAND_DARK, font: "Arial" })]
  });
}

function para(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 80, after: 100 },
    children: [new TextRun({
      text,
      size: opts.size || 22,
      color: opts.color || BRAND_DARK,
      bold: opts.bold || false,
      italics: opts.italic || false,
      font: "Arial"
    })]
  });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { before: 60, after: 60 },
    children: [new TextRun({ text, size: 21, color: BRAND_DARK, font: "Arial" })]
  });
}

function badge(label, color) {
  return new Table({
    width: { size: 1800, type: WidthType.DXA },
    rows: [new TableRow({
      children: [new TableCell({
        borders: noBorders,
        shading: { fill: color, type: ShadingType.CLEAR },
        margins: { top: 40, bottom: 40, left: 120, right: 120 },
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: label, bold: true, size: 18, color: "FFFFFF", font: "Arial" })]
        })]
      })]
    })]
  });
}

function featureRow(icon, name, desc, status) {
  const statusColor = status === "Суурь" ? SUCCESS : status === "Тэргүүлэх" ? BRAND_BLUE : WARNING;
  return new TableRow({
    children: [
      new TableCell({
        borders, width: { size: 600, type: WidthType.DXA },
        shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: icon, size: 24, font: "Arial" })] })]
      }),
      new TableCell({
        borders, width: { size: 3000, type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: name, bold: true, size: 22, color: BRAND_DARK, font: "Arial" })] })]
      }),
      new TableCell({
        borders, width: { size: 4200, type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: desc, size: 20, color: GRAY_TEXT, font: "Arial" })] })]
      }),
      new TableCell({
        borders, width: { size: 1560, type: WidthType.DXA },
        shading: { fill: statusColor + "22", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: status, bold: true, size: 18, color: statusColor, font: "Arial" })] })]
      }),
    ]
  });
}

function sectionBox(title, items, color = BRAND_LIGHT) {
  const rows = items.map(item => new TableRow({
    children: [new TableCell({
      borders: noBorders,
      width: { size: 9360, type: WidthType.DXA },
      margins: { top: 40, bottom: 40, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: "  •  " + item, size: 20, color: BRAND_DARK, font: "Arial" })] })]
    })]
  }));
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    rows: [
      new TableRow({
        children: [new TableCell({
          borders: noBorders,
          shading: { fill: BRAND_BLUE, type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 200, right: 200 },
          children: [new Paragraph({ children: [new TextRun({ text: title, bold: true, size: 24, color: "FFFFFF", font: "Arial" })] })]
        })]
      }),
      ...rows.map(r => {
        r.children[0].options.shading = { fill: color, type: ShadingType.CLEAR };
        return r;
      })
    ]
  });
}

function navItem(icon, name, desc) {
  return new TableRow({
    children: [
      new TableCell({
        borders, width: { size: 500, type: WidthType.DXA },
        shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: icon, size: 22, font: "Arial" })] })]
      }),
      new TableCell({
        borders, width: { size: 2200, type: WidthType.DXA },
        margins: { top: 60, bottom: 60, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: name, bold: true, size: 21, color: BRAND_DARK, font: "Arial" })] })]
      }),
      new TableCell({
        borders, width: { size: 6660, type: WidthType.DXA },
        margins: { top: 60, bottom: 60, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: desc, size: 20, color: GRAY_TEXT, font: "Arial" })] })]
      }),
    ]
  });
}

function divider() {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: "DBEAFE", space: 1 } },
    children: []
  });
}

function space(before = 200) {
  return new Paragraph({ spacing: { before, after: 0 }, children: [] });
}

function coverPage() {
  return [
    space(1440),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 160 },
      children: [new TextRun({ text: "DEALY", bold: true, size: 96, color: BRAND_BLUE, font: "Arial" })]
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 200 },
      children: [new TextRun({ text: "AI-д суурилсан ERP & Нийгмийн Худалдааны Систем", size: 36, color: BRAND_DARK, bold: true, font: "Arial" })]
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 600 },
      children: [new TextRun({ text: "Бүрэн Дизайн Тодорхойлолт (MD) — v2.0", size: 26, color: GRAY_TEXT, font: "Arial" })]
    }),
    new Table({
      alignment: AlignmentType.CENTER,
      width: { size: 6000, type: WidthType.DXA },
      rows: [
        new TableRow({ children: [
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Зорилтот хэрэглэгч", bold: true, size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Монголын жижиг, дунд бизнес", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
        ]}),
        new TableRow({ children: [
          new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Платформ", bold: true, size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Instagram · Facebook · Веб", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
        ]}),
        new TableRow({ children: [
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Хувилбар", bold: true, size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Reborn 2.0 — 2025", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
        ]}),
      ]
    }),
    space(400),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: "Бизнес автоматжуулалт · AI шинжилгээ · Нийгмийн худалдаа", size: 22, color: GRAY_TEXT, italic: true, font: "Arial" })]
    }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
          { level: 1, format: LevelFormat.BULLET, text: "\u25E6", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 1080, hanging: 360 } } } },
        ]
      }
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 40, bold: true, font: "Arial", color: BRAND_DARK },
        paragraph: { spacing: { before: 480, after: 200 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, font: "Arial", color: BRAND_BLUE },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: BRAND_DARK },
        paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Table({
            width: { size: 9360, type: WidthType.DXA },
            rows: [new TableRow({ children: [
              new TableCell({ borders: noBorders, width: { size: 4000, type: WidthType.DXA }, margins: { top: 60, bottom: 60 },
                children: [new Paragraph({ children: [new TextRun({ text: "DEALY — Бүрэн MD v2.0", bold: true, size: 18, color: BRAND_BLUE, font: "Arial" })] })] }),
              new TableCell({ borders: noBorders, width: { size: 5360, type: WidthType.DXA }, margins: { top: 60, bottom: 60 },
                children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "AI-д суурилсан ERP & Нийгмийн Худалдаа", size: 18, color: GRAY_TEXT, font: "Arial" })] })] }),
            ]})]
          }),
          new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: BRAND_BLUE, space: 1 } }, children: [] })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 2, color: "DBEAFE", space: 2 } }, children: [] }),
          new Table({
            width: { size: 9360, type: WidthType.DXA },
            rows: [new TableRow({ children: [
              new TableCell({ borders: noBorders, width: { size: 6000, type: WidthType.DXA }, margins: { top: 60, bottom: 0 },
                children: [new Paragraph({ children: [new TextRun({ text: "© 2025 Dealy — Нууц. Бизнесийн дотоод баримт.", size: 16, color: GRAY_TEXT, font: "Arial" })] })] }),
              new TableCell({ borders: noBorders, width: { size: 3360, type: WidthType.DXA }, margins: { top: 60, bottom: 0 },
                children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [
                  new TextRun({ text: "Хуудас ", size: 16, color: GRAY_TEXT, font: "Arial" }),
                  new PageNumber(),
                ]})]
              }),
            ]})]
          }),
        ]
      })
    },
    children: [
      // ─── COVER ───
      ...coverPage(),

      // ═══════════════════════════════════════════════
      // 1. ТАНИЛЦУУЛГА
      // ═══════════════════════════════════════════════
      h1("1. Бүтээгдэхүүний Танилцуулга"),
      para("Dealy нь Монголын жижиг, дунд бизнесүүдэд зориулсан AI-д суурилсан ERP (Enterprise Resource Planning) платформ юм. Instagram, Facebook зэрэг нийгмийн сүлжээгээр худалдаа хийдэг бизнесүүдийн захиалга, бараа, харилцагч, санхүүгийн бүхий л үйл ажиллагааг нэг дор удирддаг, автоматжуулдаг систем."),
      space(60),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 2340, 2340],
        rows: [new TableRow({ children: [
          new TableCell({ borders, shading: { fill: BRAND_BLUE, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, verticalAlign: VerticalAlign.CENTER,
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "AI Автомат", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Захиалга, чат автомат", size: 18, color: "DBEAFE", font: "Arial" })] }),
            ] }),
          new TableCell({ borders, shading: { fill: SUCCESS, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, verticalAlign: VerticalAlign.CENTER,
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Нэгдсэн ERP", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Бараа, захиалга, тайлан", size: 18, color: "D1FAE5", font: "Arial" })] }),
            ] }),
          new TableCell({ borders, shading: { fill: WARNING, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, verticalAlign: VerticalAlign.CENTER,
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "RFM Аналитик", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Харилцагч сегментчилэл", size: 18, color: "FEF3C7", font: "Arial" })] }),
            ] }),
          new TableCell({ borders, shading: { fill: "7C3AED", type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, verticalAlign: VerticalAlign.CENTER,
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Content Studio", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Reel, Poster үүсгэгч", size: 18, color: "EDE9FE", font: "Arial" })] }),
            ] }),
        ]})]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 2. НАВИГАЦИ
      // ═══════════════════════════════════════════════
      h1("2. Навигацийн Бүтэц"),
      h2("2.1 Дээд Навигаци (Top Navigation)"),
      para("Хэрэглэгч системд нэвтэрч орсны дараа хамгийн дээд талд харагдах навигацийн мөр."),
      space(100),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 2200, 6660],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Icon", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Нэр", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Функц / Тайлбар", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          navItem("🔔", "Анхааруулга (Warning)", "Системийн мэдэгдэл, ордерийн шинэчлэл, бараа дуусах анхааруулга, AI зөвлөмж, чухал мэдээлэл харуулна"),
          navItem("⚙️", "Виджет тохиргоо", "Dashboard дээрх виджетүүдийг нэмэх, арилгах, байрлуулах тохиргоо"),
          navItem("📅", "Календар", "Захиалгын хуваарь, хүргэлтийн огноо, маркетингийн кампанит ажил, менежментийн цаг хуваарь"),
          navItem("🔔", "Мэдэгдэл (Notification)", "Бүх төрлийн системийн мэдэгдэл, тус бүрийн үйлдлийн дараах хариу мэдэгдэл"),
          navItem("🗺️", "Түвшний замын зураг", "Хэрэглэгчийн дэвшилтийн систем — Dealy-д хэдий зэрэг ашигласаны дагуу түвшин ахих, тэтгэмж олгох"),
          navItem("⚙️", "Тохиргоо", "Системийн ерөнхий тохиргоо, интеграц, API нэвтрэлт, хэл, мэдэгдлийн тохиргоо"),
          navItem("👤", "Профайл", "Хэрэглэгчийн мэдээлэл, бизнесийн профайл, subscription план, ажлын байр нэмэх"),
          navItem("🤖", "AI Чатбот", "Системийн бүх хэсэгт ажилладаг AI туслах — асуулт хариулт, тайлан тайлбар, ухаалаг зөвлөгөө өгнө"),
        ]
      }),
      space(200),
      h2("2.2 Хажуу Навигаци (Side Navigation)"),
      para("Зүүн гар талд байрлах үндсэн цэсний бүтэц — Folder theme загвартай харагдана."),
      space(100),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 2200, 6660],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "#", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Цэс", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Агуулга", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          navItem("📊", "Dashboard", "Ерөнхий бизнесийн тойм — орлого, захиалга, бараа, зардал, AI мэдээ, нийгмийн медиа"),
          navItem("📦", "Бараа бүтээгдэхүүн", "Бараа нэмэх, засах, устгах, хайх, статус харах, bestseller шошго"),
          navItem("📋", "Нийт нөөц & үнэлгээ", "Агуулахын нийт нөөц, үнэлгээний тойм, дуусч буй бараа анхааруулга"),
          navItem("🛒", "Захиалга", "Шинэ захиалга, боловсруулалт, хүргэлт, QPay интеграц, POS систем"),
          navItem("📤", "Байршуулах", "Бараа, зураг, файл байршуулах, Instagram/Facebook-д шууд нийтлэх"),
          navItem("📈", "Тайлан", "Борлуулалтын динамик, бизнесийн эрүүл мэнд, AI таамаглал, ашгийн маргин"),
          navItem("👥", "RFM Аналитик", "Харилцагч сегментчилэл — Champions, Loyal, At-Risk болон бусад 10 бүлэг"),
          navItem("🔗", "Бүтээгдэхүүний Хамаарал", "Цуг захиалдаг бараануудын харилцааны зураглал, bundle зөвлөмж"),
          navItem("📱", "Meta Зар", "Facebook & Instagram зарын гүйцэтгэл, хамрах хүрээ, CTR, ROAS аналитик"),
          navItem("🏢", "Бизнесийн тохиргоо", "Дэлгүүр мэдээлэл, хүргэлтийн нөхцөл, төлбөрийн арга, ажилтны эрх"),
          navItem("🧮", "Тооцоолуур", "Орлогын хүлээлтийн тооцоолол, ашгийн тооцоолол, гаднаас ирсэн захиалгын тусгай тооцоолуур"),
          navItem("🎬", "Reel Maker", "Вирал контент санал болгох, авто Reel үүсгэх, Meta-д шууд нийтлэх"),
          navItem("🖼️", "Poster Maker", "Маркетингийн зураг, зар, баннер үүсгэгч — брендийн загвар суурилсан"),
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 3. DASHBOARD
      // ═══════════════════════════════════════════════
      h1("3. Дашборд (Dashboard)"),
      para("Дашборд нь бизнесийн бүх чухал мэдээллийг нэг дор харуулдаг ерөнхий хяналтын самбар. Folder theme загвартай, виджет суурилсан, өөрчлөх боломжтой бүтэцтэй."),
      space(120),

      h2("3.1 Гол Метрик Виджетүүд"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 3000, 4200, 1660],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "⭐", size: 18, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Виджет", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Дэлгэрэнгүй", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Хэмжээ", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          featureRow("💰", "Нийт Орлого", "Өдөр, 7 хоног, сар, жилийн орлогын харьцуулалт — trend чиглэлтэй харагдана", "Том виджет"),
          featureRow("📦", "Нийт Захиалга", "Өнөөдрийн, хүлээгдэж буй, дуусгасан захиалгын тоо", "Жижиг"),
          featureRow("🛍️", "Нийт Бараа", "Идэвхтэй бараануудын тоо, нөөцийн байдал", "Жижиг"),
          featureRow("💸", "Нийт Зардал", "Тухайн хугацааны нийт зардал, өмнөхтэй харьцуулалт", "Жижиг"),
          featureRow("📰", "AI Мэдээ", "Салбарын сүүлийн мэдээ, AI зөвлөмж — гулсдаг, урсдаг хэлбэртэй", "Дунд"),
          featureRow("📱", "Нийгмийн Медиа Аналитик", "Meta Ads-ийн гол үзүүлэлт — Reach, Impression, CTR, зарлагдсан төгрөг", "Дунд"),
          featureRow("📊", "Борлуулалтын Динамик", "IG, FB, Веб, Дэлгүүр — суваг тус бүрийн борлуулалтын хувь, тоо", "Том"),
          featureRow("📉", "Зардал / Ашгийн График", "Цагийн хэлбэртэй харьцуулсан зардал ба ашгийн үзүүлэлт", "Том"),
          featureRow("🛒", "Сүүлийн Захиалгууд", "Хамгийн сүүлийн 10–15 захиалгын жагсаалт — статустай", "Дунд"),
          featureRow("🤖", "AI Зөвлөгөө", "Dealy-ийн AI-аас өнөөдрийн бизнест тохирсон зөвлөгөө, анхааруулга", "Жижиг"),
        ]
      }),
      space(200),

      h2("3.2 Нийгмийн Медиа Аналитик (Дэлгэрэнгүй)"),
      bullet("Facebook органик хамрах хүрээ, IG органик хамрах хүрээ"),
      bullet("Зар харсан хүний тоо (Reach) & Impression харьцуулалт"),
      bullet("CTR (Click-Through Rate) — зарны үр ашиг"),
      bullet("Story, Post, Reel тус бүрийн гүйцэтгэл"),
      bullet("Followers өсөлт — сар хоногийн динамик"),
      bullet("Engagement rate — like, comment, share нийлбэр"),
      space(160),
      h2("3.3 Дашборд UX Шаардлага"),
      bullet("Хэрэглэгч виджетүүдийг чирж зөөх (drag & drop) боломжтой байна"),
      bullet("Folder theme: таб бүр хавтас мэт харагдах ерөнхий дизайн"),
      bullet("Responsive: desktop болон tablet дэлгэцэд зохицох"),
      bullet("Real-time шинэчлэл — захиалга, нөөц шинэчлэгдэхэд автоматаар харуулна"),
      bullet("Бүх виджет дотор дарахад тухайн хэсэгрүү шилждэг (drill-down)"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 4. БАРАА БҮТЭЭГДЭХҮҮН
      // ═══════════════════════════════════════════════
      h1("4. Бараа Бүтээгдэхүүн (Products)"),
      para("Бараа бүтээгдэхүүний хуудас нь дэлгүүрийн нийт барааг удирдах гол модуль. Folder theme загвартай, баганан болон хүснэгтэн хэлбэр солих боломжтой."),
      space(120),

      h2("4.1 Ерөнхий Тоо Баримт"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 2340, 2340],
        rows: [new TableRow({ children: [
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "📦 Нийт Бараа", bold: true, size: 22, color: BRAND_BLUE, font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Том тоогоор харагдана", size: 18, color: GRAY_TEXT, font: "Arial" })] }),
            ] }),
          new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "✅ Нөөцтэй", bold: true, size: 22, color: SUCCESS, font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "In Stock тоо", size: 18, color: GRAY_TEXT, font: "Arial" })] }),
            ] }),
          new TableCell({ borders, shading: { fill: "FEF2F2", type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "❌ Дуусчээ", bold: true, size: 22, color: DANGER, font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Out of Stock тоо", size: 18, color: GRAY_TEXT, font: "Arial" })] }),
            ] }),
          new TableCell({ borders, shading: { fill: "FFFBEB", type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "⚠️ Цөөн", bold: true, size: 22, color: WARNING, font: "Arial" })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Low Stock — 5-аас доош", size: 18, color: GRAY_TEXT, font: "Arial" })] }),
            ] }),
        ]})]
      }),
      space(160),
      h2("4.2 Бараа Жагсаалт"),
      para("Жагсаалтын хэлбэр — Folder theme & Card хэлбэр хоёулан дэмжигдэнэ."),
      space(100),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1800, 1800, 1800, 1800, 2160],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Талбар", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Утга", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Шошго", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Статус", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Үйлдэл", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Нэр & Зураг", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "₮ Үнэ, нөөц тоо", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "🏆 Bestseller", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Active / Inactive", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "👁 Нуух | ✏️ Засах | 🗑 Устгах", size: 20, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(160),
      h2("4.3 Нэмэлт Боломжууд"),
      bullet("Шүүлт: категори, үнэ, статус, bestseller, бараа нэрээр хайх"),
      bullet("POS машинтай адил хялбар захиалга оруулах боломж"),
      bullet("QPay & Монгол банкны төлбөрийн системтэй холболт"),
      bullet("Сонгосон бараануудыг CSV/Excel-д экспортлох"),
      bullet("Бараа давхардуулах (duplicate) болон багц засах (bulk edit)"),
      bullet("Instagram болон Facebook дэлгүүрт шууд нийтлэх товч"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 5. ЗАХИАЛГА
      // ═══════════════════════════════════════════════
      h1("5. Захиалга (Orders)"),
      para("Бүх суваг (Instagram DM, Facebook Messenger, Веб дэлгүүр, Утасны дуудлага) -аас ирсэн захиалгуудыг нэгтгэн харуулдаг, боловсруулдаг модуль."),
      space(120),
      h2("5.1 Захиалгын Урсгал"),
      bullet("Шинэ → Баталгаажсан → Боловсруулагдаж байна → Хүргэгдэж байна → Дууссан", 0),
      bullet("Цуцлагдсан / Буцаагдсан замын зураг тусдаа харагдана", 0),
      space(100),
      h2("5.2 Захиалгын Хуудасны Функцүүд"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 3000, 4200, 1660],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "#", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Функц", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Тайлбар", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Төлөв", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          featureRow("📋", "Захиалга жагсаалт", "Статус, огноо, хэрэглэгч, дүн, суваг харуулсан бүрэн жагсаалт", "Суурь"),
          featureRow("🤖", "AI автомат хариу", "IG/FB DM-д ирсэн захиалгыг AI автоматаар ойлгож, баталгаажуулах хариу явуулна", "Тэргүүлэх"),
          featureRow("📦", "Нэг дороос хүргэлт", "Монгол Шуудан, Зочид хүргэлттэй интеграц — tracking дугаар авна", "Тэргүүлэх"),
          featureRow("💳", "QPay интеграц", "QPay QR кодоор төлбөр авах, баталгаажсан тохиолдолд автоматаар статус шинэчлэнэ", "Суурь"),
          featureRow("📊", "Сувгийн шинжилгээ", "IG, FB, Веб, Дэлгүүр тус бүрийн захиалгын хувь, дүн, trend харуулна", "Дунд"),
          featureRow("🔍", "Дэлгэрэнгүй харах", "Тухайн захиалгыг дарахад харилцагч, бараа, дүн, сувгийн бүрэн мэдээлэл гарна", "Суурь"),
          featureRow("✏️", "Захиалга засах", "Дутуу мэдээлэл, хаяг, тоо, үнэ засах боломж", "Суурь"),
          featureRow("📤", "Хуваарилах", "Ажилтан тус бүрт захиалга хуваарилах, дотоод чат явуулах", "Нэмэлт"),
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 6. ТАЙЛАН
      // ═══════════════════════════════════════════════
      h1("6. Тайлан (Reports)"),
      para("Бизнесийн гүйцэтгэлийн иж бүрэн шинжилгээ. AI таамаглал, ашгийн маргин, харилцагч шинжилгээг нэгтгэсэн хамгийн чухал модуль."),
      space(120),

      h2("6.1 Борлуулалтын Динамик"),
      bullet("Өдөр, 7 хоног, сар, улирал, жилийн харьцуулалт"),
      bullet("Суваг тус бүрийн (IG, FB, Веб, Дэлгүүр) борлуулалт — хувь болон тоогоор"),
      bullet("Цагийн хэлбэртэй график — цэг бүр дарахад дэлгэрэнгүй гарна"),
      space(160),

      h2("6.2 Бизнесийн Эрүүл Мэндийн Оноо"),
      para("Бизнесийн ерөнхий байдлыг нэг оноо (100 оноотой) -р харуулна. Hover хийхэд тус бүрийн тайлбар гарна."),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3120, 3120, 3120],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Борлуулалтын тогтвортой байдал", bold: true, size: 20, color: SUCCESS, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Захиалгын зөвшөөрлийн хувь", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "FFFBEB", type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Харилцагч хадгалалтын хувь", bold: true, size: 20, color: WARNING, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(160),

      h2("6.3 Захиалгын Зөвшөөрлийн Хувь"),
      bullet("Нийт захиалгаас хэдий хувь нь дууссан тоо"),
      bullet("Зөвшөөрөгдөөгүй шалтгааны жагсаалт — дэлгэрэнгүй тайлбартай"),
      bullet("Яагаад зөвшөөрсөн / зөвшөөрөөгүй — AI шинжилгээ"),
      bullet("Ямар арга хэмжээ авах вэ — зөвлөмж"),
      space(160),

      h2("6.4 Хамгийн Их Зарагдсан Бараа"),
      bullet("Тоогоор TOP 10 — хамгийн олон удаа захиалагдсан"),
      bullet("Орлогоор TOP 10 — нийт орлогоор дэс дарааллах"),
      bullet("Хугацаагаар шүүх: 7 хоног, сар, улирал"),
      space(160),

      h2("6.5 Өдрийн Дундаж & AI Таамаглал"),
      bullet("Бараа тус бүрийн өдрийн дундаж захиалга — X-оний дундаж орлого"),
      bullet("AI-д суурилсан таамаглал — 30, 60, 90 хоногийн ашгийн хүлээлт"),
      bullet("Таамаглал тооцоолох аргачлал: түүхэн мэдээлэл + сезон + trend шинжилгээ"),
      bullet("Таамаглалыг баталгаажуулах явцын хяналт — явцад харьцуулалт хийнэ"),
      space(160),

      h2("6.6 Ашгийн Маргины Дэлгэрэнгүй"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3120, 3120, 3120],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Метрик", bold: true, size: 20, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Утга", bold: true, size: 20, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Тайлбар", bold: true, size: 20, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Нийт орлого", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "₮ ...", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Бүх суваг нийлсэн орлого", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Нийт зардал", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "₮ ...", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Бараа, хүргэлт, зарлал зардал", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Нийт ашиг", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "₮ ...", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Орлого — Зардал", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Ашгийн маргин %", bold: true, size: 20, color: SUCCESS, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "... %", bold: true, size: 20, color: SUCCESS, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "(Ашиг / Орлого) × 100", size: 20, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 7. RFM АНАЛИТИК
      // ═══════════════════════════════════════════════
      h1("7. RFM Аналитик — Харилцагч Сегментчилэл"),
      para("RFM нь Recency (Сүүлийн худалдааны огноо), Frequency (Давтамж), Monetary (Мөнгөний утга) гэсэн 3 үзүүлэлт дээр суурилсан харилцагчийн маркетингийн шинжилгээний арга. Dealy нь 10 бүлгийн автомат сегментчилэлтэй."),
      space(120),

      h2("7.1 Харилцагчийн 10 Бүлэг"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1600, 2400, 2400, 2960],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Бүлэг", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Тодорхойлолт", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Арга хэмжээ", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "AI Автомат Үйлдэл", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          ...[
            ["🏆 Champions", "Сүүлд, олон удаа, их зарцуулсан", "Урамшуулал, referral хүс", "VIP хөнгөлөлт мессеж автоматаар"],
            ["💙 Loyal", "Байнга худалдан авдаг", "Loyalty перкс санал болго", "Үнэнч хэрэглэгчийн хөнгөлөлт"],
            ["⭐ Potential Loyalist", "Сүүлд, хэд хэдэн удаа худалдаасан", "Membership санал болго", "Клубийн урилга мессеж"],
            ["🆕 New Customers", "Саяхан анх удаа авсан", "Сайн угтаж, дараагийн алхам зааж өг", "Welcome мессеж + зөвлөгөө"],
            ["💛 Promising", "Сүүлд авсан, гэхдээ цөөн", "Брэнд сануулга өгч байх", "Продуктын шинэчлэл мэдэгдэл"],
            ["👀 Need Attention", "Дундаж — сүүлд авч байгаагүй", "Сануулах санал тавь", "Хувийн зөвлөмж мессеж"],
            ["😴 About to Sleep", "Ниит хэрэглэгч байснаа идэвхгүй болж байна", "Дахин идэвхжүүлэх санал", "Хөнгөлөлтийн код явуул"],
            ["⚠️ At Risk", "Урьд нь их авч байсан, одоо зогссон", "Win-back санал нэн даруй", "Яаралтай тусгай санал мессеж"],
            ["😰 Can't Lose Them", "Өндөр үнэтэй, гэхдээ алга болж байна", "Шууд холбоо барь", "Менежер шууд утасдах эсвэл мессеж"],
            ["🌙 Hibernating", "Удаан аваагүй, бага зарцуулж байсан", "Ойртуулах эсвэл гүнзгий хөнгөлөлт", "Буцааж татах эсвэл тайлж явуул"],
          ].map(([bülög, tailbar, arha, ai]) => new TableRow({ children: [
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: bülög, bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: tailbar, size: 19, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: arha, size: 19, color: GRAY_TEXT, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: ai, size: 19, color: BRAND_BLUE, font: "Arial" })] })] }),
          ]}))
        ]
      }),
      space(160),

      h2("7.2 RFM Харааны Интерфэйс"),
      bullet("RFM Сегментийн матриц — Recency (X тэнхлэг) × Frequency+Monetary (Y тэнхлэг) хэлбэртэй"),
      bullet("Нийт хэрэглэгчийн тоо том хэлбэрээр — дан тоо харуулна"),
      bullet("Бүлэг бүр дэлгэрэнгүй card — Last purchase, Avg orders, Avg spend"),
      bullet("Hover: тухайн бүлгийн товч тодорхойлолт"),
      bullet("Дарахад: тус бүлгийн хэрэглэгчдийн жагсаалт, анхааруулга, зөвлөмж"),
      bullet("Команд дарахад AI агент автоматаар outreach мессеж явуулна"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 8. БҮТЭЭГДЭХҮҮНИЙ ХАМААРАЛ
      // ═══════════════════════════════════════════════
      h1("8. Бүтээгдэхүүний Хамаарал"),
      para("10 ба түүнээс дээш удаа хамтад нь захиалагдсан бараануудын харилцааны зураглал. Гэр бүлийн модны хэлбэрээр харуулна."),
      space(120),

      h2("8.1 Гурван Хэсэг"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [600, 2800, 3960, 2000],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "#", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Хэсэг", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Тайлбар", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Босго", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "1", bold: true, size: 22, color: SUCCESS, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Байнгын цуг авалт", bold: true, size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Байнга цуг захиалагддаг хамтрагч бараануудын хамаарал +10 эсвэл +20 захиалга", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "+10 / +20 захиалга", size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "2", bold: true, size: 22, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Дундаж хувьтай авалт", bold: true, size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Заримдаа цуг захиалагддаг, хоорондоо холбоотой байж болох бараануудын харилцаа", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "5–10 захиалга", size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "FFFBEB", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "3", bold: true, size: 22, color: WARNING, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Шинэ боломж & ашгийн хүлээлт", bold: true, size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Одоо байхгүй гэхдээ нэмвэл сайн зарагдах боломжтой бараа болон тооцоолсон ашгийн таамаглал", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "AI зөвлөмж", size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(160),
      h2("8.2 Нэмэлт Функцүүд"),
      bullet("Bundle зөвлөмж — цуг зардаг барааг автоматаар bundle болгох санал"),
      bullet("Анхааруулга: Холбоотой бараануудын нэг нь дуусч байвал мэдэгдэл"),
      bullet("Харааны зураглал — гэр бүлийн мод хэлбэртэй интерактив graph"),
      bullet("Барааны харилцааны хүч — хэдий удаа цуг захиалагдсан, хувь харуулна"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 9. ТООЦООЛУУР
      // ═══════════════════════════════════════════════
      h1("9. Тооцоолуур (Calculator)"),
      para("Бизнесийн орлогын хүлээлтийн тооцоолуур — хэрэглэгчдэд оролцдог, сонирхолтой UX-тэй шинэ функц."),
      space(120),

      h2("9.1 Тооцоолуурын Горим"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 4680],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Горим", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Оролт", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Гаралт", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Ашгийн хүлээлт", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Бараа, тоо, үнэ, зардал", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Одоогийн хурдаар ажилбал: X хоногт Y ашиг олно гэсэн тооцоо", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Гаднаас ирсэн захиалга", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Захиалгын тоо, бараа, хүргэлтийн зардал", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: GRAY_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Нийт орлого, зардал, цэвэр ашгийн тооцоо", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Зарын үр ашиг", bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Meta зарын зардал, харагдалт, борлуулалт", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "ROAS (Return on Ad Spend), CPA тооцоо", size: 20, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 10. REEL MAKER & POSTER MAKER
      // ═══════════════════════════════════════════════
      h1("10. Контент Студи — Reel Maker & Poster Maker"),
      para("Dealy-ийн нийгмийн медиа контент үүсгэх цогц хэрэгсэл. Маркетинг хийх цаг, чадвар хэрэгтэй проблемыг шийднэ."),
      space(120),

      h2("10.1 Reel Maker"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 3000, 4200, 1660],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "#", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Функц", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Тайлбар", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Ач холбогдол", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          featureRow("🔥", "Вирал Reel санал", "AI нь салбарын трэнд, хэрэглэгчийн audience-д тохирсон Reel санал гарна", "Өндөр"),
          featureRow("🎬", "Видео загвар", "Барааны зураг оруулахад автоматаар Reel хэлбэрт хөрвүүлдэг загварууд", "Өндөр"),
          featureRow("✍️", "Caption үүсгэгч", "AI caption, hashtag, CTA текст автоматаар үүсгэнэ", "Өндөр"),
          featureRow("📤", "Шууд нийтлэх", "IG болон FB-д шууд нийтлэх, хуваарьлах боломж", "Дунд"),
          featureRow("📊", "Гүйцэтгэл хяналт", "Нийтэлсэн Reel-үүдийн view, like, reach, save шинжилгээ", "Дунд"),
          featureRow("🔁", "A/B тест", "Хоёр Reel ижил аудиторт туршиж, аль нь сайн гүйцэтгэлтэйг харуулна", "Нэмэлт"),
        ]
      }),
      space(160),

      h2("10.2 Poster Maker"),
      bullet("Бренд өнгө, фонт автоматаар ашигладаг загварууд"),
      bullet("Бараа, үнэ, хөнгөлөлтийн мэдээлэл автоматаар оруулах"),
      bullet("Монгол, Англи хэл дэмжих"),
      bullet("PNG, JPG экспорт + Meta зарт шууд ашиглах"),
      bullet("Баннер, Story, Feed post — хэмжээний preset-үүд"),
      bullet("AI текст зөвлөмж — зарны хамгийн сонирхолтой заавар"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 11. META ЗАР
      // ═══════════════════════════════════════════════
      h1("11. Meta Зар (Meta Ads)"),
      para("Facebook болон Instagram зарын бүрэн удирдлага, шинжилгээг Dealy дотроос хийх боломж."),
      space(120),
      h2("11.1 Гол Метрик"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 2340, 2340],
        rows: [new TableRow({ children: [
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "👁 Reach", bold: true, size: 22, color: BRAND_BLUE, font: "Arial" })] })] }),
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "🖱 CTR", bold: true, size: 22, color: BRAND_BLUE, font: "Arial" })] })] }),
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "💰 ROAS", bold: true, size: 22, color: BRAND_BLUE, font: "Arial" })] })] }),
          new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "🎯 CPA", bold: true, size: 22, color: BRAND_BLUE, font: "Arial" })] })] }),
        ]})]
      }),
      space(160),
      bullet("Идэвхтэй кампанит ажил, зогсоосон, дуусчих кампанит ажлын жагсаалт"),
      bullet("Зар тус бүрийн үзэгдэл, click, хөрвөлт, зарцуулсан ₮"),
      bullet("Audience шинжилгээ — нас, хүйс, байршлын бүтэц"),
      bullet("AI зөвлөмж — ямар зар, ямар хугацаанд ажиллуулах нь оновчтой"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 12. AI СИСТЕМИЙН АРХИТЕКТУР
      // ═══════════════════════════════════════════════
      h1("12. AI Системийн Тойм"),
      para("Dealy-ийн AI нь бизнесийн бүхий л хэсэгт ажилладаг — захиалга боловсруулалтаас эхлэн маркетинг, шинжилгээ хүртэл."),
      space(120),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2000, 3680, 3680],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "AI Агент", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Ажиллах хэлбэр", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Хамрах хэсэг", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          ...[
            ["🤖 Чатбот Агент", "IG/FB DM-д ирсэн мессежийг унших, ойлгох, хариу явуулах", "Захиалга, мэдээлэл, хүргэлт"],
            ["📊 Шинжилгээний AI", "Борлуулалт, харилцагч, бараа — pattern илрүүлж зөвлөгөө өгөх", "Тайлан, Dashboard"],
            ["🎯 Маркетингийн AI", "RFM сегментэд тохирсон мессеж бэлтгэж, автоматаар явуулах", "RFM Аналитик"],
            ["🔮 Таамаглалын AI", "Түүхэн өгөгдөл + трэнд → 30/60/90 хоногийн орлого таамаглал", "Тайлан, Тооцоолуур"],
            ["✍️ Контентийн AI", "Reel санал, caption, hashtag, poster текст үүсгэх", "Reel/Poster Maker"],
            ["⚠️ Анхааруулгын AI", "Бараа дуусах, харилцагч идэвхгүй болох зэрэг чухал үйл явдал", "Бүх хэсэг"],
          ].map(([agent, ajillah, hamralt]) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: agent, bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: ajillah, size: 19, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: hamralt, size: 19, color: GRAY_TEXT, font: "Arial" })] })] }),
          ]}))
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 13. ДИЗАЙН СИСТЕМИЙН ТОДОРХОЙЛОЛТ
      // ═══════════════════════════════════════════════
      h1("13. Дизайн Системийн Тодорхойлолт"),
      h2("13.1 Өнгөний Систем"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 2340, 2340],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_BLUE, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Primary Blue\n#1A56DB", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Dark\n#0F172A", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: SUCCESS, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Success\n#059669", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: DANGER, type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Danger\n#DC2626", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(160),
      h2("13.2 Дизайн Зарчмууд"),
      bullet("Folder Theme — бүх хуудас хавтас хэлбэрийн дизайнтай"),
      bullet("Card-based layout — мэдээлэл цэвэр, ойлгомжтой card хэлбэрт"),
      bullet("Hover interaction — товшихгүй байхад товч тайлбар харагдана"),
      bullet("Dark mode дэмжлэг — гэрэл ба харанхуй горим"),
      bullet("Mobile responsive — утсан дэлгэцэд зохицох"),
      bullet("Micro-animations — виджет, карт, ачаалалтын animation"),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 14. БОЛОМЖИТ ШИНЭ ФУНКЦҮҮД
      // ═══════════════════════════════════════════════
      h1("14. Санал болгох Шинэ Функцүүд"),
      para("MD-д нэмж болохуйц, Dealy-ийн өрсөлдөх чадварыг нэмэгдүүлэх боломжит функцүүд."),
      space(120),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 2800, 4560, 1500],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "#", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Функц", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Тайлбар", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Ач холбогдол", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          featureRow("📞", "AI Дуудлагын агент", "WhatsApp/утсаар ирсэн захиалгыг AI автоматаар ойлгож, системд оруулах", "Өндөр"),
          featureRow("🎮", "Gamification систем", "Dealy хэрэглэлтийн хугацаанд дагуу оноо, түвшин, achievement — хэрэглэгчийн идэвхийг нэмэгдүүлнэ", "Дунд"),
          featureRow("📱", "Мобайл апп", "iOS болон Android апп — хурдан захиалга харах, хариу өгөх, статус шинэчлэх", "Өндөр"),
          featureRow("🤝", "B2B захиалгын систем", "Бөөний захиалга, нэгж үнэ, хуваарийн захиалга хийх бизнес хоорондын модуль", "Дунд"),
          featureRow("📸", "AI Бараа зураг засварлагч", "Ачаалсан зургийг AI автоматаар цэвэрлэх, ар тал хасах, гэрэл тохируулах", "Өндөр"),
          featureRow("🗓️", "Нийтлэлийн хуваарь", "Контент хуваарийн календар — Reel, Post, Story-ийн нийтлэлийг урьдчилан хуваарилна", "Дунд"),
          featureRow("💬", "Нэгдсэн Inbox", "IG DM, FB Messenger, имэйл бүгдийг нэг дотоод inbox-д харуулна", "Өндөр"),
          featureRow("🔄", "Бараа хамтын эзэмшил", "Хэд хэдэн дэлгүүр хамтран нэг барааны нөөц хуваалцах — Dealy Network", "Нэмэлт"),
          featureRow("🌐", "Веб дэлгүүр builder", "Dealy-ийн дотроос хялбар веб дэлгүүр барих — no-code платформ", "Тэргүүлэх"),
          featureRow("📑", "Автомат нэхэмжлэх", "Дууссан захиалгад PDF нэхэмжлэх автоматаар үүсч харилцагчид очино", "Суурь"),
          featureRow("🔔", "WhatsApp мэдэгдэл", "Захиалгын байдал, хүргэлт, хөнгөлөлтийн мэдэгдэл WhatsApp/SMS-ээр хүргэх", "Дунд"),
          featureRow("📊", "Өрсөлдөгчийн шинжилгээ", "Meta зарын сан ашиглан салбарын өрсөлдөгчдийн контент, зарын стратеги харах", "Тэргүүлэх"),
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // 15. ТЕХНИКИЙН АРХИТЕКТУР
      // ═══════════════════════════════════════════════
      h1("15. Техникийн Шаардлага & Архитектур"),
      h2("15.1 Интеграцын Жагсаалт"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 3510, 3510],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Категори", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Платформ", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "API / Арга", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          ...[
            ["Нийгмийн Медиа", "Instagram, Facebook", "Meta Graph API"],
            ["Зар", "Meta Ads", "Meta Marketing API"],
            ["Төлбөр", "QPay, SocialPay, Golomt", "QPay API, Bank Integration"],
            ["Хүргэлт", "Монгол Шуудан, Зочид", "Tracking API"],
            ["AI Тооцоолол", "OpenAI / Anthropic Claude", "LLM API"],
            ["Дата Хадгалалт", "PostgreSQL, Redis", "Cloud infrastructure"],
          ].map(([cat, platform, api]) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: cat, bold: true, size: 20, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: platform, size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: api, size: 20, color: GRAY_TEXT, font: "Arial" })] })] }),
          ]}))
        ]
      }),
      space(200),
      divider(),

      // ═══════════════════════════════════════════════
      // ХАВСРАЛТ: НЭМЭЛТ ТАЙЛБАР
      // ═══════════════════════════════════════════════
      h1("Хавсралт: Нэмэлт Тайлбар"),
      h2("A. UX Зарчмууд"),
      bullet("Бүх модульд hover → tooltip хэлбэрийн тайлбар"),
      bullet("Click → дэлгэрэнгүй хуудас / modal"),
      bullet("Анхааруулга доороос дээш гарах toast мэдэгдэл"),
      bullet("Ачаалалт байвал skeleton loader харуулна"),
      bullet("Алдаа гарвал дахин оролдох товчтой friendly алдааны хуудас"),
      space(160),
      h2("B. Subscription Төлөвлөгөө (санал болгох)"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 3510, 3510],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Төлөвлөгөө", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Функцүүд", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: BRAND_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Зорилтот хэрэглэгч", bold: true, size: 19, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "D1FAE5", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "🌱 Starter", bold: true, size: 21, color: SUCCESS, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Dashboard, Захиалга, Бараа, QPay, Тайлан (суурь)", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Шинэ, жижиг бизнес", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: BRAND_LIGHT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "🚀 Growth", bold: true, size: 21, color: BRAND_BLUE, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Starter + RFM, Бүтээгдэхүүний Хамаарал, Meta Ads, AI Таамаглал", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Өсч буй бизнес", size: 20, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "F5F3FF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "💎 Pro", bold: true, size: 21, color: "7C3AED", font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Growth + Reel/Poster Maker, AI Автомат Маркетинг, Нэгдсэн Inbox, Тооцоолуур Pro", size: 20, font: "Arial" })] })] }),
            new TableCell({ borders, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Бизнес, дунд аж ахуй", size: 20, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      space(300),

      // FOOTER
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 400, after: 0 },
        border: { top: { style: BorderStyle.SINGLE, size: 4, color: BRAND_BLUE, space: 4 } },
        children: [new TextRun({ text: "DEALY — Бизнесийн өсөлт, автоматжуулалт, амжилт", bold: true, size: 24, color: BRAND_BLUE, font: "Arial" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "© 2025 Dealy AI SaaS Platform — Бүх эрх хуулиар хамгаалагдсан", size: 18, color: GRAY_TEXT, font: "Arial" })]
      }),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/mnt/user-data/outputs/Dealy_MD_v2_Mongolian.docx', buffer);
  console.log('Done!');
});
