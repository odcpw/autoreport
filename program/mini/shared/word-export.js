/*
 * No-VBA Word export orchestrator.
 *
 * Responsibilities:
 * - Read the project `.docx` template from `templates/` and replace placeholder markers.
 * - Build chapter payloads from sidecar rows using report-ready filtering.
 * - Inject generated media (logos + spider chart) and per-chapter thermo tables.
 * - Write final output as `outputs/YYYY-MM-DD-company-Bericht-Ist-Aufnahme.docx`.
 *
 * Key dependencies:
 * - `window.AutoBerichtReportRows` for row projection/renumbering.
 * - `window.AutoBerichtWordDocxZip` for ZIP read/write helpers.
 * - `window.AutoBerichtWordDocxXml` for OOXML marker/relation helpers.
 * - `window.AutoBerichtSpiderChart` for shared spider rendering.
 */
(() => {
  const textDecoder = new TextDecoder();
  const textEncoder = new TextEncoder();
  const reportRows = window.AutoBerichtReportRows;
  const zipTools = window.AutoBerichtWordDocxZip;
  const xmlTools = window.AutoBerichtWordDocxXml;
  const markdownTools = window.AutoBerichtMarkdown;

  const requireHelper = (scope, toolbox, name) => {
    const fn = toolbox?.[name];
    if (typeof fn !== "function") {
      throw new Error(`${scope}.${name} helper is unavailable.`);
    }
    return fn;
  };

  const unzipAllEntries = requireHelper("AutoBerichtWordDocxZip", zipTools, "unzipAllEntries");
  const buildZipStore = requireHelper("AutoBerichtWordDocxZip", zipTools, "buildZipStore");

  const xmlEscape = requireHelper("AutoBerichtWordDocxXml", xmlTools, "xmlEscape");
  const hasMarker = requireHelper("AutoBerichtWordDocxXml", xmlTools, "hasMarker");
  const replaceParagraphMarker = requireHelper("AutoBerichtWordDocxXml", xmlTools, "replaceParagraphMarker");
  const replaceAllParagraphMarkers = requireHelper("AutoBerichtWordDocxXml", xmlTools, "replaceAllParagraphMarkers");
  const replaceTextMarkers = requireHelper("AutoBerichtWordDocxXml", xmlTools, "replaceTextMarkers");
  const ensurePngContentType = requireHelper("AutoBerichtWordDocxXml", xmlTools, "ensurePngContentType");
  const getNextRelId = requireHelper("AutoBerichtWordDocxXml", xmlTools, "getNextRelId");
  const appendRelationship = requireHelper("AutoBerichtWordDocxXml", xmlTools, "appendRelationship");
  const emuFromCm = requireHelper("AutoBerichtWordDocxXml", xmlTools, "emuFromCm");
  const drawingXml = requireHelper("AutoBerichtWordDocxXml", xmlTools, "drawingXml");
  const ensureUpdateFieldsOnOpen = requireHelper("AutoBerichtWordDocxXml", xmlTools, "ensureUpdateFieldsOnOpen");
  const parseInlineMarkdownSegments = requireHelper(
    "AutoBerichtMarkdown",
    markdownTools,
    "parseInlineMarkdownSegments",
  );
  const WORD_TEMPLATE_BY_LOCALE = {
    de: "templates/Vorlage IST-Aufnahme-Bericht d.V01.docx",
    fr: "templates/Vorlage IST-Aufnahme-Bericht f.V01.docx",
    it: "templates/Vorlage IST-Aufnahme-Bericht i.V01.docx",
  };

  const stripLeadingNumber = requireHelper("AutoBerichtReportRows", reportRows, "stripLeadingNumber");
  const isIncludedRow = requireHelper("AutoBerichtReportRows", reportRows, "isReportReadyRow");
  const buildSharedChapterRows = requireHelper("AutoBerichtReportRows", reportRows, "buildChapterRows");

  const buildAddressLine = (meta = {}) => {
    const address = String(meta?.address || "").trim();
    const postal = String(meta?.plz || "").trim();
    const city = String(meta?.city || "").trim();
    const cityLine = [postal, city].filter(Boolean).join(" ");
    return [address, cityLine].filter(Boolean).join(", ");
  };

  const toFileSafeSlug = (value, fallback = "Company") => {
    const raw = String(value || "").trim();
    const hyphenated = raw.replace(/\s+/g, "-");
    const cleaned = hyphenated
      .replace(/[<>:"/\\|?*\u0000-\u001F]/g, "-")
      .replace(/-+/g, "-")
      .replace(/^[.\-\s]+|[.\-\s]+$/g, "");
    return cleaned || fallback;
  };

  const roundToNearestTen = (value) => {
    const raw = Number(value);
    if (!Number.isFinite(raw)) return 0;
    return Math.max(0, Math.min(100, Math.round(raw / 10) * 10));
  };

  const getLocaleBase = (locale) => {
    const base = String(locale || "").trim().toLowerCase().split("-")[0];
    return ["de", "fr", "it"].includes(base) ? base : "de";
  };

  const thermoTextByLocale = (locale, companyName) => {
    const normalized = String(locale || "de-CH").toLowerCase();
    const company = String(companyName || "").trim() || "Company";
    if (normalized.startsWith("fr")) {
      return {
        companyLabel: `Autoévaluation de ${company}`,
        consultantLabel: "Evaluation par Suva",
      };
    }
    if (normalized.startsWith("it")) {
      return {
        companyLabel: `Autovalutazione di ${company}`,
        consultantLabel: "Valutazione da parte di Suva",
      };
    }
    return {
      companyLabel: `Selbstbeurteilung von ${company}`,
      consultantLabel: "Beurteilung durch Suva",
    };
  };

  const thermoCellXml = ({
    width = 320,
    widthType = "dxa",
    text = "",
    fill = "",
    align = "center",
    bold = false,
    showGrid = false,
  }) => [
    "<w:tc><w:tcPr>",
    `<w:tcW w:w="${width}" w:type="${widthType}"/>`,
    showGrid ? [
      "<w:tcBorders>",
      "<w:top w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>",
      "<w:left w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>",
      "<w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>",
      "<w:right w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>",
      "</w:tcBorders>",
    ].join("") : "",
    fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : "",
    "</w:tcPr>",
    paragraphXml(text, { align, bold }),
    "</w:tc>",
  ].join("");

  const buildThermoTableXml = ({
    companyValue = 0,
    consultantValue = 0,
    locale = "de-CH",
    companyName = "Company",
  }) => {
    const segments = 10;
    const labelWidth = 4680; // 50% of 9360 twips
    const segmentWidth = 468; // each 5% of 9360 twips
    const companyRounded = roundToNearestTen(companyValue);
    const consultantRounded = roundToNearestTen(consultantValue);
    const companyFilled = Math.max(0, Math.min(segments, Math.round(companyRounded / 10)));
    const consultantFilled = Math.max(0, Math.min(segments, Math.round(consultantRounded / 10)));
    const labels = thermoTextByLocale(locale, companyName);

    const scaleCells = Array.from({ length: segments }, (_, index) => {
      const marker = index === 0 ? "-" : index === segments - 1 ? "+" : "";
      return thermoCellXml({
        width: segmentWidth,
        widthType: "dxa",
        text: marker,
        align: "center",
        bold: !!marker,
        showGrid: false,
      });
    }).join("");

    const buildFillCells = (filled, fillColor) => (
      Array.from({ length: segments }, (_, index) => thermoCellXml({
        width: segmentWidth,
        widthType: "dxa",
        text: "",
        fill: index < filled ? fillColor : "",
        align: "center",
        showGrid: true,
      })).join("")
    );

    const scaleRow = [
      "<w:tr>",
      thermoCellXml({ width: labelWidth, widthType: "dxa", text: "", align: "left" }),
      scaleCells,
      "</w:tr>",
    ].join("");

    const companyRow = [
      "<w:tr>",
      thermoCellXml({ width: labelWidth, widthType: "dxa", text: labels.companyLabel, align: "left" }),
      buildFillCells(companyFilled, "BDD7EE"),
      "</w:tr>",
    ].join("");

    const consultantRow = [
      "<w:tr>",
      thermoCellXml({ width: labelWidth, widthType: "dxa", text: labels.consultantLabel, align: "left" }),
      buildFillCells(consultantFilled, "F8CBAD"),
      "</w:tr>",
    ].join("");

    const gridCols = [
      `<w:gridCol w:w="${labelWidth}"/>`,
      ...Array.from({ length: segments }, () => `<w:gridCol w:w="${segmentWidth}"/>`),
    ].join("");

    return [
      "<w:tbl>",
      "<w:tblPr>",
      "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"text\" w:leftFromText=\"141\" w:rightFromText=\"141\" w:tblpX=\"105\" w:tblpY=\"1\"/>",
      "<w:tblOverlap w:val=\"never\"/>",
      "<w:tblW w:w=\"5000\" w:type=\"pct\"/>",
      "<w:jc w:val=\"start\"/>",
      "<w:tblInd w:w=\"0\" w:type=\"dxa\"/>",
      "<w:tblLayout w:type=\"fixed\"/>",
      "<w:tblCellMar>",
      "<w:top w:w=\"0\" w:type=\"dxa\"/>",
      "<w:start w:w=\"108\" w:type=\"dxa\"/>",
      "<w:bottom w:w=\"0\" w:type=\"dxa\"/>",
      "<w:end w:w=\"108\" w:type=\"dxa\"/>",
      "</w:tblCellMar>",
      "<w:tblBorders>",
      "<w:top w:val=\"nil\"/>",
      "<w:left w:val=\"nil\"/>",
      "<w:bottom w:val=\"nil\"/>",
      "<w:right w:val=\"nil\"/>",
      "<w:insideH w:val=\"nil\"/>",
      "<w:insideV w:val=\"nil\"/>",
      "</w:tblBorders>",
      "<w:tblLook w:val=\"0000\" w:noHBand=\"0\" w:noVBand=\"0\" w:firstColumn=\"0\" w:lastRow=\"0\" w:lastColumn=\"0\" w:firstRow=\"0\"/>",
      "</w:tblPr>",
      "<w:tblGrid>",
      gridCols,
      "</w:tblGrid>",
      scaleRow,
      companyRow,
      consultantRow,
      "</w:tbl>",
    ].join("");
  };

  const buildThermoScoreMap = (spiderData) => {
    const map = new Map();
    const addRows = (rows) => {
      (rows || []).forEach((row) => {
        const id = String(row?.id || "").trim();
        if (!id) return;
        map.set(id, {
          company: Number(row?.company || 0),
          consultant: Number(row?.consultant || 0),
        });
      });
    };
    addRows(spiderData?.effective?.chapters_1_14);
    addRows(spiderData?.effective?.chapters_1_11);
    return map;
  };

  const resolveThermoScore = (scoreMap, chapterId) => {
    const id = String(chapterId || "").trim();
    const value = scoreMap.get(id);
    if (value) return value;
    return { company: 0, consultant: 0 };
  };

  const thermoMarkersForChapter = (chapterId) => {
    const id = String(chapterId || "").trim();
    if (!id) return [];
    const variants = new Set([
      id,
      id.replace(/\./g, "_"),
      id.replace(/[^0-9A-Za-z.]/g, ""),
      id.replace(/[^0-9A-Za-z]/g, ""),
    ]);
    return Array.from(variants).filter(Boolean).map((token) => `THERMO${token}$$`);
  };

  const buildChapterRows = (chapter, toText, asa = false) => buildSharedChapterRows(chapter, {
    toText, asa,
    includeRow: isIncludedRow,
    titleForFinding: (row, chapterId) => (
      chapterId === "4.8" ? String(row?.titleOverride || "").trim() : ""
    ),
  });

  const paragraphXml = (text, options = {}) => {
    const safe = xmlEscape(text || "");
    const boldStart = options.bold ? "<w:rPr><w:b/></w:rPr>" : "";
    const pPrParts = [];
    if (options.styleId) {
      pPrParts.push(`<w:pStyle w:val="${xmlEscape(options.styleId)}"/>`);
    }
    if (options.sectionHeading) {
      pPrParts.push("<w:keepNext/>", '<w:spacing w:before="150" w:after="60"/>');
    }
    if (options.align) {
      pPrParts.push(`<w:jc w:val="${xmlEscape(options.align)}"/>`);
    }
    const pPr = pPrParts.length ? `<w:pPr>${pPrParts.join("")}</w:pPr>` : "";
    return `<w:p>${pPr}<w:r>${boldStart}<w:t xml:space=\"preserve\">${safe}</w:t></w:r></w:p>`;
  };

  const inlineSegmentsToXml = (segments, options = {}) => {
    const xml = (segments || []).map((segment) => {
      if (!segment) return "";
      const bold = options.bold === true || segment.bold === true;
      const italic = segment.italic === true;
      if (segment.type === "link") {
        const url = String(segment.url || "").trim();
        const label = String(segment.text || url).trim() || url;
        if (!url) return "";
        const instr = xmlEscape(`HYPERLINK "${url}"`);
        const properties = ["<w:rStyle w:val=\"Hyperlink\"/>"];
        if (bold) properties.push("<w:b/>");
        if (italic) properties.push("<w:i/>");
        return [
          `<w:fldSimple w:instr="${instr}">`,
          "<w:r>",
          `<w:rPr>${properties.join("")}</w:rPr>`,
          `<w:t xml:space=\"preserve\">${xmlEscape(label)}</w:t>`,
          "</w:r>",
          "</w:fldSimple>",
        ].join("");
      }
      const value = String(segment.text || "");
      if (!value) return "";
      return [
        "<w:r>",
        bold || italic
          ? `<w:rPr>${bold ? "<w:b/>" : ""}${italic ? "<w:i/>" : ""}</w:rPr>`
          : "",
        `<w:t xml:space=\"preserve\">${xmlEscape(value)}</w:t>`,
        "</w:r>",
      ].join("");
    }).join("");
    return xml || "<w:r><w:t xml:space=\"preserve\"></w:t></w:r>";
  };

  const richParagraphXml = (text, options = {}) => {
    const pPrParts = [];
    if (options.styleId) {
      pPrParts.push(`<w:pStyle w:val="${xmlEscape(options.styleId)}"/>`);
    }
    if (options.pointHeading) {
      // Heading 3 normally supplies a three-level number. ASA has only two
      // levels and observations have their own sequence within chapter 4.
      // Heading 3 keeps paragraphs together by default. Break that chain
      // between independent rows, leaving the final two points together.
      if (!options.keepNext) pPrParts.push('<w:keepNext w:val="0"/>');
      pPrParts.push('<w:numPr><w:numId w:val="0"/></w:numPr>');
    }
    if (options.tight) pPrParts.push('<w:spacing w:before="0" w:after="0"/>');
    if (options.align) {
      pPrParts.push(`<w:jc w:val="${xmlEscape(options.align)}"/>`);
    }
    const pPr = pPrParts.length ? `<w:pPr>${pPrParts.join("")}</w:pPr>` : "";
    const segments = parseInlineMarkdownSegments(String(text || ""));
    if (options.bullet) {
      segments.unshift({ type: "text", text: "• " });
    }
    return `<w:p>${pPr}${inlineSegmentsToXml(segments, options)}</w:p>`;
  };

  const letteredParagraphXml = (label, text, options = {}) => {
    const safeLabel = xmlEscape(label || "");
    const textRuns = inlineSegmentsToXml(parseInlineMarkdownSegments(String(text || "")));
    const numId = String(options?.numId || "").trim();
    if (numId) {
      return [
        "<w:p>",
        "<w:pPr>",
        "<w:pStyle w:val=\"ListParagraph\"/>",
        "<w:numPr>",
        "<w:ilvl w:val=\"0\"/>",
        `<w:numId w:val="${xmlEscape(numId)}"/>`,
        "</w:numPr>",
        "</w:pPr>",
        textRuns,
        "</w:p>",
      ].join("");
    }
    return [
      "<w:p>",
      "<w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>",
      `<w:r><w:t xml:space=\"preserve\">${safeLabel}.</w:t></w:r>`,
      "<w:r><w:tab/></w:r>",
      textRuns,
      "</w:p>",
    ].join("");
  };

  const multiParagraphXml = (text) => {
    const lines = String(text || "").split(/\r?\n/);
    const nonEmpty = lines.length ? lines : [""];
    return nonEmpty.map((line) => {
      const trimmed = line.trim();
      const isBullet = trimmed.startsWith("- ") || trimmed.startsWith("* ");
      const value = isBullet ? trimmed.slice(2) : line;
      return richParagraphXml(value, { bullet: isBullet });
    }).join("");
  };

  const alphaLabel = (index) => {
    let n = Number(index) + 1;
    if (!Number.isFinite(n) || n < 1) return "";
    let out = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  };

  const collapseSingleLine = (text) => String(text || "")
    .replace(/\r?\n+/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  const buildChapter0Xml = (chapter, toText, options = {}) => {
    const rows = buildChapterRows(chapter, toText).filter((entry) => entry.kind === "finding");
    if (!rows.length) return "";
    const numId = String(options?.numId || "").trim();
    return rows.map((entry, index) => {
      const label = alphaLabel(index);
      const line = collapseSingleLine(entry.recommendation || "");
      return letteredParagraphXml(label, line, { numId });
    }).join("");
  };

  const findUpperLetterNumId = (numberingXml) => {
    const xml = String(numberingXml || "");
    if (!xml) return "";
    const abstractWithUpperLetter = new Set();
    const abstractRegex = /<w:abstractNum\b[^>]*w:abstractNumId="([^"]+)"[^>]*>[\s\S]*?<\/w:abstractNum>/g;
    let abstractMatch = abstractRegex.exec(xml);
    while (abstractMatch) {
      const abstractId = String(abstractMatch[1] || "").trim();
      const block = abstractMatch[0];
      const hasUpperLetter = /<w:lvl\b[^>]*w:ilvl="0"[^>]*>[\s\S]*?<w:numFmt\b[^>]*w:val="upperLetter"/.test(block);
      if (abstractId && hasUpperLetter) abstractWithUpperLetter.add(abstractId);
      abstractMatch = abstractRegex.exec(xml);
    }
    if (!abstractWithUpperLetter.size) return "";

    const numRegex = /<w:num\b[^>]*w:numId="([^"]+)"[^>]*>[\s\S]*?<w:abstractNumId\b[^>]*w:val="([^"]+)"[^>]*\/>[\s\S]*?<\/w:num>/g;
    let numMatch = numRegex.exec(xml);
    while (numMatch) {
      const numId = String(numMatch[1] || "").trim();
      const abstractId = String(numMatch[2] || "").trim();
      if (numId && abstractWithUpperLetter.has(abstractId)) return numId;
      numMatch = numRegex.exec(xml);
    }
    return "";
  };

  const chapterTableHeaderLabels = (locale = "de-CH") => {
    const base = getLocaleBase(locale);
    if (base === "fr") {
      return {
        potential: "Éléments du système avec potentiel d'amélioration",
        finding: "État des lieux",
        recommendation: "Approches de solution",
        priority: "Prio",
      };
    }
    if (base === "it") {
      return {
        potential: "Elementi del sistema con potenziale di miglioramento",
        finding: "Stato attuale",
        recommendation: "Possibili soluzioni",
        priority: "Prio",
      };
    }
    return {
      potential: "Systempunkte mit Verbesserungspotenzial",
      finding: "Ist-Zustand",
      recommendation: "Lösungsansätze",
      priority: "Prio",
    };
  };

  const buildChapterTableXml = (chapter, toText, locale = "de-CH", asa = false) => {
    const rows = buildChapterRows(chapter, toText, asa);
    const chapterMeta = chapter?.meta || {};
    const positivesText = chapterMeta.positivesInclude === true && chapterMeta.positivesDone === true
      ? String(chapterMeta.positivesText || "").trim()
      : "";
    if (!rows.length && !positivesText) return "";
    const chapterId = String(chapter?.id || "");
    const widthCol1 = 3150;
    const widthCol2 = 5220;
    const widthCol3 = 630;
    const widthLeftBlock = widthCol1 + widthCol2;
    const widthTotal = widthLeftBlock + widthCol3;
    const headerLabels = chapterTableHeaderLabels(locale);

    const tableRows = [];
    if (!asa || positivesText) tableRows.push(
      [
        "<w:tr>",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthLeftBlock}" w:type="dxa"/>`,
        "<w:gridSpan w:val=\"2\"/>",
        "<w:tcBorders><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/></w:tcBorders>",
        "</w:tcPr>",
        positivesText ? multiParagraphXml(positivesText) : paragraphXml(""),
        "</w:tc>",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthCol3}" w:type="dxa"/>`,
        "<w:tcBorders><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/></w:tcBorders>",
        "</w:tcPr>",
        paragraphXml("✓", { bold: true, align: "center" }),
        "</w:tc>",
        "</w:tr>",
      ].join(""),
    );

    if (!asa || (chapterId !== "4.8" && rows.length)) tableRows.push(
      [
        "<w:tr>",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthLeftBlock}" w:type="dxa"/>`,
        "<w:gridSpan w:val=\"2\"/>",
        "</w:tcPr>",
        paragraphXml(headerLabels.potential, { bold: true }),
        "</w:tc>",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthCol3}" w:type="dxa"/>`,
        "</w:tcPr>",
        paragraphXml(""),
        "</w:tc>",
        "</w:tr>",
      ].join(""),
    );

    if (rows.length || !asa) tableRows.push(
      [
        "<w:tr>",
        asa ? "<w:trPr><w:tblHeader/></w:trPr>" : "",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthCol1}" w:type="dxa"/>`,
        "</w:tcPr>",
        paragraphXml(headerLabels.finding, { bold: true }),
        "</w:tc>",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthCol2}" w:type="dxa"/>`,
        "</w:tcPr>",
        paragraphXml(headerLabels.recommendation, { bold: true }),
        "</w:tc>",
        "<w:tc><w:tcPr>",
        `<w:tcW w:w="${widthCol3}" w:type="dxa"/>`,
        "</w:tcPr>",
        paragraphXml(headerLabels.priority, { bold: true, align: "center" }),
        "</w:tc>",
        "</w:tr>",
      ].join(""),
    );

    rows.forEach((entry, index) => {
      if (entry.kind === "section") {
        const sectionHeading = `${entry.id || ""}${entry.title ? ` ${entry.title}` : ""}`.trim();
        const sectionText = String(entry.title || "").trim() || sectionHeading;
        tableRows.push(
          [
            "<w:tr>",
            "<w:tc><w:tcPr>",
            `<w:tcW w:w="${widthTotal}" w:type="dxa"/>`,
            "<w:gridSpan w:val=\"3\"/>",
            "</w:tcPr>",
            paragraphXml(sectionText, { styleId: "Heading2" }),
            "</w:tc>",
            "</w:tr>",
          ].join(""),
        );
        return;
      }

      const heading = `${entry.id || ""}${entry.title ? ` ${entry.title}` : ""}`.trim();
      let findingCell = "";
      if (chapterId === "4.8") {
        const headingText = stripLeadingNumber(String(entry.title || "").trim() || heading) || heading;
        const title = asa
          ? richParagraphXml(heading, {styleId: "Heading3", pointHeading: true, keepNext: true, tight: true})
          : paragraphXml(headingText, {styleId: "Heading3"});
        findingCell = title + multiParagraphXml(asa ? entry.finding.trimStart() : entry.finding);
      } else if (asa) {
        const [first, ...rest] = String(entry.finding || "").trim().split(/\r?\n/);
        findingCell = richParagraphXml(`${entry.id} ${first}`.trim(), {
          styleId: "Heading3", pointHeading: true, keepNext: index === rows.length - 2,
        });
        if (rest.length) findingCell += multiParagraphXml(rest.join("\n"));
      } else {
        const findingLines = String(entry.finding || "").split(/\r?\n/);
        const headingTextRaw = String(findingLines.shift() || "").trim()
          || String(entry.title || "").trim()
          || String(entry.id || "").trim();
        const headingText = stripLeadingNumber(headingTextRaw) || headingTextRaw;
        findingCell = paragraphXml(headingText, { styleId: "Heading3" });
        if (findingLines.length) {
          findingCell += findingLines.map((line) => richParagraphXml(line)).join("");
        }
      }
      const recommendationCell = multiParagraphXml(entry.recommendation || "");
      const priorityCell = paragraphXml(entry.priority || "", { bold: true, align: "center" });

      tableRows.push(
        [
          "<w:tr>",
          asa ? "<w:trPr><w:cantSplit/></w:trPr>" : "",
          "<w:tc><w:tcPr>",
          `<w:tcW w:w="${widthCol1}" w:type="dxa"/>`,
          "</w:tcPr>",
          findingCell,
          "</w:tc>",
          "<w:tc><w:tcPr>",
          `<w:tcW w:w="${widthCol2}" w:type="dxa"/>`,
          "</w:tcPr>",
          recommendationCell,
          "</w:tc>",
          "<w:tc><w:tcPr>",
          `<w:tcW w:w="${widthCol3}" w:type="dxa"/>`,
          "</w:tcPr>",
          priorityCell,
          "</w:tc>",
          "</w:tr>",
        ].join(""),
      );
    });

    return [
      "<w:tbl>",
      "<w:tblPr>",
      // A long run of reviewed points must be able to flow across pages.
      asa ? "" : "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"text\" w:leftFromText=\"141\" w:rightFromText=\"141\" w:tblpX=\"105\" w:tblpY=\"1\"/>",
      asa ? "" : "<w:tblOverlap w:val=\"never\"/>",
      "<w:tblW w:w=\"5000\" w:type=\"pct\"/>",
      "<w:jc w:val=\"start\"/>",
      "<w:tblInd w:w=\"0\" w:type=\"dxa\"/>",
      "<w:tblLayout w:type=\"fixed\"/>",
      "<w:tblCellMar>",
      "<w:top w:w=\"0\" w:type=\"dxa\"/>",
      "<w:start w:w=\"108\" w:type=\"dxa\"/>",
      "<w:bottom w:w=\"0\" w:type=\"dxa\"/>",
      "<w:end w:w=\"108\" w:type=\"dxa\"/>",
      "</w:tblCellMar>",
      "<w:tblBorders>",
      "<w:top w:val=\"nil\"/>",
      "<w:left w:val=\"nil\"/>",
      "<w:bottom w:val=\"nil\"/>",
      "<w:right w:val=\"nil\"/>",
      "<w:insideH w:val=\"nil\"/>",
      "<w:insideV w:val=\"nil\"/>",
      "</w:tblBorders>",
      "<w:tblLook w:val=\"0000\" w:noHBand=\"0\" w:noVBand=\"0\" w:firstColumn=\"0\" w:lastRow=\"0\" w:lastColumn=\"0\" w:firstRow=\"0\"/>",
      "</w:tblPr>",
      "<w:tblGrid>",
      `<w:gridCol w:w="${widthCol1}"/>`,
      `<w:gridCol w:w="${widthCol2}"/>`,
      `<w:gridCol w:w="${widthCol3}"/>`,
      "</w:tblGrid>",
      tableRows.join(""),
      "</w:tbl>",
    ].join("");
  };

  const getNestedDirectory = async (root, parts, options = { create: false }) => {
    let current = root;
    for (const rawPart of parts) {
      const part = String(rawPart || "").trim();
      if (!part) continue;
      try {
        current = await current.getDirectoryHandle(part, options);
      } catch (err) {
        if (options.create) throw err;
        let found = null;
        if (current?.entries) {
          // eslint-disable-next-line no-await-in-loop
          for await (const [name, handle] of current.entries()) {
            if (handle.kind !== "directory") continue;
            if (name.toLowerCase() === part.toLowerCase()) {
              found = handle;
              break;
            }
          }
        }
        if (!found) throw err;
        current = found;
      }
    }
    return current;
  };

  const getOutputsDirectory = async (projectHandle) => {
    try {
      return await getNestedDirectory(projectHandle, ["outputs"], { create: false });
    } catch (err) {
      return getNestedDirectory(projectHandle, ["outputs"], { create: true });
    }
  };

  const getFileHandleFromPath = async (projectHandle, path) => {
    const parts = String(path || "").split("/").map((part) => part.trim()).filter(Boolean);
    if (!parts.length) return null;
    let dir = projectHandle;
    for (let i = 0; i < parts.length - 1; i += 1) {
      // eslint-disable-next-line no-await-in-loop
      dir = await getNestedDirectory(dir, [parts[i]], { create: false });
    }
    const fileName = parts[parts.length - 1];
    try {
      return await dir.getFileHandle(fileName);
    } catch (err) {
      if (dir?.entries) {
        for await (const [name, handle] of dir.entries()) {
          if (handle.kind !== "file") continue;
          if (name.toLowerCase() === fileName.toLowerCase()) return handle;
        }
      }
      throw err;
    }
  };

  const tryReadProjectFile = async (projectHandle, relativePath) => {
    try {
      const handle = await getFileHandleFromPath(projectHandle, relativePath);
      if (!handle) return null;
      return await handle.getFile();
    } catch (err) {
      if (err?.name === "NotFoundError") return null;
      throw err;
    }
  };

  const resolveWordTemplatePath = (locale) => WORD_TEMPLATE_BY_LOCALE[getLocaleBase(locale)] || WORD_TEMPLATE_BY_LOCALE.de;

  const fetchBundledTemplateBytes = async (relativePath) => {
    const parts = String(relativePath || "").split("/").map((part) => part.trim()).filter(Boolean);
    const sourceUrl = new URL(`../${parts.join("/")}`, window.location.href).toString();
    const response = await fetch(sourceUrl, { cache: "no-store" });
    if (!response.ok) {
      throw new Error(`Missing Word template: ${relativePath}`);
    }
    return new Uint8Array(await response.arrayBuffer());
  };

  const resolveWordTemplateFile = async (projectHandle, relativePath, notify = () => {}) => {
    const projectFile = await tryReadProjectFile(projectHandle, relativePath);
    if (projectFile) {
      notify(`Word export: using project template ${relativePath}`);
      return projectFile;
    }

    notify(`Word export: project template missing, trying bundled template ${relativePath}`);
    const bundledBytes = await fetchBundledTemplateBytes(relativePath);
    const fileName = String(relativePath || "").split("/").filter(Boolean).pop() || "template.docx";

    try {
      const templatesDir = await getNestedDirectory(projectHandle, ["templates"], { create: true });
      await writeFileHandle(templatesDir, fileName, bundledBytes);
      const copiedFile = await tryReadProjectFile(projectHandle, relativePath);
      if (copiedFile) {
        notify(`Word export: copied bundled template to project templates and using it`);
        return copiedFile;
      }
    } catch (err) {
      notify(`Word export: bundled template copy failed (${err.message || err}); using bundled template for this run`);
    }

    notify(`Word export: using bundled template for this run`);
    return new Blob(
      [bundledBytes],
      { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
    );
  };

  const blobToUint8 = async (blob) => new Uint8Array(await blob.arrayBuffer());

  const getImageDimensions = async (blob) => {
    const bitmap = await createImageBitmap(blob);
    const dimensions = { width: bitmap.width, height: bitmap.height };
    bitmap.close();
    return dimensions;
  };

  const extractSectionTextWidthEmu = (documentXml) => {
    const source = String(documentXml || "");
    if (!source) return 0;
    const sectionMatches = [...source.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)];
    if (!sectionMatches.length) return 0;
    const sectPr = sectionMatches[sectionMatches.length - 1][0];
    const pageSizeTag = sectPr.match(/<w:pgSz\b[^>]*\/>/)?.[0] || "";
    const pageMarginTag = sectPr.match(/<w:pgMar\b[^>]*\/>/)?.[0] || "";

    const readTwips = (tagXml, attrName, fallback = 0) => {
      const regex = new RegExp(`\\bw:${attrName}="(\\d+)"`);
      const raw = tagXml.match(regex)?.[1];
      const value = Number(raw);
      return Number.isFinite(value) ? value : fallback;
    };

    const pageWidthTwips = readTwips(pageSizeTag, "w", 0);
    const marginLeftTwips = readTwips(pageMarginTag, "left", 0);
    const marginRightTwips = readTwips(pageMarginTag, "right", 0);
    const gutterTwips = readTwips(pageMarginTag, "gutter", 0);
    const textWidthTwips = pageWidthTwips - marginLeftTwips - marginRightTwips - gutterTwips;
    if (!(textWidthTwips > 0)) return 0;
    // 1 twip = 635 EMU.
    return Math.round(textWidthTwips * 635);
  };

  const resizeImage = async (blob, maxLongSide) => {
    const bitmap = await createImageBitmap(blob);
    const longSide = Math.max(bitmap.width, bitmap.height);
    const scale = longSide > maxLongSide ? (maxLongSide / longSide) : 1;
    const width = Math.max(1, Math.round(bitmap.width * scale));
    const height = Math.max(1, Math.round(bitmap.height * scale));
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext("2d");
    ctx.drawImage(bitmap, 0, 0, width, height);
    bitmap.close();
    const outputBlob = await new Promise((resolve) => {
      canvas.toBlob((result) => resolve(result), "image/png", 0.92);
    });
    if (!outputBlob) throw new Error("Failed to resize image");
    return outputBlob;
  };

  const isLikelyLockedFileError = (err) => {
    const errorName = String(err?.name || "");
    if (errorName === "NoModificationAllowedError") return true;
    const message = String(err?.message || err || "").toLowerCase();
    return [
      "used by another process",
      "being used by another process",
      "cannot access the file",
      "currently in use",
      "file is locked",
      "resource busy",
    ].some((fragment) => message.includes(fragment));
  };

  const writeFileHandle = async (dirHandle, name, data, label = name) => {
    try {
      const handle = await dirHandle.getFileHandle(name, { create: true });
      const writable = await handle.createWritable();
      await writable.write(data);
      await writable.close();
      return handle;
    } catch (err) {
      if (isLikelyLockedFileError(err)) {
        throw new Error(`Could not write '${label}'. Close the file if it is open in Word, then try again.`);
      }
      throw err;
    }
  };

  const pickLogoFile = async () => {
    if (!window.showOpenFilePicker) throw new Error("File picker unavailable in this browser.");
    const handles = await window.showOpenFilePicker({
      multiple: false,
      excludeAcceptAllOption: false,
      types: [
        {
          description: "Images",
          accept: {
            "image/*": [".png", ".jpg", ".jpeg", ".webp", ".bmp"],
          },
        },
      ],
    });
    if (!handles || !handles.length) throw new Error("No file selected.");
    return handles[0].getFile();
  };

  const prepareLogosForProject = async ({ projectHandle, meta = {} }) => {
    if (!projectHandle) throw new Error("Project folder not selected.");
    const source = await pickLogoFile();
    const largeBlob = await resizeImage(source, 1600);
    const smallBlob = await resizeImage(source, 480);

    const outputs = await getOutputsDirectory(projectHandle);
    await writeFileHandle(outputs, "logo-large.png", largeBlob);
    await writeFileHandle(outputs, "logo-small.png", smallBlob);

    meta.logoLargePath = "outputs/logo-large.png";
    meta.logoSmallPath = "outputs/logo-small.png";

    return {
      logoLargePath: meta.logoLargePath,
      logoSmallPath: meta.logoSmallPath,
    };
  };

  const drawSpiderPng = async (spiderData, companyLabel = "Company", project = null) => {
    const stateHelpers = window.AutoBerichtState || {};
    const spiderChart = window.AutoBerichtSpiderChart || {};
    if (typeof spiderChart.drawToBlob !== "function") {
      throw new Error("Spider chart helper unavailable.");
    }
    const formatChapterLabel = typeof stateHelpers.formatChapterLabel === "function"
      ? stateHelpers.formatChapterLabel
      : null;
    const locale = String(project?.meta?.locale || "de-CH");
    const chapters = Array.isArray(project?.chapters) ? project.chapters : [];
    const chapterById = new Map(chapters.map((chapter) => [String(chapter?.id || ""), chapter]));
    const rows = Array.isArray(spiderData?.effective?.chapters_1_11) ? spiderData.effective.chapters_1_11 : [];
    const asa = project?.asaV2?.version === 2;
    const displayRows = rows.filter(row => !asa || Number(row.id) <= 10).map((row) => {
      const id = String(row?.id || "");
      const chapter = chapterById.get(id);
      const displayLabel = chapter && formatChapterLabel
        ? formatChapterLabel(chapter, locale)
        : String(row?.label || row?.id || "");
      return {
        ...row,
        displayLabel,
      };
    });
    return spiderChart.drawToBlob(displayRows, {
      v2: asa,
      width: 760,
      height: 500,
      dpr: 2,
      companyLabel,
      suvaLabel: "Suva",
      type: "image/png",
      quality: 0.95,
    });
  };

  const formatDate = (iso) => {
    const raw = String(iso || "");
    if (!raw) {
      const now = new Date();
      return `${String(now.getDate()).padStart(2, "0")}.${String(now.getMonth() + 1).padStart(2, "0")}.${now.getFullYear()}`;
    }
    const y = raw.slice(0, 4);
    const m = raw.slice(5, 7);
    const d = raw.slice(8, 10);
    if (!/^\d{4}$/.test(y) || !/^\d{2}$/.test(m) || !/^\d{2}$/.test(d)) return raw;
    return `${d}.${m}.${y}`;
  };

  // The original Word layout also serves the longer legacy questionnaire.
  // Omit only the optional chapter blocks and their cached contents entries.
  const tenChapterLayout = (xml, locale, includeObservations) => {
    const paragraphs = [...xml.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)];
    const removed = new Set();
    const anchors = new Set();
    for (let n = 11; n <= 14; n++) {
      const thermo = paragraphs.findIndex(([p]) => hasMarker(p, "THERMO" + n + "$$"));
      if (thermo < 0) continue;
      const end = paragraphs.findIndex(([p],i) => i > thermo && hasMarker(p, "CHAPTER" + n + "$$"));
      if (end < 0) throw new Error("Missing Word chapter marker " + n);
      let start = thermo;
      if (/<w:pStyle w:val="Heading1"/.test(paragraphs[start-1]?.[0])) start--;
      if (/<w:br w:type="page"/.test(paragraphs[start-1]?.[0])) start--;
      for (let index = start; index <= end; index++) {
        const [p] = paragraphs[index];
        for (const match of p.matchAll(/<w:bookmarkStart\b[^>]*w:name="([^"]+)"/g)) anchors.add(match[1]);
        removed.add(index);
      }
    }
    // 4.8 remains the storage key, independent of the printed heading.
    const fourth = paragraphs.findIndex(([p]) => hasMarker(p, "CHAPTER4$$"));
    const observations = paragraphs.findIndex(([p]) => hasMarker(p, "CHAPTER4.8$$"));
    const observationTitle = paragraphs.findIndex(([p], i) => i > fourth && i < observations
      && p.includes('<w:pStyle w:val="Heading2"/>'));
    let index = 0;
    return xml.replace(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g, p => {
      const current = index++;
      if (removed.has(current)) return "";
      if (fourth >= 0 && current > fourth && current < observations) {
        if (!includeObservations) return "";
        if (current === observationTitle) {
          const title = getLocaleBase(locale) === "fr" ? "Observations" : "Beobachtungen";
          return '<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:pageBreakBefore/>'
            + '<w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="0" w:hanging="0"/>'
            + '</w:pPr><w:r><w:t>' + title + '</w:t></w:r></w:p>';
        }
      }
      const anchor = p.match(/w:anchor="([^"]+)"/)?.[1];
      if (anchors.has(anchor) && /<w:pStyle w:val="TOC\d+"/.test(p)) return "";
      return p;
    });
  };

  const buildAssessmentChapter = (chapter, locale) =>
    window.AutoBerichtReportV2.sections(chapter,locale).map(part =>
      paragraphXml(part.title, { bold: true, sectionHeading: true })
      + (part.lines.map(line => multiParagraphXml(line)).join("") || paragraphXml(""))
    ).join("");

  const exportReportDocx = async ({
    project,
    projectHandle,
    spiderOverrides = {},
    computeSpider,
    compareIdSegments,
    toText,
    notify = () => {},
  }) => {
    if (!projectHandle) throw new Error("Project folder not selected.");
    const asa = project?.asaV2?.version === 2;
    const format = asa ? window.AutoBerichtReportV2.reportFormat(project) : "";
    if (asa) project = { ...project, meta: window.AutoBerichtReportV2.reportMeta(project) };
    const templatePath = resolveWordTemplatePath(project?.meta?.locale || "de-CH");
    const templateFile = await resolveWordTemplateFile(projectHandle, templatePath, notify);
    const entries = await unzipAllEntries(await templateFile.arrayBuffer());
    const map = new Map(entries.map((entry) => [entry.name, entry]));

    const getText = (name) => {
      const entry = map.get(name);
      return entry ? textDecoder.decode(entry.data) : "";
    };

    const setText = (name, xml) => {
      map.set(name, {
        name,
        data: textEncoder.encode(xml),
        flags: map.get(name)?.flags || 0,
      });
    };

    let documentXml = getText("word/document.xml");
    if (!documentXml) throw new Error("Template missing word/document.xml");

    let observations = "";
    if (asa) {
      const chapter = project.chapters.find(ch => ch.id === "4.8");
      if (chapter) observations = buildChapterTableXml(chapter, toText, project.meta.locale, true);
      documentXml = tenChapterLayout(documentXml, project.meta.locale, !!observations)
        .replace('TOC \\o "1-1"', 'TOC \\o "1-2"')
        .replace("in der Muster AG", "bei der COMPANY$$")
        .replace("notwendig.).", "notwendig.)")
        .replace("dans la Muster AG", "chez COMPANY$$");
    }
    const markerMap = {
      "NAME$$": project?.meta?.projectName || project?.meta?.company || "",
      "COMPANY$$": project?.meta?.company || "",
      "COMPANY_ID$$": project?.meta?.companyId || "",
      "ADDRESS$$": buildAddressLine(project?.meta || {}),
      "AUTHOR$$": project?.meta?.author || project?.meta?.moderator || "",
      "MOD$$": project?.meta?.moderator || "",
      "CO$$": project?.meta?.coModerator || "",
      "DATE$$": formatDate(project?.meta?.createdAt),
    };

    documentXml = replaceTextMarkers(documentXml, markerMap);

    const headerParts = ["word/header1.xml", "word/header2.xml"];
    headerParts.forEach((part) => {
      const xml = getText(part);
      if (!xml) return;
      setText(part, replaceTextMarkers(xml, markerMap));
    });

    const chapters = [...(project?.chapters || [])].sort((a, b) => {
      if (typeof compareIdSegments === "function") return compareIdSegments(a?.id, b?.id);
      return String(a?.id || "").localeCompare(String(b?.id || ""), "de", { numeric: true });
    });
    const chapter0ListNumId = findUpperLetterNumId(getText("word/numbering.xml"));
    const chapter0 = chapters.find((chapter) => String(chapter?.id || "") === "0");
    const frontMatterText = String(chapter0?.meta?.frontMatterText || "").trim();
    // Templates from before August 2026 have no front-matter marker; the
    // customer context is then skipped and the rest of the export continues.
    const frontMatterPatch = replaceParagraphMarker(
      documentXml,
      "CHAPTER0_FRONT_MATTER$$",
      frontMatterText ? multiParagraphXml(frontMatterText) : "",
    );
    if (frontMatterPatch.replaced) {
      documentXml = frontMatterPatch.xml;
    } else if (frontMatterText) {
      notify("Word export: template has no CHAPTER0_FRONT_MATTER$$ marker; customer context was skipped");
    }

    chapters.forEach((chapter) => {
      const marker = `CHAPTER${chapter.id}$$`;
      let replacement = "";
      if (String(chapter.id) === "0") {
        replacement = buildChapter0Xml(chapter, toText, { numId: chapter0ListNumId });
      } else if (asa && chapter.id === "4.8") {
        replacement = observations;
      } else if (format === "B" && /^(?:[1-9]|10)$/.test(chapter.id)) {
        replacement = buildAssessmentChapter(chapter, project.meta.locale);
      } else {
        // Keep one explicit spacer paragraph before floating chapter tables.
        // This mirrors the manual "space + paragraph break" workaround in templates.
        replacement = `${paragraphXml(" ")}${buildChapterTableXml(chapter, toText, project?.meta?.locale || "de-CH", asa)}`;
      }
      const patched = replaceParagraphMarker(documentXml, marker, replacement);
      if (!patched.replaced) {
        notify(`Word export: template has no ${marker} marker; chapter ${chapter.id} was skipped`);
        return;
      }
      documentXml = patched.xml;
    });
    // Markers for chapters this project does not have are removed so no
    // placeholder text reaches the customer document.
    const unresolvedMarkers = new Set(documentXml.match(/CHAPTER(?:0_FRONT_MATTER|[0-9.]+)\$\$/g) || []);
    unresolvedMarkers.forEach((marker) => {
      const patched = replaceParagraphMarker(documentXml, marker, "");
      if (patched.replaced) documentXml = patched.xml;
      notify(`Word export: template marker ${marker} has no matching chapter in this project; it was removed`);
    });

    let contentTypes = getText("[Content_Types].xml");

    const relPartFor = (xmlPart) => {
      if (xmlPart === "word/document.xml") return "word/_rels/document.xml.rels";
      if (xmlPart === "word/header1.xml") return "word/_rels/header1.xml.rels";
      if (xmlPart === "word/header2.xml") return "word/_rels/header2.xml.rels";
      return "";
    };

    const insertImageAtMarker = async ({
      xmlPart,
      marker,
      imageFile,
      mediaName,
      cmHeight,
      fitToTextWidth = false,
      align = "",
    }) => {
      if (!imageFile) return false;
      const xml = xmlPart === "word/document.xml" ? documentXml : getText(xmlPart);
      if (!xml || !hasMarker(xml, marker)) return false;

      const relPart = relPartFor(xmlPart);
      let relsXml = getText(relPart);
      if (!relsXml) return false;

      const imageBytes = await blobToUint8(imageFile);
      map.set(`word/media/${mediaName}`, {
        name: `word/media/${mediaName}`,
        data: imageBytes,
        flags: 0,
      });

      const dimensions = await getImageDimensions(imageFile);
      let targetWidth = 0;
      let targetHeight = 0;

      if (fitToTextWidth && xmlPart === "word/document.xml") {
        const textWidth = extractSectionTextWidthEmu(xml);
        if (textWidth > 0) {
          targetWidth = textWidth;
          targetHeight = Math.round((textWidth * dimensions.height) / Math.max(1, dimensions.width));
        }
      }

      if (!(targetWidth > 0 && targetHeight > 0)) {
        const fallbackHeight = emuFromCm(cmHeight);
        targetHeight = fallbackHeight;
        targetWidth = Math.round((targetHeight * dimensions.width) / Math.max(1, dimensions.height));
      }

      const relId = getNextRelId(relsXml);
      relsXml = appendRelationship(relsXml, relId, `media/${mediaName}`);
      setText(relPart, relsXml);

      const drawing = drawingXml(relId, mediaName, targetWidth, targetHeight, align);
      const patched = replaceParagraphMarker(xml, marker, drawing);
      if (!patched.replaced) return false;
      if (xmlPart === "word/document.xml") {
        documentXml = patched.xml;
      } else {
        setText(xmlPart, patched.xml);
      }
      return true;
    };

    const insertChapterThermos = (spiderData) => {
      const scoreMap = buildThermoScoreMap(spiderData);
      if (!scoreMap.size) return;
      const chapterIds = new Set();
      [...(project?.chapters || [])]
        .map((chapter) => String(chapter?.id || "").trim())
        .forEach((id) => {
          if (!/^\d+$/.test(id)) return;
          if (id === "0") return;
          chapterIds.add(id);
        });
      scoreMap.forEach((_, id) => {
        const chapterId = String(id || "").trim();
        if (!/^\d+$/.test(chapterId)) return;
        if (chapterId === "0") return;
        chapterIds.add(chapterId);
      });
      const locale = String(project?.meta?.locale || "de-CH");
      const company = String(project?.meta?.company || "").trim() || "Company";

      chapterIds.forEach((chapterId) => {
        const score = resolveThermoScore(scoreMap, chapterId);
        const thermoXml = buildThermoTableXml({
          companyValue: score.company,
          consultantValue: score.consultant,
          locale,
          companyName: company,
        });
        thermoMarkersForChapter(chapterId).forEach((marker) => {
          if (!hasMarker(documentXml, marker)) return;
          const patched = replaceAllParagraphMarkers(documentXml, marker, thermoXml);
          if (patched.count > 0) {
            documentXml = patched.xml;
          }
        });
      });
    };

    const logoLargeFile = await tryReadProjectFile(projectHandle, project?.meta?.logoLargePath || "outputs/logo-large.png");
    const logoSmallFile = await tryReadProjectFile(projectHandle, project?.meta?.logoSmallPath || "outputs/logo-small.png");

    if (logoLargeFile) {
      await insertImageAtMarker({
        xmlPart: "word/document.xml",
        marker: "LOGO_BIG$$",
        imageFile: logoLargeFile,
        mediaName: "autobericht_logo_large.png",
        cmHeight: 3,
        align: "center",
      });
    }

    if (logoSmallFile) {
      await insertImageAtMarker({
        xmlPart: "word/header1.xml",
        marker: "LOGO_SMALL$$",
        imageFile: logoSmallFile,
        mediaName: "autobericht_logo_small.png",
        cmHeight: 0.8,
      });
      await insertImageAtMarker({
        xmlPart: "word/header2.xml",
        marker: "LOGO_SMALL$$",
        imageFile: logoSmallFile,
        mediaName: "autobericht_logo_small.png",
        cmHeight: 0.8,
      });
    }

    // Keep the header table cells and the cover spacing when the project has no logo.
    if (!logoLargeFile) documentXml = replaceParagraphMarker(documentXml, "LOGO_BIG$$", "<w:p/>").xml;
    if (!logoSmallFile) {
      for (const part of headerParts) {
        const xml = getText(part);
        if (xml) setText(part, replaceParagraphMarker(xml, "LOGO_SMALL$$", "<w:p/>").xml);
      }
    }

    // The spider picture and thermo bars are best effort: a failure is reported
    // in the export notice but must not block the report itself.
    try {
      if (typeof computeSpider !== "function") throw new Error("spider computation is unavailable");
      const spiderData = await computeSpider({
        project,
        overrides: spiderOverrides || {},
        dirHandle: projectHandle,
      });
      insertChapterThermos(spiderData);
      const spiderBlob = await drawSpiderPng(
        spiderData,
        String(project?.meta?.company || "").trim() || "Company",
        project,
      );
      const spiderInserted = await insertImageAtMarker({
        xmlPart: "word/document.xml",
        marker: "SPIDER$$",
        imageFile: spiderBlob,
        mediaName: "autobericht_spider.png",
        fitToTextWidth: true,
        cmHeight: 10.0,
        align: "center",
      });
      if (!spiderInserted) notify("Word export: template has no SPIDER$$ marker; spider picture was skipped");
    } catch (err) {
      notify(`Word export: spider picture skipped (${err.message || err})`);
    }
    // Whatever was skipped above must not reach the customer as placeholder text.
    const spiderLeftover = replaceParagraphMarker(documentXml, "SPIDER$$", "");
    if (spiderLeftover.replaced) documentXml = spiderLeftover.xml;
    const thermoLeftovers = new Set(documentXml.match(/THERMO[0-9A-Za-z_.]*\$\$/g) || []);
    thermoLeftovers.forEach((marker) => {
      const patched = replaceAllParagraphMarkers(documentXml, marker, "");
      if (patched.count > 0) documentXml = patched.xml;
    });

    setText("word/document.xml", documentXml);
    const settingsXml = getText("word/settings.xml");
    if (settingsXml) {
      setText("word/settings.xml", ensureUpdateFieldsOnOpen(settingsXml));
    }
    if (contentTypes) {
      contentTypes = ensurePngContentType(contentTypes);
      setText("[Content_Types].xml", contentTypes);
    }

    const outputBytes = buildZipStore(Array.from(map.values()));
    const outputs = await getOutputsDirectory(projectHandle);
    const now = new Date();
    const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
    const companySlug = toFileSafeSlug(project?.meta?.company || project?.meta?.projectName || "", "Company");
    const outputName = `${stamp}-${companySlug}-Bericht-Ist-Aufnahme${format ? "-" + format : ""}.docx`;
    await writeFileHandle(outputs, outputName, outputBytes, `outputs/${outputName}`);

    return {
      savedAs: `outputs/${outputName}`,
    };
  };

  window.AutoBerichtWordExport = {
    prepareLogosForProject,
    exportReportDocx,
  };
})();
