/* Shared parsing for imported self-assessment workbooks. */
(() => {
  const normalizeId = (raw) => String(raw || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "")
    .replace(/\.+$/g, "");

  const normalizeToken = (value) => String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");

  // Prefer the sheet named like the Suva workbook; otherwise the first sheet.
  const findAssessmentSheetName = (sheetNames) => {
    const names = Array.isArray(sheetNames) ? sheetNames : [];
    const match = names.find((name) => {
      const token = normalizeToken(name);
      return token.includes("selbstbeurteilung")
        || token.includes("autoevaluation")
        || token.includes("autovalutazione");
    });
    return match || names[0] || "";
  };

  const HEADER_ALIASES = {
    id: ["nr", "n", "no", "numero", "number", "id", "nrsb"],
    question: ["frage", "question", "domanda"],
    yes: ["ja", "oui", "si", "yes"],
    no: ["nein", "non", "no"],
    comment: ["bemerk", "remarque", "osserv", "comment"],
    evidence: ["nachweis", "beleg", "evidence", "document", "preuve"],
  };

  // Column layout of the Suva workbook, used when no header row is recognized.
  const DEFAULT_COLUMNS = { id: 0, question: 2, yes: 3, no: 4, comment: 5, evidence: -1 };

  const findColumn = (header, aliases, exact = false, excluded = new Set()) => {
    // SheetJS preserves blank and merged Excel cells as sparse array slots.
    // Array#map preserves those holes while Array#findIndex visits them as
    // undefined, so normalize every slot through Array.from first.
    const tokens = Array.from(Array.isArray(header) ? header : [], normalizeToken);
    return tokens.findIndex((token, index) => !excluded.has(index) && aliases.some((alias) => (
      exact ? token === alias : token === alias || token.includes(alias)
    )));
  };

  const isMarked = (value, words) => {
    if (value === true || value === 1) return true;
    const token = normalizeToken(value);
    return token === "x" || token === "1" || token === "true" || words.includes(token);
  };

  const parseRows = (rows) => {
    if (!Array.isArray(rows)) throw new Error("Self-assessment sheet could not be read.");
    let headerRowIndex = -1;
    let columns = null;
    for (let index = 0; index < rows.length; index += 1) {
      const header = Array.isArray(rows[index]) ? rows[index] : [];
      const idColumn = findColumn(header, HEADER_ALIASES.id, true);
      const yesColumn = findColumn(header, HEADER_ALIASES.yes, true, new Set([idColumn]));
      const candidate = {
        id: idColumn,
        yes: yesColumn,
        no: findColumn(header, HEADER_ALIASES.no, true, new Set([idColumn, yesColumn])),
        question: findColumn(header, HEADER_ALIASES.question),
        comment: findColumn(header, HEADER_ALIASES.comment),
        evidence: findColumn(header, HEADER_ALIASES.evidence),
      };
      if (candidate.id >= 0 && candidate.yes >= 0 && candidate.no >= 0) {
        headerRowIndex = index;
        columns = candidate;
        break;
      }
    }
    if (!columns) columns = { ...DEFAULT_COLUMNS };

    const structuralIds = new Set();
    const entries = new Map();
    rows.slice(headerRowIndex + 1).forEach((row) => {
      if (!Array.isArray(row)) return;
      const originalId = String(row[columns.id] || "").trim();
      const id = normalizeId(originalId);
      if (!/^[0-9]/.test(id)) return;
      structuralIds.add(id);
      const yes = isMarked(row[columns.yes], ["ja", "oui", "si", "yes"]);
      const no = isMarked(row[columns.no], ["nein", "non", "no"]);
      // A row marked both Ja and Nein counts as Nein.
      const answer = no ? 0 : (yes ? 1 : null);
      const question = columns.question >= 0 ? String(row[columns.question] || "").trim() : "";
      const comment = columns.comment >= 0 ? String(row[columns.comment] || "").trim() : "";
      const evidence = columns.evidence >= 0 ? String(row[columns.evidence] || "").trim() : "";
      if (answer == null && !comment && !evidence) return;
      // A repeated ID keeps the later row, as the April importer did.
      entries.set(id, { id, originalId, question, answer, comment, evidence });
    });
    if (!structuralIds.size) throw new Error("Self-assessment sheet contains no numbered items.");
    if (!entries.size) throw new Error("Self-assessment sheet contains no answers, comments, or evidence to import.");
    return {
      headerRowIndex,
      columns,
      structuralIds: Array.from(structuralIds),
      entries: Array.from(entries.values()),
    };
  };

  window.AutoBerichtSelfAssessment = {
    normalizeId,
    findAssessmentSheetName,
    parseRows,
  };
})();

/* The assessment catalog belongs to the imported workbook and the project sidecar. */
(() => {
  const workbookRoles = new WeakMap();
  const companyReturns = new WeakSet();
  const questionIdPattern = /^IS-(\d{2})\.(\d{2})$/i;
  const text = (value) => value == null ? "" : String(value);
  const token = (value) => text(value).normalize("NFKD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/[^a-z0-9]/g, "");
  const chapterId = (value) => Number(/^\s*(\d{1,2})(?:\s|\.|$)/.exec(text(value))?.[1]) || null;
  const stableId = (value) => text(value).trim().toUpperCase();
  const idsIn = (value) => Array.from(new Set((text(value).match(/\bIS-\d{2}\.\d{2}\b/gi) || []).map(stableId)));
  const codesIn = (value) => Array.from(new Set(text(value).toUpperCase().match(/\b\d{1,2}[A-Z]\b/g) || []));
  const empty = (value) => value == null || value === "" || (Array.isArray(value) && !value.length);

  function firmAnswer(value) {
    if (value == null || text(value).trim() === "") return null;
    const answer = { ja: "yes", oui: "yes", nein: "no", non: "no", "n/a": "na" }[text(value).trim().toLowerCase()];
    if (!["yes", "no", "na"].includes(answer)) throw new Error("Ja / Nein / N/A · Oui / Non / N/A");
    return answer;
  }

  function ratio(value, isOverride = false) {
    const input = text(value).trim();
    if (!input) return null;
    if (!isOverride && input.toUpperCase() === "N/A") return "na";
    const match = /^([+-]?\d+(?:[.,]\d+)?)\s*(%)?$/.exec(input);
    const number = match ? Number(match[1].replace(",", ".")) / (match[2] ? 100 : 1) : NaN;
    const valid = Number.isFinite(number) && number >= 0 && number <= 1
      && (isOverride || [0, 0.25, 0.5, 0.75, 1].includes(number));
    if (!valid) throw new Error(isOverride ? "0–100 %" : "0 / 25 / 50 / 75 / 100 % / N/A");
    return number;
  }

  // Locate tables by their headers. Workbook authors can rename or rearrange tabs,
  // and lists can begin below different numbers of explanatory rows.
  function tableRole(row) {
    const [a, b, , d, , f] = Array.from(row, token);
    if (/^(fragenr|nodequestion|ndequestion)$/.test(a) && ["antwort", "reponse"].includes(d)) return "firm";
    if (["bewertungsuva", "evaluationsuva"].includes(f)) return "suva";
    if (["ekasnr6074", "nocfst6074", "ncfst6074"].includes(d)) return "mapping";
    if (a === "code" && ["kapitel", "chapitre"].includes(b)) return "attachments";
    if (["kapitel", "chapitre"].includes(a) && ["thema", "theme"].includes(b)) return "adjust";
    if (["kapitel", "chapitre"].includes(a) && ["massnahmenvorschlage", "mesuresproposees"].includes(f)) return "report";
    if (["betriebsangabe", "rubrique"].includes(a) && ["angabenderfirma", "donneesdelentreprise"].includes(b)) return "company";
    if (["kapitelv14", "chapitrev14"].includes(a) && ["v14nr", "nov14", "nv14"].includes(b)) return "v14";
    return null;
  }

  function readTables(workbook, xlsx) {
    const tables = {};
    const date1904 = !!workbook.Workbook?.WBProps?.date1904;
    for (const name of workbook.SheetNames) {
      const sheet = workbook.Sheets[name];
      if (!sheet?.["!ref"]) continue;
      const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, blankrows: true, raw: true, range: 0 });
      for (const [header, row] of rows.entries()) {
        const role = tableRole(row);
        if (!role) continue;
        if (tables[role]) throw new Error(`Duplicate worksheet role: ${tables[role].name} / ${name}`);
        const cell = (r, c) => sheet[xlsx.utils.encode_cell({ r, c })];
        const display = (r, c) => {
          const entry = cell(r, c);
          if (!entry || entry.v == null) return "";
          let date = null;
          if (entry.t === "d") {
            const v = entry.v;
            date = { y: v.getFullYear(), m: v.getMonth() + 1, d: v.getDate() };
          } else if (entry.t === "n" && entry.z && xlsx.SSF.is_date(entry.z)) {
            date = xlsx.SSF.parse_date_code(entry.v, { date1904 });
          }
          if (date) return [date.y, date.m, date.d].map((n, i) => String(n).padStart(i ? 2 : 4, "0")).join("-");
          return text(entry.v);
        };
        tables[role] = { role, name, rows, header, cell, display };
        break;
      }
    }
    return tables;
  }

  function input(table, row, col, convert) {
    try { return convert(table.rows[row][col]); }
    catch (err) { throw new Error(`${table.name} · ${String.fromCharCode(65 + col)}${row + 1}: ${err.message}`); }
  }

  function eachQuestion(table, callback) {
    if (!table) return;
    const seen = new Set();
    table.rows.forEach((row, index) => {
      if (index <= table.header) return;
      const id = stableId(row[0]);
      if (!questionIdPattern.test(id)) {
        if (/^IS-/i.test(id)) throw new Error(`${table.name}!A${index + 1}: ${id}`);
        return;
      }
      if (seen.has(id)) throw new Error(`${table.name}!A${index + 1}: duplicate ID ${id}`);
      seen.add(id);
      callback(row, index, id);
    });
  }

  function parseWorkbook(workbook, xlsx = window.XLSX) {
    const tables = readTables(workbook, xlsx);
    const firm = tables.firm;
    if (!firm) {
      if (tables.suva && tables.adjust) throw new Error("Fragen Firma / Questions entreprise: missing question table");
      return null;
    }
    const data = {
      version: 2, language: token(firm.rows[firm.header][3]) === "reponse" ? "fr" : "de",
      questions: [], chapters: [], attachments: [], company: [], actions: [], v14: [],
    };
    const questionsById = new Map();
    const chaptersById = new Map();
    const getChapter = (id) => {
      if (!chaptersById.has(id)) chaptersById.set(id, {
        id, title: "", override: null, overrideReason: "", findings: "", measures: [], owner: "", due: "",
      });
      return chaptersById.get(id);
    };
    eachQuestion(firm, (row, index, id) => {
      const chapter = Number(questionIdPattern.exec(id)[1]);
      if (chapter < 1 || chapter > 13 || (row[1] != null && chapterId(row[1]) !== chapter)) {
        throw new Error(`${firm.name}!B${index + 1}: ${id} / ${text(row[1])}`);
      }
      if (!text(row[2]).trim()) throw new Error(`${firm.name}!C${index + 1}: ${id}`);
      const question = {
        id, chapter, text: text(row[2]), kind: id === "IS-02.15" ? "context" : "question",
        firm: input(firm, index, 3, firmAnswer), firmNote: firm.display(index, 4),
        suva: null, suvaNote: "", recommendation: "",
        help: (firm.cell(index, 2)?.c || []).map((comment) => text(comment.t)).join("\n"),
        attachmentCodes: codesIn(row[5]), ekasId: "", classification: "", fk: "", culture: "", mappingNote: "",
      };
      questionsById.set(id, question);
      data.questions.push(question);
      getChapter(chapter);
    });
    if (!data.questions.length) throw new Error(`${firm.name}: no IS question IDs`);

    const joinQuestions = (table, callback) => eachQuestion(table, (row, i, id) => {
      const q = questionsById.get(id);
      if (!q) throw new Error(`${table.name}!A${i + 1}: ${id} missing in ${firm.name}`);
      callback(q, row, i);
    });
    joinQuestions(tables.suva, (q, row, i) => {
      q.suva = input(tables.suva, i, 5, ratio);
      q.suvaNote = tables.suva.display(i, 6);
      q.recommendation = tables.suva.display(i, 7);
    });
    joinQuestions(tables.mapping, (q, row) => {
      [q.ekasId, q.classification, q.fk, q.culture, q.mappingNote] = [3, 4, 5, 6, 7].map((i) => text(row[i]));
      getChapter(q.chapter).title ||= text(row[1]).replace(/^\s*\d+[.\s]+/, "");
    });
    if (tables.attachments) {
      const a = tables.attachments;
      a.rows.slice(a.header + 1).forEach((row, offset) => {
        const code = stableId(row[0]);
        if (!/^\d{1,2}[A-Z]$/.test(code)) return;
        const questionIds = idsIn(row[5]);
        data.attachments.push({
          code, chapter: chapterId(row[1]) || parseInt(code, 10),
          title: text(row[2]), example: text(row[3]), reference: a.display(a.header + 1 + offset, 4), questionIds,
        });
        questionIds.forEach((id) => {
          const question = questionsById.get(id);
          if (question && !question.attachmentCodes.includes(code)) question.attachmentCodes.push(code);
        });
      });
    }
    if (tables.company) {
      const c = tables.company;
      // The three-tab company form displays its list of requested evidence
      // immediately below the basic data. Its code list is a reading aid.
      const end = c.rows.findIndex((row, i) => i > c.header
        && ["anhange", "anhaenge", "annexes"].includes(token(row[0])));
      const compact = end >= 0 && !tables.suva && !tables.mapping && !tables.attachments
        && c.rows.slice(end + 1).some(row => token(row[0]) === "code");
      if (compact) companyReturns.add(data);
      const limit = compact ? end : c.rows.length;
      for (let i = c.header + 1; i < limit; i += 1) {
        const row = c.rows[i];
        if (row[0]) data.company.push({ id: i - c.header, label: text(row[0]), value: c.display(i, 1), hint: text(row[2]) });
      }
    }
    if (tables.adjust) {
      const a = tables.adjust;
      a.rows.forEach((row, i) => {
        const c = chaptersById.get(chapterId(row[0]));
        if (i <= a.header || !c) return;
        c.title = text(row[1]);
        c.override = input(a, i, 4, (v) => ratio(v, true));
        c.overrideReason = a.display(i, 6);
      });
    }
    if (tables.report) parseReport(tables.report, data, chaptersById);
    if (tables.v14) {
      const v = tables.v14;
      v.rows.slice(v.header + 1).forEach((row) => {
        if (!row[1]) return;
        const [chapter, id, context, question, usage, reference, current, note] = Array.from({ length: 8 }, (_, i) => text(row[i]));
        data.v14.push({ chapter, id, context, question, usage, reference, current, note, questionIds: idsIn(reference) });
      });
    }
    workbookRoles.set(data, new Set(Object.keys(tables)));
    data.chapters = Array.from(chaptersById.values()).sort((a, b) => a.id - b.id);
    return data;
  }

  function parseReport(table, data, chaptersById) {
    let actionHeader = null;
    for (let i = table.header + 1; i < table.rows.length; i += 1) {
      const row = table.rows[i];
      if (["prioritat", "priorite"].includes(token(row[0]))) {
        actionHeader = i;
        continue;
      }
      if (actionHeader !== null) {
        // The next merged section introduces the computed per-Major table.
        const title = token(row[0]);
        if (title.includes("major") && row.slice(1).every((v) => empty(v) || v === row[0])) break;
        if (!row.some((v) => !empty(v))) continue;
        const [priority, questionId, chapter, checkDate, measure, successCriteria, owner, due] =
          Array.from({ length: 8 }, (_, c) => table.display(i, c));
        data.actions.push({ slot: i - actionHeader, priority, questionId, chapter, checkDate, measure, successCriteria, owner, due });
        continue;
      }
      const chapter = chaptersById.get(chapterId(row[0]));
      if (!chapter) continue;
      chapter.title ||= text(row[0]).replace(/^\s*\d+[.\s]+/, "");
      chapter.findings = table.display(i, 4);
      chapter.measures = text(row[5]).split(/\r?\n/).map((line) => line.trim().replace(/^[•▪●*-]\s*/, "")).filter(Boolean);
      chapter.owner = table.display(i, 6);
      chapter.due = table.display(i, 7);
    }
  }

  function chapterScores(data) {
    return (data?.chapters || []).map((chapter) => {
      const questions = data.questions.filter((q) => q.chapter === chapter.id && q.kind !== "context");
      const firmAnswered = questions.filter((q) => q.firm === "yes" || q.firm === "no").length;
      const firmNA = questions.filter((q) => q.firm === "na").length;
      const scores = questions.map((q) => q.suva).filter((v) => Number.isFinite(v));
      const suvaNA = questions.filter((q) => q.suva === "na").length;
      const suvaCalculated = scores.length ? scores.reduce((sum, v) => sum + v, 0) / scores.length : null;
      return {
        id: chapter.id, title: chapter.title, total: questions.length, firmAnswered, firmNA,
        firmOpen: questions.length - firmNA - firmAnswered, suvaAnswered: scores.length, suvaNA,
        suvaOpen: questions.length - suvaNA - scores.length,
        firm: firmAnswered ? questions.filter((q) => q.firm === "yes").length / firmAnswered : null,
        suvaCalculated, suva: Number.isFinite(chapter.override) ? chapter.override : suvaCalculated,
      };
    });
  }

  function chartProfiles(data) {
    const all = chapterScores(data).filter((c) => c.id >= 1 && c.id <= 13).sort((a, b) => a.id - b.id);
    return { core: all.filter((c) => c.id <= 11), all };
  }

  // Only editable cells need import baselines. Compare the prior workbook to the
  // working project so an explicit local edit (including a clearing or zero)
  // survives another import. Catalog questions and conversation hints always refresh.
  const editableGroups = {
    questions: ["id", ["firm", "firmNote", "suva", "suvaNote", "recommendation", "attachmentCodes", "ekasId", "classification", "fk", "culture", "mappingNote"]],
    chapters: ["id", ["override", "overrideReason", "findings", "measures", "owner", "due"]],
    company: ["id", ["value"]],
    attachments: ["code", ["reference"]],
    actions: ["slot", ["priority", "questionId", "chapter", "checkDate", "measure", "successCriteria", "owner", "due"]],
  };

  function mergeAssessment(previous, incoming, catalog = previous) {
    const result = { ...previous, ...incoming };
    const companyReturn = companyReturns.has(incoming);
    const companyIds = new Map((catalog?.company || []).map(row => [token(row.label), row.id]));
    // A firm may return just its form. An omitted internal sheet represents
    // no source update, including for rows with previously imported ratings.
    const roles = workbookRoles.get(incoming);
    const hasSheet = (role) => !roles || roles.has(role);
    if (!hasSheet("v14") && previous?.v14) result.v14 = previous.v14;
    const questionFields = { suva: "suva", suvaNote: "suva", recommendation: "suva",
      ekasId: "mapping", classification: "mapping", fk: "mapping", culture: "mapping", mappingNote: "mapping" };
    const baselines = {};
    for (const [group, [key, fields]] of Object.entries(editableGroups)) {
      const existing = new Map((previous?.[group] || []).map((item) => [item[key], item]));
      const original = previous?.importBaseline?.[group] || {};
      const omittedSheet = { attachments: "attachments", company: "company", actions: "report" }[group];
      if (previous && omittedSheet && !hasSheet(omittedSheet)) {
        result[group] = (previous[group] || []).map((item) => ({ ...item }));
        baselines[group] = original;
        continue;
      }
      const baseline = {};
      const removed = group === "actions" ? new Set(previous?.removedActionSlots || []) : new Set();
      const rows = [];
      for (const item of incoming[group]) {
        let id = item[key];
        if (companyReturn && group === "company") {
          // A missing rubric shifts every later worksheet row. The localized
          // rubric label identifies the matching field in the full catalog.
          const label = token(item.label);
          id = companyIds.get(label) ?? ("company:" + label);
        }
        if (removed.has(id)) continue;
        const old = existing.get(id);
        existing.delete(id);
        const next = { ...old, ...item, [key]: id };
        if (companyReturn && old && group === "questions") next.help = old.help;
        if (companyReturn && old && group === "company") next.hint = old.hint;
        const before = original[id];
        if (group === "chapters" && !next.title && old?.title) next.title = old.title;
        const imported = {};
        for (const field of fields) {
          let role = group === "questions" ? questionFields[field] : null;
          if (companyReturn && group === "questions" && field === "attachmentCodes") role = "attachments";
          if (group === "chapters") role = ["override", "overrideReason"].includes(field) ? "adjust" : "report";
          if (old && role && !hasSheet(role)) {
            next[field] = old[field];
            if (before && Object.hasOwn(before, field)) imported[field] = before[field];
            continue;
          }
          const value = item[field];
          if (!empty(value)) imported[field] = Array.isArray(value) ? [...value] : value;
          if (old && Object.hasOwn(old, field)) {
            const local = old[field];
            const changed = before
              ? !(empty(local) && empty(before[field])) && JSON.stringify(local) !== JSON.stringify(before[field])
              : !empty(local);
            const blankTranslation = previous.language !== incoming.language && empty(value) && !empty(local);
            if (changed || blankTranslation) next[field] = local;
          }
        }
        baseline[id] = imported;
        rows.push(next);
      }
      for (const [id, old] of existing) {
        if (removed.has(id)) continue;
        // Workbook action slots may be emptied externally. Keep locally created
        // actions and locally edited versions of an externally removed action.
        const before = original[id];
        if (group === "actions" && before && fields.every((field) =>
          (empty(old[field]) && empty(before[field])) || JSON.stringify(old[field]) === JSON.stringify(before[field]))) continue;
        if (before) baseline[id] = before;
        rows.push({ ...old });
      }
      if (companyReturn && group === "company" && previous) {
        const order = new Map(previous.company.map((item, index) => [item.id, index]));
        rows.sort((a, b) => (order.get(a.id) ?? rows.length) - (order.get(b.id) ?? rows.length));
      }
      baselines[group] = baseline;
      result[group] = rows;
    }
    // The editable question owns this relationship. Rebuild its inverse after
    // the merge so evidence views and filters see the same links.
    const byCode = new Map(result.attachments.map((a) => [a.code, a]));
    for (const a of result.attachments) a.questionIds = [];
    for (const q of result.questions) {
      for (const code of q.attachmentCodes || []) byCode.get(code)?.questionIds.push(q.id);
    }
    result.chapters.sort((a, b) => a.id - b.id);
    result.importBaseline = baselines;
    return result;
  }

  async function loadSeed(locale) {
    const language = text(locale).toLowerCase().split(/[-_]/)[0];
    if (!["de", "fr"].includes(language)) return null;
    const path = `../data/seed/asa_v2_${language}.json`;
    const response = await fetch(path);
    if (!response.ok) throw new Error(`${path}: HTTP ${response.status}`);
    const data = await response.json();
    const questions = data?.questions;
    if (data?.version !== 2 || data.language !== language || !Array.isArray(questions) || questions.length !== 125
      || new Set(questions.map((q) => q.id)).size !== 125
      || !questions.every((q) => questionIdPattern.test(q.id) && q.text && q.help && q.chapter === Number(q.id.slice(3, 5)))
      || data.chapters?.length !== 13 || data.attachments?.length !== 21 || !Array.isArray(data.company)
      || !Array.isArray(data.actions) || !Array.isArray(data.v14)) {
      throw new Error(`${path}: invalid ASA v2 catalog`);
    }
    return mergeAssessment(null, data);
  }

  async function applyWorkbook(previous, incoming) {
    if (!companyReturns.has(incoming)) return mergeAssessment(previous, incoming);
    const catalog = previous?.language === incoming.language ? previous : await loadSeed(incoming.language);
    return mergeAssessment(previous || catalog, incoming, catalog);
  }

  window.AutoBerichtAsaV2 = { parseWorkbook, mergeAssessment, applyWorkbook, chapterScores, chartProfiles, loadSeed };
})();
