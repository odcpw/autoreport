/* One continuous ASA questionnaire. The project model is the only editable copy. */
(() => {
  const VIEW_ID = "__assessment_v2__";
  const labels = {
    de: {
      title: "Selbstbeurteilung",
      catalogLanguage: "Sprache des Fragebogens",
      languageHint: "Für einen Sprachwechsel die deutsche oder französische Excel-Datei importieren.",
      import: "Excel-Fragebogen importieren",
      empty: "Importieren Sie die ausgefüllte oder leere ASA-Selbstbeurteilung, um die Fragen gemeinsam zu bearbeiten.",
      evidence: "Betriebsangaben und Anhänge",
      company: "Betriebsangaben",
      inventory: "Anhangverzeichnis",
      location: "Datei, Link oder Ablageort",
      suggested: "Beispiel für einen Beleg",
      jump: "Springen zu",
      choose: "Kapitel wählen",
      chapter: "Kapitel",
      optional: "fakultativ",
      firm: "Firma",
      suva: "Suva",
      yes: "Ja",
      no: "Nein",
      clear: "Zurücksetzen",
      context: "Betriebsangabe",
      detail: "Notizen und Zuordnungen",
      firmNote: "Beispiel oder offener Punkt der Firma",
      suvaNote: "Feststellung und Quelle",
      recommendation: "Empfehlung oder Klärung",
      findingType: "Art der Feststellung",
      neutral: "Ohne Zuordnung",
      positive: "Stärke",
      improvement: "Verbesserungspotenzial",
      observation: "Stichprobe",
      priority: "Priorität der Stichprobe",
      help: "Gesprächshilfe",
      attachments: "Anhang-Codes",
      refs: "Zuordnungen",
      ekasId: "EKAS-Referenz",
      classification: "Einstufung",
      fk: "FK-Index",
      culture: "Dimension der Präventionskultur",
      mappingNote: "Hinweis zur Zuordnung",
      profiles: "Spinnendiagramme",
      adjustment: "Kapitelwerte justieren",
      report: "Bericht bearbeiten",
      exports: "Bericht exportieren",
      firmCalculated: "Firma berechnet",
      suvaCalculated: "Suva berechnet",
      override: "Suva manuell (%)",
      effective: "Suva im Diagramm",
      reason: "Begründung der Justierung",
      overrideHint: "Ohne manuellen Wert gilt die berechnete Suva-Bewertung. Zum Zurücksetzen das Feld leeren.",
      back: "Zum Seitenanfang",
      fieldHint: "Mehrere Codes mit Komma trennen.",
    },
    fr: {
      title: "Autoévaluation",
      catalogLanguage: "Langue du questionnaire",
      languageHint: "Pour changer de langue, importez le fichier Excel allemand ou français.",
      import: "Importer le questionnaire Excel",
      empty: "Importez l’autoévaluation MSST, vierge ou remplie, pour examiner les questions ensemble.",
      evidence: "Entreprise et annexes",
      company: "Données de l’entreprise",
      inventory: "Liste des annexes",
      location: "Fichier, lien ou emplacement",
      suggested: "Exemple de pièce",
      jump: "Aller à",
      choose: "Choisir un chapitre",
      chapter: "Chapitre",
      optional: "facultatif",
      firm: "Entreprise",
      suva: "Suva",
      yes: "Oui",
      no: "Non",
      clear: "Effacer",
      context: "Donnée de l’entreprise",
      detail: "Notes et correspondances",
      firmNote: "Exemple ou point à clarifier dans l’entreprise",
      suvaNote: "Constat et source",
      recommendation: "Recommandation ou point à clarifier",
      findingType: "Type de constat",
      neutral: "Non classé",
      positive: "Point fort",
      improvement: "Piste d’amélioration",
      observation: "Observation sur le terrain",
      priority: "Priorité de l’observation",
      help: "Piste de discussion",
      attachments: "Codes des annexes",
      refs: "Correspondances",
      ekasId: "Référence CFST",
      classification: "Classification",
      fk: "Indice des cadres (FK-Index)",
      culture: "Dimension de la culture de prévention",
      mappingNote: "Précision sur la correspondance",
      profiles: "Diagrammes radar",
      adjustment: "Ajuster les profils par chapitre",
      report: "Modifier le rapport",
      exports: "Exporter le rapport",
      firmCalculated: "Score de l’entreprise",
      suvaCalculated: "Score Suva calculé",
      override: "Ajustement Suva (%)",
      effective: "Suva dans le radar",
      reason: "Motif de l’ajustement",
      overrideHint: "Sans ajustement, le score calculé par la Suva s’applique. Videz la cellule pour le rétablir.",
      back: "Haut de page",
      fieldHint: "Séparer les codes par une virgule.",
    },
  };
  const active = (project) => project?.asaV2?.version === 2;
  const language = (project) => String(project?.asaV2?.language || project?.meta?.locale || "de").toLowerCase().startsWith("fr") ? "fr" : "de";
  const available = (project) => active(project) || !String(project?.meta?.locale || "").toLowerCase().startsWith("it");
  const strings = (project) => labels[language(project)];
  const node = (type, text, className) => {
    const el = document.createElement(type);
    if (text != null) el.textContent = text;
    if (className) el.className = className;
    return el;
  };
  const button = (text, fn, className = "ghost") => {
    const el = node("button", text, className);
    el.type = "button";
    el.addEventListener("click", fn);
    return el;
  };
  const option = (value, text) => {
    const el = node("option", text);
    el.value = value;
    return el;
  };
  const focusTarget = (el) => {
    if (!el) return;
    el.scrollIntoView({ block: "start" });
    el.focus({ preventScroll: true });
  };
  const labelled = (text, control) => {
    const label = node("label", null, "asa-field");
    label.append(node("span", text), control);
    return label;
  };
  const keyValues = (str) => [...new Set(str.split(/[,;\s]+/).map(s => s.trim().toUpperCase()).filter(Boolean))];

  function render(container, ctx, actions) {
    const project = ctx.state.project;
    const assessment = project.asaV2;
    const t = strings(project);
    const page = node("section", null, "asa-page");
    page.lang = language(project) + "-CH";
    container.replaceChildren(page);
    const importButton = button(t.import, actions.importWorkbook);
    importButton.disabled = !ctx.runtime.dirHandle;
    if (!active(project)) {
      page.append(node("p", t.empty), importButton);
      return;
    }

    const locale = page.lang;
    const fmt = new Intl.NumberFormat(locale, { style: "percent", maximumFractionDigits: 1 });
    const pct = (n) => Number.isFinite(n) ? fmt.format(n) : "—";
    const jump = node("select");
    jump.append(option("", t.choose));
    const top = node("div", null, "asa-tools");
    top.tabIndex = -1;
    for (const ch of assessment.chapters) jump.append(option("chapter-" + ch.id, ch.id + " · " + ch.title));
    const targets = new Map();
    const sections = [["evidence", t.evidence], ["profiles", t.profiles], ["adjustment", t.adjustment], ["report", t.report]];
    for (const [id, title] of sections) jump.append(option(id, title));
    jump.addEventListener("change", () => {
      const target = targets.get(jump.value);
      jump.value = "";
      focusTarget(target);
    });
    top.append(labelled(t.jump, jump), button(t.exports, actions.exports), importButton);
    page.append(top);
    const header = (container, id, text, level) => {
      const el = node(level, text);
      el.id = "asa-" + id;
      el.tabIndex = -1;
      targets.set(id, el);
      container.append(el);
      return el;
    };
    let charts;
    const scoreCells = new Map();
    const counters = new Map();
    const refreshScores = () => {
      const scores = window.AutoBerichtAsaV2.chapterScores(assessment);
      for (const score of scores) {
        const counter = counters.get(Number(score.id));
        if (counter) counter.textContent = [t.firm + " " + score.firmAnswered + "/" + score.total,
          t.suva + " " + score.suvaAnswered + "/" + score.total,
          "N/A " + score.firmNA + " / " + score.suvaNA].join(" · ");
        const cells = scoreCells.get(Number(score.id));
        if (!cells) continue;
        cells.company.textContent = pct(score.firm);
        cells.suva.textContent = pct(score.suvaCalculated);
        cells.effective.textContent = pct(score.suva);
      }
      if (charts) window.AutoBerichtAssessmentCharts.render(charts, project);
    };
    const dirty = actions.changed;
    const assess = (question, field, options) => {
      const isFirm = field === "firm";
      const label = isFirm ? t.firm : t.suva;
      const wrap = node("fieldset", null, "asa-rating");
      wrap.dataset.field = field;
      const legend = node("legend", label);
      legend.append(node("span", " · " + question.id, "asa-sr-only"));
      wrap.append(legend);
      const group = node("div", null, "asa-options");
      const values = [];
      const reset = button("×", () => {
        question[field] = null;
        for (const radio of values) radio.checked = false;
        reset.hidden = true;
        dirty();
        refreshScores();
        values[0].focus();
      }, "asa-clear");
      const resetLabel = t.clear + " · " + label + " · " + question.id;
      reset.setAttribute("aria-label", resetLabel);
      reset.title = resetLabel;
      reset.hidden = question[field] == null;
      for (const [val, text] of options) {
        const radio = node("input");
        radio.type = "radio";
        radio.name = "asa-" + question.id + "-" + field;
        radio.value = val;
        radio.checked = question[field] != null && String(question[field]) === val;
        const choice = node("label", null, "asa-choice");
        choice.append(radio, document.createTextNode(text));
        values.push(radio);
        group.append(choice);
        radio.addEventListener("change", () => {
          if (!radio.checked) return;
          question[field] = !isFirm && val !== "na" ? Number(val) : val;
          reset.hidden = false;
          dirty();
          refreshScores();
        });
      }
      group.append(reset);
      wrap.append(group);
      return wrap;
    };
    const field = (obj, key, label, multiline = false) => {
      const input = node(multiline ? "textarea" : "input");
      if (multiline) input.rows = 2;
      else input.type = "text";
      input.dataset.field = key;
      input.value = obj[key] ?? "";
      input.addEventListener("input", () => { obj[key] = input.value; dirty(); });
      return labelled(label, input);
    };
    const firmOptions = [["yes", t.yes], ["no", t.no], ["na", "N/A"]];
    const suvaOptions = [0, .25, .5, .75, 1].map(n => [String(n), pct(n)]).concat([["na", "N/A"]]);
    const questionDetails = (question, body) => {
      if (question.help) {
        const hint = node("p", null, "asa-hint");
        hint.append(node("strong", t.help + " · "), document.createTextNode(question.help));
        body.append(hint);
      }
      const notes = node("div", null, "asa-fields");
      notes.append(
        field(question, "firmNote", t.firmNote, true),
        field(question, "suvaNote", t.suvaNote, true),
        field(question, "recommendation", t.recommendation, true),
      );
      const type = node("select");
      type.dataset.field = "findingType";
      const types = [["", t.neutral], ["positive", t.positive], ["improvement", t.improvement]];
      if (Number(question.chapter) === 4) types.push(["observation", t.observation]);
      for (const [val, text] of types) type.append(option(val, text));
      type.value = question.findingType || "";
      type.addEventListener("change", () => {question.findingType = type.value; dirty();});
      notes.append(labelled(t.findingType, type));
      if (Number(question.chapter) === 4) {
        const priority = node("select");
        priority.dataset.field = "priority";
        priority.append(option("", t.neutral));
        for (const value of [1, 2, 3, 4]) priority.append(option(String(value), String(value)));
        priority.value = String(question.priority ?? "");
        priority.addEventListener("change", () => {
          question.priority = priority.value === "" ? null : Number(priority.value);
          dirty();
        });
        notes.append(labelled(t.priority, priority));
      }
      const codes = node("input");
      codes.type = "text";
      codes.value = (question.attachmentCodes || []).join(", ");
      codes.dataset.field = "attachmentCodes";
      codes.setAttribute("aria-describedby", "asa-codes-hint-" + question.id);
      const refs = node("div");
      const codeHint = node("small", t.fieldHint);
      codeHint.id = "asa-codes-hint-" + question.id;
      codes.addEventListener("input", () => {
        question.attachmentCodes = keyValues(codes.value);
        for (const attachment of assessment.attachments) {
          const assigned = (attachment.questionIds || []).filter(id => id !== question.id);
          if (question.attachmentCodes.includes(attachment.code)) assigned.push(question.id);
          attachment.questionIds = assigned;
        }
        dirty();
      });
      codes.addEventListener("blur", () => {codes.value = (question.attachmentCodes || []).join(", ");});
      refs.append(labelled(t.attachments, codes), codeHint);
      notes.append(refs);
      body.append(notes);
      const maps = node("details", null, "asa-mapping");
      maps.append(node("summary", t.refs));
      const mappingGrid = node("div", null, "asa-fields");
      const sourceFields = ["ekasId", "classification", "fk", "culture", "mappingNote"];
      for (const key of sourceFields) {
        const title = t[key];
        mappingGrid.append(field(question, key, title, key === "mappingNote"));
      }
      maps.append(mappingGrid);
      body.append(maps);
    };
    for (const chapter of assessment.chapters) {
      const section = node("section", null, "asa-chapter");
      header(section, "chapter-" + chapter.id, chapter.id + " · " + chapter.title+(Number(chapter.id)>=12 ? " (" + t.optional + ")" : ""), "h2");
      const caption = node("div", null, "asa-chapter-meta");
      const counter = node("span");
      counters.set(Number(chapter.id), counter);
      caption.append(counter);
      const photoPill = actions.photoPill?.(null, chapter.id);
      if (photoPill) caption.append(photoPill);
      section.append(caption);
      for (const q of assessment.questions.filter(q => Number(q.chapter) === Number(chapter.id))) {
        const article = node("article", null, "asa-question");
        article.dataset.questionId = q.id;
        const head = node("div", null, "asa-question-main");
        const label = node("div");
        label.append(node("span", q.id, "asa-id"));
        const name = node("h3", q.text);
        name.id = "asa-q-" + q.id;
        article.setAttribute("aria-labelledby", name.id);
        label.append(name);
        head.append(label);
        head.append(assess(q, "firm", firmOptions));
        if (q.kind === "context") {
          const context = node("p", t.context, "asa-context");
          head.append(context);
        } else head.append(assess(q, "suva", suvaOptions));
        article.append(head);
        const details = node("details", null, "asa-details");
        details.append(node("summary", t.detail));
        const detailBody = node("div");
        details.append(detailBody);
        let revealed = false;
        details.addEventListener("toggle", () => {
          if (!details.open || revealed) return;
          revealed = true;
          questionDetails(q, detailBody);
        });
        article.append(details);
        const photos = actions.photoPill?.(q.id, chapter.id);
        if (photos) article.append(photos);
        section.append(article);
      }
      page.append(section);
    }
    const evidence = node("section", null, "asa-chapter");
    header(evidence, "evidence", t.evidence, "h2");
    const company = node("details", null, "asa-source");
    company.append(node("summary", t.company));
    const companyGrid = node("div", null, "asa-fields");
    for (const info of assessment.company || []) {
      const row = node("div");
      row.append(field(info, "value", info.label, true));
      if (info.hint) row.append(node("small", info.hint));
      companyGrid.append(row);
    }
    company.append(companyGrid);
    const inventory = node("details", null, "asa-source");
    inventory.append(node("summary", t.inventory));
    for (const att of assessment.attachments || []) {
      const item = node("div", null, "asa-file");
      const label = att.code + " · " + att.title;
      item.append(field(att, "reference", label + " · " + t.location));
      if (att.example) item.append(node("small", t.suggested + " · " + att.example));
      inventory.append(item);
    }
    evidence.append(company, inventory);
    page.append(evidence);
    const profiles = node("section", null, "asa-chapter");
    header(profiles, "profiles", t.profiles, "h2");
    charts = node("div");
    profiles.append(charts);
    page.append(profiles);
    const adjustments = node("section", null, "asa-chapter");
    header(adjustments, "adjustment", t.adjustment, "h2");
    adjustments.append(node("p", t.overrideHint, "asa-hint"));
    const table = node("table", null, "asa-adjust");
    const head = table.createTHead().insertRow();
    for (const text of [t.chapter, t.firmCalculated, t.suvaCalculated, t.override, t.effective, t.reason]) {
      const th = node("th", text);
      th.scope = "col";
      head.append(th);
    }
    const body = table.createTBody();
    for (const chapter of assessment.chapters) {
      const tr = body.insertRow();
      const ch = chapter.id + " · " + chapter.title;
      const th = node("th", ch);
      th.scope = "row";
      tr.append(th);
      const company = tr.insertCell();
      const suva = tr.insertCell();
      const manual = tr.insertCell();
      const effective = tr.insertCell();
      scoreCells.set(Number(chapter.id), { company, suva, effective });
      const override = node("input");
      override.type = "number";
      override.min = "0";
      override.max = "100";
      override.step = "any";
      override.dataset.chapter = String(chapter.id);
      override.dataset.field = "override";
      override.setAttribute("aria-label", t.override + " · " + ch);
      override.value = typeof chapter.override === "number" ? String(Number((chapter.override * 100).toFixed(10))) : "";
      const apply = () => {
        const value = override.valueAsNumber;
        if (override.validity.badInput || (override.value !== "" && (!Number.isFinite(value) || value < 0 || value > 100))) {
          override.setAttribute("aria-invalid", "true");
          return;
        }
        override.removeAttribute("aria-invalid");
        chapter.override = override.value === "" ? null : value / 100;
        dirty();
        refreshScores();
      };
      override.addEventListener("input", apply);
      override.addEventListener("change", () => override.reportValidity());
      manual.append(override);
      const reason = node("input");
      reason.type = "text";
      reason.value = chapter.overrideReason || "";
      reason.dataset.field = "overrideReason";
      reason.setAttribute("aria-label", t.reason + " · " + ch);
      reason.addEventListener("input", () => {
        chapter.overrideReason = reason.value;
        dirty();
      });
      tr.insertCell().append(reason);
    }
    const tableWrap = node("div", null, "asa-table-wrap");
    tableWrap.append(table);
    adjustments.append(tableWrap);
    page.append(adjustments);
    refreshScores();
    const report = node("section", null, "asa-chapter");
    header(report, "report", t.report, "h2");
    const settings = node("div");
    report.append(settings);
    window.AutoBerichtAssessmentCharts.renderReportSettings(settings, project, dirty);
    page.append(report, button(t.back, () => focusTarget(top)));
  }
  window.AutoBerichtAssessmentEditor = { VIEW_ID, active, available, strings, render, focusTarget };
})();
