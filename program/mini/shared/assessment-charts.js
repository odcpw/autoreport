/* Profiles and report settings for the locally imported v2 assessment. */
(() => {
  const element = (tag, text) => {
    const node = document.createElement(tag);
    if (text !== undefined) node.textContent = text;
    return node;
  };

  const isFrench = project => String(project.asaV2.language || project.meta?.locale).startsWith("fr");
  const group = (parent, title) => {
    const details = element("details");
    details.append(element("summary", title));
    parent.append(details);
    return details;
  };

  const render = (container, project) => {
    const fr = isFrench(project);
    const scopes = window.AutoBerichtSpider.assessmentSpider(project.asaV2).effective;
    container.replaceChildren();
    container.classList.add("assessment-profiles");
    for (const rows of [scopes.chapters_1_11, scopes.chapters_1_13]) {
      const figure = element("figure");
      const title = (fr ? "Chapitres 1–" : "Kapitel 1–") + rows.length;
      const company = project.meta?.company || (fr ? "Entreprise" : "Firma");
      const caption = element("figcaption", title);
      const canvas = element("canvas");
      canvas.setAttribute("aria-label", title + " · " + company + " / Suva");
      canvas.setAttribute("role", "img");
      figure.append(caption, canvas);
      container.append(figure);
      window.AutoBerichtSpiderChart.drawToCanvas(canvas, rows, {
        v2: true, width: 850, height: 520, setCssSize: false,
        dpr: Math.min(2, window.devicePixelRatio || 1), companyLabel: company, suvaLabel: "Suva",
      });
      const values = group(figure, fr ? "Valeurs par chapitre" : "Werte je Kapitel");
      const table = element("table");
      const head = table.createTHead().insertRow();
      [fr ? "Chapitre" : "Kapitel", company, "Suva"].forEach(label => head.append(element("th", label)));
      const body = table.createTBody();
      const formatter = new Intl.NumberFormat(fr ? "fr-CH" : "de-CH", {maximumFractionDigits: 1});
      for (const row of rows) {
        const tr = body.insertRow();
        tr.append(element("th", row.label));
        for (const score of [row.company, row.consultant]) {
          tr.insertCell().textContent = Number.isFinite(score) ? formatter.format(score) + " %" : "–";
        }
      }
      values.append(table);
    }
  };

  function renderReportSettings(container, project, onChange) {
    const data = project.asaV2;
    const fr = isFrench(project);
    const t = (de, french) => fr ? french : de;
    const chapterLabel = chapter => /^\d+[\s.]/.test(chapter.title) ? chapter.title : chapter.id + " · " + chapter.title;
    const summary = project.meta.reportSummary ||= {};
    const actions = data.actions ||= [];
    container.replaceChildren();
    container.classList.add("assessment-report-settings");
    const settings = group(container, t("Bericht und Aktionsplan bearbeiten", "Modifier le rapport et le plan d’action"));

    function field(parent, title, value, save, options = {}) {
      const label = element("label");
      label.append(element("span", title));
      const input = element(options.choices ? "select" : options.multiline ? "textarea" : "input");
      if (options.choices) {
        for (const [key, text] of options.choices) {
          const option = element("option", text);
          option.value = key;
          input.append(option);
        }
        // Preserve manual workbook labels and free-text priorities from existing cases.
        if (value && ![...input.options].some(option => option.value === String(value))) {
          const old = element("option", String(value));
          old.value = String(value);
          input.append(old);
        }
      } else if (options.multiline) {
        input.rows = options.rows || 2;
      } else {
        input.type = "text";
      }
      input.value = value ?? "";
      input.addEventListener(options.choices ? "change" : "input", () => {
        save(input.value);
        onChange();
      });
      label.append(input);
      parent.append(label);
      return input;
    }

    function button(parent, title, click) {
      const node = element("button", title);
      node.type = "button";
      node.addEventListener("click", click);
      parent.append(node);
      return node;
    }

    const bothScopes = [["core", t("Kapitel 1–11", "Chapitres 1–11")], ["all", t("Kapitel 1–13", "Chapitres 1–13")]];
    field(settings, t("Umfang der Berichte", "Périmètre des rapports"), data.scope || "all", value => { data.scope = value; }, {choices: bothScopes});

    const summaryGroup = group(settings, t("Management Summary", "Synthèse de direction"));
    const labels = [
      ["introduction", "Einleitung", "Introduction"], ["positive", "Positive Ergebnisse", "Résultats positifs"],
      ["improvements", "Zentrale Verbesserungspotenziale", "Principales améliorations possibles"],
      ["critical", "Kritische Handlungsfelder", "Domaines d’action critiques"],
      ["recommendations", "Konkrete Empfehlungen und Massnahmen", "Recommandations et mesures concrètes"],
      ["next", "Nächste Schritte", "Prochaines étapes"],
    ];
    labels.forEach(([key, de, french]) => field(summaryGroup, t(de, french), summary[key], value => { summary[key] = value; }, {multiline: true}));

    const chapterGroup = group(settings, t("Feststellungen und Vorschläge je Kapitel", "Constats et propositions par chapitre"));
    const actionGroup = group(settings, t("Vereinbarte Massnahmen", "Mesures convenues"));
    const list = element("div");
    actionGroup.append(list);
    const unassigned = ["", t("Offen", "À préciser")];
    const chapterOptions = [unassigned, ...data.chapters.map(ch => [String(ch.id), chapterLabel(ch)])];
    const priorities = [unassigned, ...[1,2,3,4].map(p => [String(p), String(p)])];

    const addAction = (chapter, measure, priority = "") => {
      const slot = Math.max(4, Number(data.nextActionSlot || 5) - 1, ...actions.map(a => Number(a.slot) || 0)) + 1;
      data.nextActionSlot = slot + 1;
      const action = {slot, chapter: chapter ? String(chapter.id) : "", questionId: "", priority,
        measure, successCriteria: "", owner: chapter?.owner || "", due: chapter?.due || "", checkDate: ""};
      actions.push(action);
      onChange();
      actionGroup.open = true;
      renderAction(action, true);
    };

    function renderAction(action, open = false) {
      const fallback = t("Massnahme", "Mesure") + " " + action.slot;
      const panel = group(list, action.measure || fallback);
      panel.open = open;
      field(panel, t("Massnahme", "Mesure"), action.measure, value => {
        action.measure = value;
        panel.querySelector("summary").textContent = value || fallback;
      }, {multiline: true});
      let questionLabel;
      const questionOptions = () => [
        ["", t("Ganzes Kapitel", "Ensemble du chapitre")],
        ...data.questions.filter(q => !action.chapter || Number(action.chapter) === q.chapter)
          .map(q => [q.id, q.id + " · " + q.text]),
      ];
      const drawQuestion = () => {
        questionLabel.replaceChildren();
        field(questionLabel, t("Frage", "Question"), action.questionId, value => {
          action.questionId = value;
          const selected = data.questions.find(q => q.id === value);
          if (selected) chapterSelect.value = action.chapter = String(selected.chapter);
        }, {choices: questionOptions()});
      };
      const chapterSelect = field(panel, t("Kapitel", "Chapitre"), action.chapter, value => {
        action.chapter = value;
        if (!data.questions.some(q => q.id === action.questionId && (!value || q.chapter === Number(value)))) action.questionId = "";
        drawQuestion();
      }, {choices: chapterOptions});
      questionLabel = element("div");
      panel.append(questionLabel);
      drawQuestion();
      field(panel, t("Priorität", "Priorité"), action.priority, v => { action.priority = v; }, {choices: priorities});
      [
        ["owner", "Verantwortlich", "Responsable"], ["due", "Termin", "Échéance"],
        ["successCriteria", "Woran erkennen wir die Verbesserung?", "À quoi reconnaîtrons-nous l’amélioration ?"],
        ["checkDate", "Wirkung prüfen am", "Vérifier l’effet le"],
      ].forEach(([key, de, french]) => field(panel, t(de, french), action[key], v => { action[key] = v; }));
      button(panel, t("Massnahme entfernen", "Retirer la mesure"), () => {
        const index = actions.indexOf(action);
        if (index === -1) return;
        actions.splice(index, 1);
        data.removedActionSlots = [...new Set([...(data.removedActionSlots || []), action.slot])];
        panel.remove();
        onChange();
      });
    }
    actions.forEach(action => renderAction(action));
    button(actionGroup, t("Massnahme hinzufügen", "Ajouter une mesure"), () => addAction(null, ""));
    for (const chapter of data.chapters) {
      const section = group(chapterGroup, chapterLabel(chapter));
      for (const [key, de, french] of [
        ["positives", "Positive Feststellungen", "Constats positifs"],
        ["improvements", "Verbesserungspotenzial", "Potentiel d’amélioration"],
        ["findings", "Wichtigste Feststellung und Beleg", "Constat principal et éléments observés"],
        ["owner", "Verantwortlich", "Responsable"], ["due", "Termin", "Échéance"],
      ]) {
        field(section, t(de, french), chapter[key], v => { chapter[key] = v; }, {multiline: ["positives", "improvements", "findings"].includes(key)});
      }
      const promotion = element("div");
      const refreshProposals = () => {
        promotion.replaceChildren();
        for (const [index, proposal] of chapter.measures.entries()) {
          const row = element("div");
          row.className = "assessment-proposal";
          promotion.append(row);
          const proposalLabel = t("Vorschlag ", "Proposition ") + (index + 1);
          const selectedPriority = () => Object.hasOwn(chapter.measurePriorities || {}, proposal) ? chapter.measurePriorities[proposal] : "";
          field(row, proposalLabel + " · " + t("Priorität", "Priorité"), selectedPriority(), value => {
            const entries = new Map(Object.entries(chapter.measurePriorities || {}));
            if (value) entries.set(proposal, value);
            else entries.delete(proposal);
            chapter.measurePriorities = Object.fromEntries(entries);
          }, {choices: priorities});
          const node = button(row, t("In Aktionsplan übernehmen", "Reprendre dans le plan d’action"), () => {
            addAction(chapter, proposal, selectedPriority());
            list.lastElementChild?.scrollIntoView({block: "nearest"});
          });
          node.title = proposal;
        }
      };
      field(section, t("Massnahmenvorschläge · ein Vorschlag je Zeile", "Mesures proposées · une proposition par ligne"),
        (chapter.measures || []).join("\n"), v => {
          const previous = chapter.measures || [];
          const next = v.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
          const oldPriorities = new Map(Object.entries(chapter.measurePriorities || {}));
          const newPriorities = new Map();
          next.forEach((proposal, i) => {
            // Keep priorities when lines move, or when a user edits a single line in place.
            const prior = oldPriorities.get(proposal)
              || (previous.length === next.length && !next.includes(previous[i]) && oldPriorities.get(previous[i]));
            if (prior) newPriorities.set(proposal, prior);
          });
          chapter.measurePriorities = Object.fromEntries(newPriorities);
          chapter.measures = next;
          refreshProposals();
        }, {multiline: true, rows: 5});
      chapter.measures ||= [];
      section.append(promotion);
      refreshProposals();
    }
  }

  window.AutoBerichtAssessmentCharts = {render, renderReportSettings};
})();
