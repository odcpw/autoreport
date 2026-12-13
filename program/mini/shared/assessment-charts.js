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
    const actions = data.actions ||= [];
    container.replaceChildren();
    container.classList.add("assessment-report-settings");
    const actionGroup = group(container, t("Vereinbarte Massnahmen", "Mesures convenues"));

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

    const list = element("div");
    actionGroup.append(list);
    const unassigned = ["", t("Offen", "À préciser")];
    const chapterOptions = [unassigned, ...data.chapters.filter(ch => data.scope !== "core" || ch.id <= 11).map(ch => [String(ch.id), chapterLabel(ch)])];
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
        ...data.questions.filter(q => q.kind !== "context" && (data.scope !== "core" || q.chapter <= 11)
          && (!action.chapter || Number(action.chapter) === q.chapter))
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
        ["evidence", "Beleg für den Aktionsplan", "Justificatif pour le plan d’action"],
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
  }

  window.AutoBerichtAssessmentCharts = {render, renderReportSettings};
})();
