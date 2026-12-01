(() => {
  const init = ({ state, photosApi, model, assign, filter }) => {
    const el = Object.fromEntries(["panel", "heading", "filter", "filter-field", "hint", "fields", "chapter",
      "question", "type", "priority", "rating", "rating-field", "classification", "preview", "save", "remove", "status"].map((id) => [id, document.getElementById(`assessment-${id}`)]));
    let lastPhoto;
    let lastValue;
    let lastCatalog;
    let draft = {};
    let catalog;
    let words;
    const optionKeys = new WeakMap();
    const options = (select, entries, selected) => {
      const signature = JSON.stringify(entries);
      if (signature !== optionKeys.get(select)) {
        select.replaceChildren(...entries.map(([value, label]) => {
          const opt = document.createElement("option");
          opt.value = value;
          opt.textContent = label;
          return opt;
        }));
        optionKeys.set(select, signature);
      }
      select.value = selected == null ? "" : String(selected);
    };
    const selectedValue = () => ({
      chapterId: Number(el.chapter.value),
      questionId: el.question.value,
      type: el.type.value,
      priority: el.priority.value ? Number(el.priority.value) : null
    });
    const renderEditor = () => {
      const questions = model.questionsFor(catalog, draft.chapterId);
      options(el.question, [["", words.pick], ...questions.map((q) => [q.id, `${q.id} · ${q.text}`])], draft.questionId);
      el.question.disabled = !questions.length;
      const q = questions.find((question) => question.id === el.question.value);
      el.preview.textContent = q?.text || "";
      el.classification.replaceChildren();
      el.classification.hidden = !q;
      if (q) {
        const classes = [[words.rating, model.ratingLabel(model.ratingKey(q), words)], [words.ekas, [q.ekasId, q.classification].filter(Boolean).join(" · ")],
          [words.culture, q.culture], [words.fk, q.fk]];
        for (const [label, value] of classes) {
          if (!value) continue;
          const term = document.createElement("dt");
          term.textContent = label;
          const desc = document.createElement("dd");
          desc.textContent = value;
          el.classification.append(term, desc);
        }
      }
      el.preview.hidden = !el.preview.textContent;
      const types = ["positive", "improvement", ...(draft.chapterId === 4 ? ["observation"] : [])];
      options(el.type, [["", words.pick], ...types.map((key) => [key, words[key]])], draft.type);
      options(el.priority, [["", words.none], ...[1,2,3,4].map((n) => [String(n), `P${n}`])], draft.priority);
      const valid = model.validAssignment(selectedValue(), catalog);
      el.save.disabled = !valid || JSON.stringify(selectedValue()) === lastValue;
    };
    const render = () => {
      const project = state.sidecarDoc?.report?.project;
      catalog = project?.asaV2;
      const photo = photosApi.getCurrentPhoto();
      const chapters = (catalog?.chapters || []).filter((c) => model.validChapter(c.id));
      const ready = chapters.length > 0 && Array.isArray(catalog.questions);
      el.panel.hidden = !state.projectHandle && !photo;
      if (el.panel.hidden) return;
      const locale = catalog?.language || project?.meta?.locale || document.documentElement.lang;
      words = model.labels(locale);
      el.panel.lang = String(locale || "de").toLowerCase().startsWith("fr") ? "fr-CH" : "de-CH";
      el.rating.labels[0].textContent = words.ratingFilter;
      el.heading.textContent = words.heading;
      ["filter", "chapter", "question", "type", "priority"].forEach((id) => { el[id].labels[0].textContent = words[id]; });
      el.save.textContent = words.save;
      el.remove.textContent = words.remove;
      el["filter-field"].hidden = !ready;
      el["rating-field"].hidden = !ready;
      options(el.rating, [["", words.anyRating], ...["0", "25", "50", "75", "100", "na", "open"].map((key) =>
        [key, model.ratingLabel(key, words)])], state.assessmentRatingFilter);
      el.fields.hidden = !ready || !photo;
      el.remove.hidden = !photo?.assessment;
      const stale = ready && photo?.assessment && !model.validAssignment(photo.assessment, catalog);
      const staleLabel = stale ? `${words.missing} ${photo.assessment.questionId || ""}` : "";
      el.hint.textContent = [ready ? "" : words.hint, staleLabel].filter(Boolean).join(" ");
      el.hint.hidden = !el.hint.textContent;
      const entries = chapters.map((c) => [String(c.id), `${c.id} · ${c.title}`]);
      options(el.filter, [["", words.all], ...entries], state.assessmentChapterFilter);
      const value = JSON.stringify(photo?.assessment || null);
      // A sidecar save clones the project. Compare catalogue contents to keep an unfinished edit.
      const catalogKey = JSON.stringify([entries, (catalog?.questions || []).map((q) => [q.id, q.chapter, q.kind, q.text])]);
      if (photo !== lastPhoto || value !== lastValue || catalogKey !== lastCatalog) {
        if (photo !== lastPhoto) el.status.textContent = "";
        draft = { ...(photo?.assessment || {}) };
        lastPhoto = photo;
        lastValue = value;
        lastCatalog = catalogKey;
      }
      if (!ready || !photo) return;
      options(el.chapter, [["", words.pick], ...entries], draft.chapterId);
      renderEditor();
    };
    el.chapter.addEventListener("change", () => {
      draft = { ...selectedValue(), questionId: "" };
      if (draft.type === "observation" && draft.chapterId !== 4) draft.type = "";
      renderEditor();
    });
    [el.question, el.type, el.priority].forEach((node) => node.addEventListener("change", () => {
      draft = selectedValue();
      renderEditor();
    }));
    const applyFilters = () => filter(el.filter.value ? Number(el.filter.value) : null, el.rating.value);
    el.filter.addEventListener("change", applyFilters);
    el.rating.addEventListener("change", applyFilters);
    el.save.addEventListener("click", () => {
      const value = selectedValue();
      const liveCatalog = state.sidecarDoc?.report?.project?.asaV2;
      if (!lastPhoto || lastPhoto !== photosApi.getCurrentPhoto() || !model.validAssignment(value, liveCatalog)) return;
      assign(lastPhoto, value);
      el.status.textContent = words.assigned;
    });
    el.remove.addEventListener("click", () => {
      if (!lastPhoto || lastPhoto !== photosApi.getCurrentPhoto()) return;
      assign(lastPhoto, null);
      el.status.textContent = words.removed;
    });
    return { render };
  };
  window.AutoBerichtPhotoSorterAssessment = { init };
})();
