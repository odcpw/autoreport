// The assessment supplies the scores. Only reviewed chapter rows supply report text.
(() => {
  const labels = {
    de: ["Positive Feststellungen", "Verbesserungspotenzial", "Lösungsansätze und Vorschläge"],
    fr: ["Constats positifs", "Potentiel d’amélioration", "Pistes de solution et propositions"],
  };
  const clean = value => String(value ?? "").trim();
  const isFrench = locale => String(locale).startsWith("fr");

  // Keep chapter prose as the default for existing ASA projects. The choice
  // belongs to the report, so importing another workbook cannot reset it.
  const reportFormat = project => project.meta?.reportFormat === "A" ? "A" : "B";

  function pointSections(chapter, locale) {
    const titles = isFrench(locale) ? labels.fr : labels.de;
    const positives = window.AutoBerichtState.getChapterPositivesExportText(chapter);
    const entries = window.AutoBerichtReportRows.buildChapterRows(chapter).filter(r => r.kind === "finding");
    const findings = [], recommendations = [];
    for (const row of entries) {
      if (clean(row.finding)) findings.push(clean(row.finding));
      if (clean(row.recommendation)) {
        const priority = row.priority ? " (" + (isFrench(locale) ? "Priorité " : "Priorität ") + row.priority + ")" : "";
        recommendations.push(clean(row.recommendation) + priority);
      }
    }
    return [[positives].filter(Boolean), findings, recommendations].map((lines, i) => ({title: titles[i], lines}));
  }

  function sections(chapter, locale) {
    const parts = pointSections(chapter, locale);
    const prose = chapter.meta?.prose;
    if (prose?.include && prose.done) {
      parts[1].lines = [clean(prose.findings)].filter(Boolean);
      parts[2].lines = [clean(prose.recommendations)].filter(Boolean);
    }
    return parts;
  }

  function reportMeta(project) {
    const meta = {...project.meta, locale: project.asaV2.language + "-CH"};
    const name = project.asaV2.company?.find(row => /^(unternehmen und hauptsitz|entreprise et siège)$/i.test(clean(row.label)));
    if (!clean(meta.company) || /^(firma|unternehmen|company|entreprise|client|kunde)$/i.test(clean(meta.company))) {
      if (clean(name?.value)) meta.company = clean(name.value).split(/\r?\n/)[0];
    }
    return meta;
  }

  function agreedActions(assessment, lastChapter = assessment.scope === "core" ? 11 : 13) {
    const questions = new Map(assessment.questions.map(q => [q.id,q]));
    const actions = [];
    for (const [index, a] of (assessment.actions || []).entries()) {
      const text = clean(a.measure);
      if (!text) continue;
      const question = questions.get(clean(a.questionId));
      const number = question?.chapter || clean(a.chapter).match(/^\s*(\d{1,2})(?:$|[.\s–-])/)?.[1];
      if (number && Number(number) > lastChapter) continue;
      const slot = a.slot ?? index + 1;
      const id = clean(a.id || a.measureId) || "action-" + slot;
      actions.push({...a, id, measureId:id, slot, chapter:clean(number || a.chapter), text, priority:clean(a.priority),
        owner:clean(a.owner), due:clean(a.due), questionId:clean(a.questionId), verification:clean(a.successCriteria),
        verificationDate:clean(a.checkDate), evidence:clean(a.evidence)});
    }
    return actions;
  }

  async function getPhotoBranch(projectHandle) {
    const storage = window.AutoBerichtSidecarStorage;
    if (!projectHandle || !storage) return null;
    const doc = await storage.readSidecar(projectHandle, {allowMissing:true});
    return doc ? storage.wrapLegacyPhotos(doc).photos : null;
  }

  function buildView(project, spiderData, photoBranch) {
    const meta = reportMeta(project);
    const locale = project.asaV2.language;
    const rows = window.AutoBerichtReportRows;
    const profiles = (spiderData?.effective?.chapters_1_11 || []).filter(row => Number(row.id) <= 10);
    const photos = Object.entries(photoBranch?.photos || {}).sort(([a,x],[b,y]) =>
      (x.photoNumber || Infinity) - (y.photoNumber || Infinity) || a.localeCompare(b));
    const chapters = [];
    const paired = reportFormat(project) === "A";
    for (const chapter of project.chapters) {
      const id = String(chapter.id);
      if (!/^(?:[1-9]|10)$/.test(id)) continue;
      const title = rows.stripLeadingNumber(window.AutoBerichtState.getChapterTitle(chapter, meta.locale));
      const score = profiles.find(s => String(s.id) === id);
      const pictures = photos.filter(([,p]) => window.AutoBerichtPhotoAssessment.reportChapters(p).includes(id))
        .map(([path]) => path);
      // The meeting presents findings. Proposed solutions remain in Word.
      const findings = paired
        ? rows.buildChapterRows(chapter).filter(r => r.kind === "finding" && clean(r.finding))
          .map(r => r.id + " " + clean(r.finding))
        : sections(chapter, locale).slice(0, 2).flatMap(part => part.lines)
          .flatMap(line => line.split(/\r?\n/)).map(clean).filter(Boolean);
      chapters.push({id, title, company:score?.company, consultant:score?.consultant, findings, photos:pictures});
    }
    return {locale, meta, profiles, chapters, photos, actions:agreedActions(project.asaV2, 10)};
  }
  window.AutoBerichtReportV2 = { reportFormat, pointSections, sections, reportMeta, agreedActions, buildView, getPhotoBranch };
})();
