// Shared case projection for the two native reports and the agreed action plan.
(() => {
  const chapterNames = {
    de: ["Leitbild, Sicherheitsziele und Strategien", "Organisation", "Befähigung, Schulung, Kommunikation", "Sicherheitsstandards", "Gefährdungsermittlung, Risikobeurteilung", "Massnahmen", "Notfallorganisation", "Mitwirkung", "Gesundheitsschutz", "Kontrolle, Audit", "Absenzenmanagement", "Freizeitsicherheit", "Betriebliches Gesundheitsmanagement"],
    fr: ["Principes directeurs, objectifs et stratégie de sécurité", "Organisation", "Compétences, formation et communication", "Règles de sécurité", "Identification des dangers et appréciation des risques", "Mesures", "Organisation en cas d’urgence", "Participation", "Protection de la santé", "Contrôles et audits", "Gestion des absences", "Sécurité durant les loisirs", "Gestion de la santé en entreprise"],
  };
  const language = {
    de: {
      title: "Bericht zur Ist-Aufnahme", programme: "Integrierte Sicherheit", firm: "Firma",
      context: "Ausgangslage", summary: "Management Summary", comparison: "Zusammenfassung der Beurteilungen",
      positive: "Positive Feststellungen", improve: "Verbesserungspotenzial", solutions: "Lösungsansätze und Vorschläge",
      findings: "Wichtigste Feststellung", samples: "Stichproben", priorities: "Prioritäten", measures: "Massnahmen", next: "Nächste Schritte",
      summaryTitles: ["Positive Ergebnisse", "Zentrale Verbesserungspotenziale", "Kritische Handlungsfelder", "Konkrete Empfehlungen und Massnahmen", "Nächste Schritte"],
      photo: "Foto", evidence: "Belege und Beobachtungen", companyNote: "Firma", suvaNote: "Suva",
      missing: "Keine Angabe", absent: "Keine Angaben erfasst.", noScore: "Offen", noChart: "Für dieses Profil liegen noch keine Bewertungen vor.",
      core: "Kapitel 1 bis 11", extended: "Kapitel 1 bis 13", priority: "Priorität", action: "Massnahme", owner: "Verantwortlich",
      due: "Termin", review: "Wirkungsprüfung", agreed: "Vereinbarte Massnahmen", toc: "Inhaltsverzeichnis", glossary: "Abkürzungen",
      foreword: "Vorwort", sources: "Quellen und Umfang", confidentiality: "Vertraulich. Für die Geschäftsleitung und das zuständige Projektteam.",
      contact: "Projektmoderation", date: "Projektbeginn", assessor: "Beurteilung durch Suva", self: "Selbstbeurteilung der Firma",
      basis: "Die Ist-Aufnahme hält fest, wie die Firma AS&GS organisiert und welche Verbesserungen sie priorisieren will. Grundlage sind die im Projekt dokumentierten Antworten, Bewertungen und Beobachtungen.",
      limits: "Die Ergebnisse beziehen sich auf die erfassten Bereiche und den Zeitpunkt der Erhebung. Das Projektteam vereinbart die Massnahmen und prüft ihre Wirkung.",
      legend: ["Gefahren rasch beheben oder eine für die Systemsicherheit wesentliche Massnahme einleiten.", "Das Sicherheitssystem aufbauen oder ausbauen.", "Das bestehende Sicherheitssystem ergänzen.", "Weitere Unterstützung und Verbesserungen prüfen."],
      abbreviations: [["AS&GS", "Arbeitssicherheit und Gesundheitsschutz"], ["ASA","Beizug von Arbeitsärztinnen, Arbeitsärzten und anderen Spezialisten der Arbeitssicherheit"],["EKAS","Eidgenössische Koordinationskommission für Arbeitssicherheit"],["BGM","Betriebliches Gesundheitsmanagement"]],
      sampleFinding: "Feststellung oder Verbesserungspotenzial", adjust: "Begründung der Suva-Anpassung", chapter: "Kapitel",
      sourcesNote: "Die Belege und die zugehörigen Fragen sind in den Fachkapiteln aufgeführt.", photoUnavailable: "Bilddatei nicht verfügbar.",
      comparisonNote: "Offene Antworten und N/A gehen nicht in den Mittelwert ein. Für Suva gilt die im Projekt verwendete Kapitelbewertung.",
    },
    fr: {
      title: "Rapport sur l’état des lieux", programme: "Sécurité intégrée", firm: "Entreprise",
      context: "Situation initiale", summary: "Synthèse pour la direction", comparison: "Synthèse des évaluations",
      positive: "Constats positifs", improve: "Potentiel d’amélioration", solutions: "Pistes de solution et propositions",
      findings: "Constat principal", samples: "Observations sur le terrain", priorities: "Priorités", measures: "Mesures", next: "Prochaines étapes",
      summaryTitles: ["Résultats positifs", "Principaux potentiels d’amélioration", "Domaines d’intervention critiques", "Recommandations et mesures concrètes", "Prochaines étapes"],
      photo: "Photo", evidence: "Éléments observés et justificatifs", companyNote: "Entreprise", suvaNote: "Suva",
      missing: "Non renseigné", absent: "Aucune indication consignée.", noScore: "En suspens", noChart: "Aucune évaluation n’a encore été saisie pour ce profil.",
      core: "Chapitres 1 à 11", extended: "Chapitres 1 à 13", priority: "Priorité", action: "Mesure", owner: "Responsable",
      due: "Échéance", review: "Vérification de l’efficacité", agreed: "Mesures convenues", toc: "Table des matières", glossary: "Abréviations",
      foreword: "Avant-propos", sources: "Sources et périmètre", confidentiality: "Confidentiel. À l’intention de la direction et de l’équipe de projet responsable.",
      contact: "Animation du projet", date: "Début du projet", assessor: "Évaluation de la Suva", self: "Autoévaluation de l’entreprise",
      basis: "L’état des lieux décrit comment l’entreprise organise la SST et quelles améliorations elle souhaite prioriser. Il s’appuie sur les réponses, les évaluations et les observations consignées dans le projet.",
      limits: "Les résultats portent sur les secteurs examinés et sur la période de l’évaluation. L’équipe de projet convient des mesures et en vérifie l’efficacité.",
      legend: ["Éliminer rapidement un danger ou engager une mesure essentielle à la sécurité du système.", "Mettre en place ou développer le système de sécurité.", "Compléter le système de sécurité existant.", "Examiner d’autres possibilités de soutien et d’amélioration."],
      abbreviations: [["SST","Sécurité et santé au travail"],["MSST","Appel à des médecins du travail et autres spécialistes de la sécurité au travail"],["CFST","Commission fédérale de coordination pour la sécurité au travail"],["GSE","Gestion de la santé en entreprise"]],
      sampleFinding: "Constat ou potentiel d’amélioration", adjust: "Motif de l’ajustement de la Suva", chapter: "Chapitre",
      sourcesNote: "Les chapitres indiquent les éléments observés et les questions correspondantes.", photoUnavailable: "Fichier image indisponible.",
      comparisonNote: "Les réponses en suspens et les réponses N/A sont exclues de la moyenne. Le profil Suva reprend les évaluations des chapitres retenues pour le projet.",
    },
  };
  const clean = value => value == null ? "" : String(value).trim();
  const lines = value => (Array.isArray(value) ? value : [value]).flatMap(line =>
    clean(line).split(/\r?\n/).map(x => x.replace(/^\s*[•*-]\s+/,"").trim()).filter(Boolean));
  const distinct = values => [...new Set(values.filter(Boolean))];
  const hasScore = value => typeof value === "number" && Number.isFinite(value);
  const inPercent = value => hasScore(value) ? Math.max(0, Math.min(100, value * 100)) : null;

  async function getPhotoBranch(projectHandle) {
    if (!projectHandle || !window.AutoBerichtSidecarStorage) return null;
    const storage = window.AutoBerichtSidecarStorage;
    const doc = await storage.readSidecar(projectHandle, { allowMissing: true });
    return doc ? storage.wrapLegacyPhotos(doc).photos || null : null;
  }

  function buildView(project, spiderData, photoBranch) {
    const assessment = project.asaV2;
    const locale = String(assessment.language || project.meta?.locale || "de").startsWith("fr") ? "fr" : "de";
    const labels = language[locale];
    const meta = {...project.meta};
    const companyRow = (assessment.company || []).find(field => /^(unternehmen und hauptsitz|entreprise et siège)$/i.test(clean(field.label)));
    const enteredName = clean(meta.company);
    if (!enteredName || /^(firma|unternehmen|company|entreprise|client|kunde)$/i.test(enteredName)) {
      if (clean(companyRow?.value)) meta.company = clean(companyRow.value).split(/\r?\n/)[0];
    }
    const scope = assessment.scope === "core" ? "core" : "all";
    const last = scope === "core" ? 11 : 13;
    const questions = assessment.questions || [];
    const qMap = new Map(questions.map(q => [q.id,q]));
    const scores = window.AutoBerichtAsaV2?.chapterScores?.(assessment) || [];
    const computed = new Map(scores.map(s => [String(s.id), {company:inPercent(s.firm),consultant:inPercent(s.suva)}]));
    const effective = spiderData?.effective || {};
    for (const s of [...(effective.chapters_1_11 || []), ...(effective.chapters_1_13 || [])]) {
      computed.set(String(s.id), {company:hasScore(s.company) ? s.company : null, consultant:hasScore(s.consultant) ? s.consultant : null});
    }
    const byChapter = new Map((assessment.chapters || []).map(c => [Number(c.id), c]));
    const chapters = chapterNames[locale].map((_, index) => byChapter.get(index+1) || {id:index+1}).map(c => {
        const id = String(c.id), title = chapterNames[locale][Number(id)-1];
        const {company,consultant} = computed.get(id) || {company:null,consultant:null};
        const local = questions.filter(q => Number(q.chapter) === Number(id));
        const findings = lines(c.findings), positive = lines(c.positives), improvements = lines(c.improvements);
        const evidence = [];
        const observations = [];
        const measures = lines(c.measures).map(text => ({text,priority:clean(c.measurePriorities?.[text]),owner:clean(c.owner),due:clean(c.due)}));
        for (const q of local) {
          // The assessor can explicitly classify a documented observation. A yes/no answer is never a finding by itself.
          for (const [origin,note] of [[labels.companyNote,q.firmNote],[labels.suvaNote,q.suvaNote]]) {
            if (clean(note)) evidence.push(q.id + " · " + origin + " — " + clean(note));
          }
          const note = clean(q.suvaNote) || clean(q.firmNote);
          if (note && q.findingType === "positive") positive.push(note);
          if (note && q.findingType === "improvement") improvements.push(note);
          if (id === "4" && q.findingType === "observation" && note) {
            observations.push({text:note,measure:clean(q.recommendation),priority:clean(q.priority),source:q.id});
          }
          for (const text of lines(q.recommendation)) measures.push({text,priority:"",owner:"",due:"",questionId:q.id});
        }
        const photos = [];
        for (const [path,record] of Object.entries(photoBranch?.photos || {})) {
          const a = record?.assessment;
          if (String(a?.chapterId) !== id || !["positive","improvement","observation"].includes(a.type)) continue;
          if (a.questionId && String(qMap.get(a.questionId)?.chapter) !== id) continue;
          if (a.type === "observation" && id !== "4") continue;
          photos.push({path,notes:clean(record.notes),number:record.photoNumber ?? "",questionId:clean(a.questionId),type:a.type,priority:clean(a.priority)});
        }
        photos.sort((a,b) => (Number(a.number)||Infinity) - (Number(b.number)||Infinity) || a.path.localeCompare(b.path));
        for (const p of photos) {
          const source = [labels.photo + (p.number ? " "+p.number : ""),p.questionId].filter(Boolean).join(" · ");
          if (p.notes && p.type === "positive") positive.push(p.notes);
          if (p.notes && p.type === "improvement") improvements.push(p.notes);
          if (p.type === "observation") observations.push({text:p.notes,measure:clean(qMap.get(p.questionId)?.recommendation),priority:p.priority,source});
        }
        return {id,title,company,consultant,findings,positive:distinct(positive),improvements:distinct(improvements),evidence:distinct(evidence),measures,observations,photos,overrideReason:clean(c.overrideReason)};
      });
    const actions = [];
    for (const [index,a] of (assessment.actions || []).entries()) {
      const text = clean(a.measure);
      if (!text) continue;
      const q = qMap.get(clean(a.questionId));
      const number = q?.chapter || clean(a.chapter).match(/^\s*(\d{1,2})(?:$|[.\s–-])/)?.[1];
      if (number && Number(number) > last) continue;
      const slot = a.slot ?? index+1;
      const id = clean(a.id || a.measureId) || "action-"+slot;
      actions.push({...a,id,measureId:id,slot,chapter:clean(number || a.chapter),text,priority:clean(a.priority),owner:clean(a.owner),due:clean(a.due),
        questionId:clean(a.questionId),verification:clean(a.successCriteria),verificationDate:clean(a.checkDate),evidence:clean(a.evidence || q?.suvaNote || q?.firmNote)});
    }
    const included = chapters.filter(c => Number(c.id) <= last);
    const settings = meta.reportSummary || {};
    const keys = ["positive", "improvements", "critical", "recommendations", "next"];
    const isUrgent = value => /^(?:prio(?:rité)?\.?\s*)?1$/i.test(clean(value));
    const critical = [
      ...actions.filter(a=>isUrgent(a.priority)).map(a=>a.text),
      ...included.flatMap(c=>c.observations.filter(o=>isUrgent(o.priority)).map(o=>o.text)),
      ...included.flatMap(c=>c.photos.filter(p=>p.type==="improvement" && isUrgent(p.priority)).map(p=>p.notes)),
      ...questions.filter(q=>q.chapter<=last && q.findingType==="improvement" && isUrgent(q.priority)).map(q=>clean(q.suvaNote || q.firmNote)),
    ];
    const fallback = [
      included.flatMap(c=>c.positive), included.flatMap(c=>c.improvements),
      critical,
      actions.map(a=>a.text),
      actions.filter(a=>a.due || a.verificationDate).map(a=>[a.text,a.owner,a.due].filter(Boolean).join(" · ")),
    ];
    const summary = keys.map((key,i) => ({
      key,title:labels.summaryTitles[i],items:Object.prototype.hasOwnProperty.call(settings,key) ? lines(settings[key]) : distinct(fallback[i]).slice(0,5),
    }));
    const profile = chapters.map(c=>({id:c.id,displayLabel:c.id+" "+c.title,label:c.title,company:c.company,consultant:c.consultant}));
    return {locale,labels,meta,scope,company:assessment.company || [],context:clean(settings.introduction),summary,chapters:included,
      profiles:{core:profile.filter(c=>Number(c.id)<=11),extended:profile},actions};
  }
  window.AutoBerichtReportV2 = {buildView,getPhotoBranch};
})();
