(() => {
  const translations = {
    de: {
      heading: "Foto zur Selbstbeurteilung", filter: "Fotos nach Kapitel filtern", all: "Alle Kapitel",
      chapter: "Kapitel", question: "Frage", type: "Art der Feststellung", priority: "Priorität",
      rating: "Suva-Bewertung", ratingFilter: "Nach Suva-Bewertung filtern", anyRating: "Alle Bewertungen", open: "Offen",
      na: "Nicht anwendbar", ekas: "EKAS", culture: "Präventionskultur", fk: "FK-Index",
      pick: "Bitte wählen", none: "Keine", save: "Zuordnung übernehmen", remove: "Zuordnung entfernen",
      hint: "Für die Zuordnung zur Frage die Selbstbeurteilung in AutoBericht importieren.",
      missing: "Die gespeicherte Zuordnung fehlt im aktuellen Fragenkatalog.",
      positive: "Positive Feststellung", improvement: "Verbesserung", observation: "Beobachtung vor Ort",
      photos: "Fotos", photo: "Foto", assigned: "Zuordnung übernommen.", removed: "Zuordnung entfernt."
    },
    fr: {
      heading: "Photo de l’autoévaluation", filter: "Filtrer les photos par chapitre", all: "Tous les chapitres",
      chapter: "Chapitre", question: "Question", type: "Type de constat", priority: "Priorité",
      rating: "Évaluation Suva", ratingFilter: "Filtrer par évaluation Suva", anyRating: "Toutes les évaluations", open: "En suspens",
      na: "Non applicable", ekas: "CFST", culture: "Culture de prévention", fk: "Indice des cadres",
      pick: "Choisir", none: "Aucune", save: "Appliquer l’attribution", remove: "Retirer l’attribution",
      hint: "Importer l’autoévaluation dans AutoBericht pour attribuer une photo à une question.",
      missing: "L’attribution enregistrée ne figure plus dans le questionnaire actuel.",
      positive: "Point positif", improvement: "Amélioration", observation: "Observation sur place",
      photos: "Photos", photo: "Photo", assigned: "Attribution appliquée.", removed: "Attribution retirée."
    }
  };
  const labels = (locale) => String(locale || "").toLowerCase().startsWith("fr") ? translations.fr : translations.de;
  const validChapter = (id) => Number.isInteger(id) && id >= 1 && id <= 13;
  const questionsFor = (catalog, chapterId) => (catalog?.questions || []).filter((q) => (
    q.kind !== "context" && q.chapter === chapterId && typeof q.id === "string" && q.id.length
  ));
  const questionFor = (catalog, assignment) => assignment && (catalog?.questions || []).find((q) => (
    q.id === assignment.questionId && q.chapter === assignment.chapterId && q.kind !== "context"
  ));
  const ratingKey = (q) => {
    if (!q) return "";
    if (q.suva === "na") return "na";
    return [0, 0.25, 0.5, 0.75, 1].includes(q.suva) ? String(100 * q.suva) : "open";
  };
  const ratingLabel = (key, words) => key === "open" || key === "na" ? words[key] : `${key} %`;
  const validShape = (a) => !!a && validChapter(a.chapterId) && typeof a.questionId === "string"
    && !!a.questionId.trim() && (a.type === "positive" || a.type === "improvement" || (a.type === "observation" && a.chapterId === 4))
    && (a.priority == null || (Number.isInteger(a.priority) && a.priority >= 1 && a.priority <= 4));
  const validAssignment = (a, catalog) => validShape(a)
    && (catalog?.chapters || []).some((c) => c.id === a.chapterId)
    && questionsFor(catalog, a.chapterId).some((q) => q.id === a.questionId);
  // Old sidecars may link a section or an individual ASA question. Group
  // those links for display without rewriting the original saved assignments.
  const reportChapter = tag => /^(10|[1-9])(?:\.|$)/.exec(String(tag).trim())?.[1];
  const reportChapters = photo => {
    const tags = (photo?.tags?.report || []).map(reportChapter);
    if (photo?.assessment) tags.push(reportChapter(photo.assessment.chapterId));
    return [...new Set(tags.filter(Boolean))];
  };
  window.AutoBerichtPhotoAssessment = { reportChapter, reportChapters, labels, validChapter, questionsFor, questionFor, ratingKey, ratingLabel, validShape, validAssignment };
})();
