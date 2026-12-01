/* Editable, project-specific slides for the ASA self-assessment. */
(() => {
  const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const labels = {
    de: {
      title: "Besprechung der Ist-Aufnahme", summary: "Kurzfassung", context: "Ausgangslage",
      profile: "Beurteilung der Kapitel", firm: "Firma", observer: "Suva", chapter: "Kapitel",
      findings: "Feststellungen", positive: "Was gut funktioniert", improve: "Verbesserungspotenzial",
      solutions: "Lösungsansätze", evidence: "Nachweise", photo: "Foto", observation: "Beobachtung",
      actions: "Vereinbarte Massnahmen", owner: "Verantwortlich", due: "Termin", check: "Wirksamkeitskontrolle",
      adjustment: "Begründung der Suva-Bewertung", gap: "Kapitel ohne Bewertung bleiben frei. Ein Punkt in der Mitte entspricht 0 %.", companyInfo: "Angaben zur Firma", noPhoto: "Bilddatei im Projektordner nicht verfügbar.", priority: "Priorität", project: "Projekt", empty: "Offen", scope: "Kapitel", source: "Quelle",
    },
    fr: {
      title: "Discussion de l’état des lieux", summary: "Synthèse", context: "Situation initiale",
      profile: "Évaluation des chapitres", firm: "Entreprise", observer: "Suva", chapter: "Chapitre",
      findings: "Constats", positive: "Points forts", improve: "Points à améliorer",
      solutions: "Pistes de solution", evidence: "Justificatifs", photo: "Photo", observation: "Observation",
      actions: "Mesures convenues", owner: "Responsable", due: "Échéance", check: "Vérification de l’efficacité",
      adjustment: "Motif de l’évaluation de la Suva", gap: "Les chapitres sans évaluation restent vides. Un point au centre correspond à 0 %.", companyInfo: "Données de l’entreprise", noPhoto: "Fichier image indisponible dans le dossier du projet.", priority: "Priorité", project: "Projet", empty: "En suspens", scope: "Chapitres", source: "Source",
    },
  };

  const present = (value) => value != null && String(value).trim() !== "";
  const scalar = (value) => value == null ? "" : String(value).trim();
  const escape = (text) => String(text ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  const asText = (value) => typeof value === "string" ? value.trim() : scalar(value?.text);
  const bullet = (s) => "- " + s.replace(/^[-•]\s*/u, "");
  const score = (n, t, locale) => Number.isFinite(n) ? n.toLocaleString(locale, { maximumFractionDigits: 1 }) + " %" : t.empty;
  const joined = (fields) => fields.filter(present).join("    ");
  const labelled = (key, value) => present(value) ? key + " " + scalar(value) : "";

  // Split even a long free-form observation across slides, preserving all its words.
  const splitLine = (line, limit) => {
    if (line.length <= limit) return [line];
    const initial = line.startsWith("- ") ? "- " : "";
    const words = line.slice(initial.length).split(/\s+/);
    const result = [];
    let current = initial;
    for (const word of words) {
      if (current.trim() && current.length + word.length + 1 > limit) {
        result.push(current.trimEnd());
        current = "";
      }
      current += (current && !current.endsWith(" ") ? " " : "") + word;
    }
    if (current.trim()) result.push(current);
    return result;
  };

  const paginate = (lines, width = 80, budget = 10) => {
    const pages = [];
    let current = [], used = 0;
    for (const raw of lines) {
      for (const line of String(raw).split(/\r?\n/).flatMap(s => splitLine(s, width * (budget - 1)))) {
        const cost = Math.max(1, Math.ceil(line.length / width)) + 0.25;
        if (used && used + cost > budget) {
          pages.push(current.join("\n"));
          current = []; used = 0;
        }
        if (line.trim() || current.length) { current.push(line); used += cost; }
      }
    }
    if (current.some(v => v.trim())) pages.push(current.join("\n").trimEnd());
    return pages;
  };

  const makePlan = ({ project, view, omitPhotos }) => {
    const locale = view.locale?.startsWith("fr") ? "fr-CH" : "de-CH";
    const t = labels[locale.slice(0, 2)];
    const all = project.asaV2.scope !== "core";
    const meta = view.meta || project.meta || {};
    const title = meta.company || meta.projectName || t.title;
    const slides = [];
    const textSlides = (heading, lines) => {
      paginate(lines).forEach(body => slides.push({ layout: "ab_titleandtext", title: heading, body, images: [] }));
    };
    const section = (s, key, rows) => {
      const cleaned = (rows || []).map(asText).filter(Boolean);
      if (cleaned.length) s.push("**" + key + "**", ...cleaned.map(bullet));
    };
    const cover = [t.title, labelled(t.project, meta.projectId), [meta.address,
      [meta.plz, meta.city].filter(present).join(" ")].filter(present).join(", ")].filter(present);
    slides.push({ layout: "ab_titleandtext", title, body: cover.join("\n"), images: [] });
    const companyFacts = (view.company || []).filter(field => present(field.value))
      .map(field => [field.label, field.value].filter(present).join(" · "));
    if (companyFacts.length) textSlides(t.companyInfo, companyFacts);
    if (view.context) textSlides(t.context, [view.context]);
    // Keep each summary heading with its findings. In a short case all five areas fit on one slide.
    let summaryPage = [], summaryHeight = 0;
    const flushSummary = () => {
      if (summaryPage.length) slides.push({layout:"ab_titleandtext", title:view.labels?.summary || t.summary, body:summaryPage.join("\n"), images:[]});
      summaryPage = []; summaryHeight = 0;
    };
    for (const item of view.summary || []) {
      const items = (item.items || []).map(asText).filter(Boolean);
      for (const page of paginate(items.map(bullet), 80, 10)) {
        const lines = ["**" + item.title + "**", ...page.split("\n")];
        const height = lines.reduce((count,line) => count + Math.max(1, Math.ceil(line.length / 80)), 0);
        if (summaryHeight + height > 10) flushSummary();
        summaryPage.push(...lines); summaryHeight += height;
      }
    }
    flushSummary();

    const groups = all ? [view.profiles?.core, view.profiles?.extended] : [view.profiles?.core];
    groups.filter(rows => rows?.length).forEach(rows => {
      const bounds = rows[0].id + "–" + rows.at(-1).id;
      const title = t.profile + " " + bounds;
      slides.push({ layout: "ab_titleandtext", title, images: [], radar: { rows, t, locale } });
    });

    for (const ch of view.chapters || []) {
      const chapterTitle = [ch.id, String(ch.title || "").replace(/^\d+[.\s]+/, "")].join(" ").trim();
      const body = [];
      if (Number.isFinite(ch.company) || Number.isFinite(ch.consultant)) {
        body.push(joined([labelled(t.firm, score(ch.company, t, locale)), labelled(t.observer, score(ch.consultant, t, locale))]));
      }
      if (present(ch.overrideReason)) body.push("**" + t.adjustment + "**", ch.overrideReason);
      section(body, t.findings, ch.findings);
      section(body, t.positive, ch.positive);
      section(body, t.improve, ch.improvements);
      section(body, t.solutions, (ch.measures || []).map(m => {
        if (typeof m === "string") return m;
        const details = joined([labelled(t.priority,m.priority), labelled(t.owner,m.owner), labelled(t.due,m.due)]);
        return [asText(m), details].filter(Boolean).join("\n");
      }));
      section(body, t.observation, (ch.observations || []).map(o => [
        asText(o), o.measure, labelled(t.source, o.source), labelled(t.priority, o.priority)
      ].filter(present).join("\n")));
      section(body, t.evidence, ch.evidence);
      if (body.length) textSlides(chapterTitle, body);
      if (!omitPhotos) {
        for (const photo of ch.photos || []) {
          if (!photo.path) continue;
          const kind = {positive: t.positive, improvement: t.improve, observation: t.observation}[photo.type];
          const photoHeading = [chapterTitle, labelled(t.photo, photo.number) || t.photo].join(" · ");
          const caption = [joined([photo.questionId, kind, labelled(t.priority,photo.priority)]), photo.notes].filter(present);
          const pages = paginate(caption, 39, 9);
          slides.push({ layout: "ab_textandpicture", title: photoHeading, body: pages.shift() || "", missingPhotoText:t.noPhoto, images: [photo.path] });
          if (pages.length) textSlides(photoHeading, pages);
        }
      }
    }
    const actionLines = [];
    for (const action of view.actions || []) {
      const fields = ["**" + action.text + "**", joined([labelled(t.chapter,action.chapter), action.questionId, labelled(t.priority, action.priority)]),
        joined([labelled(t.owner,action.owner), labelled(t.due,action.due)]),
        [labelled(t.check,action.verification),action.verificationDate].filter(present).join(" "), labelled(t.evidence,action.evidence)].filter(present);
      if (actionLines.length) actionLines.push("");
      actionLines.push(...fields);
    }
    if (actionLines.length) textSlides(t.actions, actionLines);
    return slides.map(slide => ({...slide, explicitBullets:true}));
  };

  const embeddedScores = ({rows, t}) => {
    const xlsx = window.XLSX;
    if (!xlsx?.utils?.aoa_to_sheet) throw new Error("SheetJS is required for editable PowerPoint chart data.");
    const sheet = xlsx.utils.aoa_to_sheet([[t.chapter,t.firm,t.observer],...rows.map(r => [
      r.displayLabel || r.label || r.id, Number.isFinite(r.company) ? r.company/100 : null,
      Number.isFinite(r.consultant) ? r.consultant/100 : null,
    ])]);
    for (let row = 2; row <= rows.length + 1; row += 1) {
      for (const col of ["B","C"]) if (sheet[col+row]) sheet[col+row].z = "0.0%";
    }
    sheet["!cols"] = [{wch:45},{wch:18},{wch:18}];
    const wb = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(wb,sheet,"Profil");
    return new Uint8Array(xlsx.write(wb,{type:"array",bookType:"xlsx"}));
  };

  const radarXml = ({rows,t,locale}) => {
    const categories = rows.map(r => r.displayLabel || r.label || r.id);
    const axisText = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1150"/></a:pPr><a:endParaRPr lang="'+locale+'"/></a:p></c:txPr>';
    const cache = (vals) => '<c:ptCount val="' + vals.length + '"/>' +
      vals.map((v,i) => present(v) ? '<c:pt idx="'+i+'"><c:v>'+escape(v)+'</c:v></c:pt>' : "").join("");
    const series = [[t.firm,"company","B","16648C","square"],[t.observer,"consultant","C","B94F1C","diamond"]].map(
      ([name,key,col,color,symbol],i) => {
        const vals = rows.map(r => Number.isFinite(r[key]) ? r[key]/100 : null);
        const end = rows.length+1, rgb = '<a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill>';
        return '<c:ser><c:idx val="'+i+'"/><c:order val="'+i+'"/><c:tx><c:strRef><c:f>Profil!$'+col+'$1</c:f><c:strCache>'+cache([name])+'</c:strCache></c:strRef></c:tx>'+
          '<c:spPr><a:ln w="25400">'+rgb+'</a:ln></c:spPr><c:marker><c:symbol val="'+symbol+'"/><c:size val="6"/><c:spPr>'+rgb+'<a:ln>'+rgb+'</a:ln></c:spPr></c:marker>'+
          '<c:cat><c:strRef><c:f>Profil!$A$2:$A$'+end+'</c:f><c:strCache>'+cache(categories)+'</c:strCache></c:strRef></c:cat>'+
          '<c:val><c:numRef><c:f>Profil!$'+col+'$2:$'+col+'$'+end+'</c:f><c:numCache><c:formatCode>0%</c:formatCode>'+cache(vals)+'</c:numCache></c:numRef></c:val></c:ser>';
      }).join("");
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="'+chart+'" xmlns:a="'+drawing+'" xmlns:r="'+relations+'"><c:lang val="'+locale+'"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'+
      '<c:radarChart><c:radarStyle val="marker"/>'+series+'<c:axId val="1"/><c:axId val="2"/></c:radarChart>'+
      '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'+axisText+'<c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/></c:catAx>'+
      '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:max val="1"/><c:min val="0"/></c:scaling><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="B1C0C8"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="0%" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:crossAx val="1"/><c:crosses val="autoZero"/><c:majorUnit val="0.25"/></c:valAx></c:plotArea>'+
      '<c:legend><c:legendPos val="b"/><c:layout/><c:overlay val="0"/>'+axisText+'</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'+
      '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>';
  };
  const graphicFrame = (bounds,relId) =>
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="50" name="ASA Radar"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'+
    '<p:xfrm><a:off x="'+bounds.x+'" y="'+bounds.y+'"/><a:ext cx="'+bounds.cx+'" cy="'+bounds.cy+'"/></p:xfrm>'+
    '<a:graphic><a:graphicData uri="'+chart+'"><c:chart xmlns:c="'+chart+'" r:id="'+relId+'"/></a:graphicData></a:graphic></p:graphicFrame>';
  window.AutoBerichtPptxV2 = { makePlan, embeddedScores, radarXml, graphicFrame };
})();
