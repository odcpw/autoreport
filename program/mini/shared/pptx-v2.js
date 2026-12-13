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

  const makePlan = ({ project, view, omitPhotos, photoLayout }) => {
    const locale = view.locale?.startsWith("fr") ? "fr-CH" : "de-CH";
    const t = labels[locale.slice(0, 2)];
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
    const cover = [t.title, meta.projectId === "seed-import" ? "" : labelled(t.project, meta.projectId), [meta.address,
      [meta.plz, meta.city].filter(present).join(" ")].filter(present).join(", ")].filter(present);
    slides.push({ layout: "ab_titleandtext", title, body: cover.join("\n"), images: [] });
    if (view.context) textSlides(t.context, [view.context]);
    if (view.summary.length) textSlides(t.summary, view.summary.map(bullet));
    const rows = view.profiles;
    if (rows.length) {
      slides.push({layout:"ab_titleandtext", title:t.profile + " 1–10", images:[], radar:{rows,t,locale}});
    }
    let observation = 0;
    for (const ch of view.chapters) {
      const field = ch.id === "4.8";
      if (field && !observation) {
        slides.push({layout:"ab_chapterorange", title:ch.sections[0].title, body:"", images:[]});
      }
      const chapterTitle = field
        ? t.observation + " " + (++observation) + "  " + ch.title
        : ch.id + " " + ch.title;
      const body = [];
      if (Number.isFinite(ch.company) || Number.isFinite(ch.consultant)) {
        body.push(joined([labelled(t.firm, score(ch.company, t, locale)), labelled(t.observer, score(ch.consultant, t, locale))]));
      }
      for (const part of ch.sections) {
        if (field) body.push(...part.lines);
        else section(body, part.title, part.lines);
      }
      const pictures = omitPhotos ? [] : [...ch.photos];
      if (field && pictures.length && body.length) {
        const pages = paginate(body, 42, 10);
        slides.push({layout:"ab_textandpicture", title:chapterTitle, body:pages.shift(),
          missingPhotoText:t.noPhoto, images:[pictures.shift()]});
        pages.forEach(text => textSlides(chapterTitle, [text]));
      } else if (body.length) textSlides(chapterTitle, body);
      while (pictures.length) {
        const images = pictures.splice(0, 6);
        slides.push({layout:photoLayout(images.length), title:chapterTitle, body:"",
          missingPhotoText:t.noPhoto, images});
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
