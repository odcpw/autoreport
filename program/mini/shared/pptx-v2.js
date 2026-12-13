/* ASA-specific content for the common Berichtsbesprechung template. */
(() => {
  const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const labels = {
    de: {
      firm:"Firma", observer:"Suva", chapter:"Kapitel", priority:"Priorität",
      actions:"Vereinbarte Massnahmen", owner:"Verantwortlich", due:"Termin",
      check:"Wirksamkeitskontrolle", evidence:"Nachweise", noPhoto:"Bilddatei im Projektordner nicht verfügbar.",
    },
    fr: {
      firm:"Entreprise", observer:"Suva", chapter:"Chapitre", priority:"Priorité",
      actions:"Mesures convenues", owner:"Responsable", due:"Échéance",
      check:"Vérification de l’efficacité", evidence:"Justificatifs", noPhoto:"Fichier image indisponible dans le dossier du projet.",
    },
  };

  const present = (value) => value != null && String(value).trim() !== "";
  const scalar = (value) => value == null ? "" : String(value).trim();
  const escape = (text) => String(text ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  const joined = (fields) => fields.filter(present).join("    ");
  const labelled = (key, value) => present(value) ? key + " " + scalar(value) : "";

  const profile = (view) => {
    const locale = view.locale.startsWith("fr") ? "fr-CH" : "de-CH";
    const t = {...labels[locale.slice(0, 2)]};
    if (view.meta.company) t.firm = view.meta.company;
    const rows = view.profiles.map(row => {
      const chapter = view.chapters.find(c => c.id === String(row.id));
      return chapter ? {...row, displayLabel:chapter.id + ". " + chapter.title} : row;
    });
    return {rows, t, locale};
  };

  // The template normally takes three items per slide. Wrap long chapter
  // paragraphs over additional pages before they run into the footer.
  const findingPages = (items, width = 80) => {
    const pages = [];
    let page = [], used = 0;
    const flush = () => {
      if (page.length) pages.push(page.join("\n\n"));
      page = []; used = 0;
    };
    for (const item of items) {
      const lines = [];
      for (const word of item.trim().split(/\s+/)) {
        if (!lines.length || lines.at(-1).length + 1 + word.length > width) lines.push(word);
        else lines[lines.length - 1] += " " + word;
      }
      if (page.length === 3 || used + lines.length > 13) flush();
      while (lines.length > 13) pages.push(lines.splice(0, 13).join(" "));
      if (lines.length) {
        page.push(lines.join(" "));
        used += lines.length + 1;
      }
    }
    flush();
    return pages;
  };

  const actionSlides = (actions, t) => actions.map(action => {
    const fields = ["**" + action.text + "**", joined([labelled(t.chapter,action.chapter), action.questionId, labelled(t.priority, action.priority)]),
      joined([labelled(t.owner,action.owner), labelled(t.due,action.due)]),
      [labelled(t.check,action.verification),action.verificationDate].filter(present).join(" "), labelled(t.evidence,action.evidence)].filter(present);
    return {layout:"ab_titleandtext", title:t.actions, body:fields.join("\n"), images:[], explicitBullets:true};
  });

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
    const series = [[t.firm,"company","B","2563EB","square"],[t.observer,"consultant","C","DC2626","circle"]].map(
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
  window.AutoBerichtPptxV2 = { profile, findingPages, actionSlides, embeddedScores, radarXml, graphicFrame };
})();
