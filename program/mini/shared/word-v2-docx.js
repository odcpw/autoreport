// Populate the editable native chapter template. Only complete marker paragraphs
// and excluded optional chapters are replaced. The surrounding Word layout survives.
(() => {
  const esc = value => window.AutoBerichtWordDocxXml.xmlEscape(String(value ?? "").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,""));
  const run = value => String(value ?? "").split(/\r?\n/).map((line,i) =>
    (i ? "<w:br/>" : "") + '<w:t xml:space="preserve">' + esc(line) + "</w:t>").join("");
  function paragraph(value,style="Normal",breakBefore=false) {
    return '<w:p><w:pPr><w:pStyle w:val="'+style+'"/>'+(breakBefore?"<w:pageBreakBefore/>":"")+'</w:pPr><w:r>'+run(value)+'</w:r></w:p>';
  }
  const contentsLink = (value,anchor) => '<w:p><w:pPr><w:pStyle w:val="Contents"/></w:pPr><w:hyperlink w:anchor="'+anchor+'"><w:r>'+run(value)+'</w:r></w:hyperlink></w:p>';
  function list(items,empty) {
    const a = items.filter(x=>String(x || "").trim());
    return a.length ? a.map(x=>paragraph("•  "+x,"ListText")).join("") : paragraph(empty,"Light");
  }
  function table(headers, rows, widths) {
    const cell = (value,index,head) => '<w:tc><w:tcPr><w:tcW w:w="'+widths[index]+'" w:type="dxa"/>'+
      (head?'<w:shd w:val="clear" w:color="auto" w:fill="DCE9ED"/>':"")+'<w:vAlign w:val="center"/></w:tcPr>'+
      paragraph(value,head?"TableHeader":"TableBody")+'</w:tc>';
    const border = ["top","left","bottom","right","insideH","insideV"].map(x=>'<w:'+x+' w:val="single" w:sz="4" w:color="D9D9D9"/>').join("");
    const margins = ["top","bottom","left","right"].map(x=>'<w:'+x+' w:w="76" w:type="dxa"/>').join("");
    return '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>'+border+'</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar>'+margins+'</w:tblCellMar></w:tblPr>'+
      '<w:tblGrid>'+widths.map(n=>'<w:gridCol w:w="'+n+'"/>').join("")+'</w:tblGrid>'+
      [headers,...rows].map((values,i)=>'<w:tr><w:trPr>'+(i===0?'<w:tblHeader/>':"")+'</w:trPr>'+values.map((v,j)=>cell(v,j,i===0)).join("")+'</w:tr>').join("")+'</w:tbl>';
  }
  // Two native comparison bars, with the precise score printed beside each row.
  // Empty ratings leave the scale unfilled; zero is shown as its own labelled value.
  function comparisonTable(chapter,labels,format) {
    const widths = [4000,1120,1120,1120,1120,1120];
    const values = [chapter.company,chapter.consultant];
    const rows = values.map((score,i) => [[labels.self,labels.assessor][i]+" · "+format(score),"","","","",""]);
    const xml = table(["","0 %","25 %","50 %","75 %","100 %"], rows, widths);
    let rowIndex=-1;
    return xml.replace(/<w:tr>.*?<\/w:tr>/gs, tr => {
      rowIndex++;
      const score=values[rowIndex-1];
      if(!Number.isFinite(score)) return tr;
      let col=-1;
      return tr.replace(/<w:tc>.*?<\/w:tc>/gs, tc => {
        col++;
        if(col<1 || (col-1)*25>score) return tc;
        const colour=rowIndex===1?"D5E6F4":"F2DCC9";
        return tc.replace("<w:vAlign",'<w:shd w:val="clear" w:color="auto" w:fill="'+colour+'"/><w:vAlign');
      });
    });
  }
  const plain = xml => [...xml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)]
    .map(m=>m[1]).join("").replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,"&");
  const paragraphs = /<w:p(?=[\s>])[^>]*>[\s\S]*?<\/w:p>/g;
  const textDecoder = new TextDecoder(), textEncoder = new TextEncoder();
  async function build({view,templateFile,readFile,imageToPng,getImageDimensions,notify=()=>{}}) {
    const l=view.labels, fr=view.locale==="fr", helper=window.AutoBerichtWordDocxXml;
    const zip=window.AutoBerichtWordDocxZip;
    const parts=new Map((await zip.unzipAllEntries(await templateFile.arrayBuffer())).map(part=>[part.name,part]));
    const read=name=>textDecoder.decode(parts.get(name)?.data);
    const write=(name,data)=>parts.set(name,{name,data:typeof data==="string"?textEncoder.encode(data):data,flags:parts.get(name)?.flags || 0});
    const docPart="word/document.xml", relPart="word/_rels/document.xml.rels";
    let doc=read(docPart), rels=read(relPart);
    if(!doc || !rels) throw new Error("Invalid Word template (.docx).");
    let lastDrawing=0;
    for(const name of parts.keys()) {
      if(!/^word\/(document|header\d+|footer\d+)\.xml$/.test(name)) continue;
      for(const match of read(name).matchAll(/<wp:docPr\b[^>]*?\bid="(\d+)"/g)) lastDrawing=Math.max(lastDrawing,Number(match[1]));
    }
    const company=view.meta.company || view.company.find(x=>/^(unternehmen und hauptsitz|entreprise et siège)/i.test(x.label))?.value || view.meta.projectName || l.firm;
    const slots=new Map(), body=[], chart=window.AutoBerichtSpiderChart;
    const finish=key=>{ slots.set(key+"_V2$$",body.join("")); body.length=0; };
    async function picture(blob,name,maxWidth,maxHeight) {
      const dim=await getImageDimensions(blob), ratio=Math.min(maxWidth/dim.width,maxHeight/dim.height);
      const id=helper.getNextRelId(rels), unique="asa-"+id+"-"+name;
      rels=helper.appendRelationship(rels,id,"media/"+unique);
      write("word/media/"+unique,new Uint8Array(await blob.arrayBuffer()));
      const xml=helper.drawingXml(id,unique,Math.round(dim.width*ratio*360000),Math.round(dim.height*ratio*360000),"center");
      return xml.replace('<wp:docPr id="1" name="Picture"/>','<wp:docPr id="'+(++lastDrawing)+'" name="'+esc(name)+'"/>');
    }
    const displayDate = value => /^\d{4}-\d{2}-\d{2}/.test(value || "") ? value.slice(0,10).split("-").reverse().join(".") : value;
    const pct = value => typeof value==="number" && Number.isFinite(value) ? new Intl.NumberFormat(view.locale+"-CH",{style:"percent",maximumFractionDigits:1}).format(value/100) : l.noScore;
    const bookmarkTitles = new Map();
    for (const part of doc.matchAll(paragraphs)) {
      const mark = part[0].match(/<w:bookmarkStart\b[^>]*w:name="(asa_[a-z0-9]+)"/);
      if(mark && plain(part[0])) bookmarkTitles.set(mark[1],plain(part[0]));
    }
    const detailTitles = view.chapters.map(c=>[c.id+"  "+c.title,"asa_ch"+c.id]);
    body.push(paragraph(company,"Heading2"));
    const address = [view.meta.address,[view.meta.plz,view.meta.city].filter(Boolean).join(" ")].filter(Boolean).join(", ");
    if (address) body.push(paragraph(address));
    const people=[view.meta.author || view.meta.moderator,view.meta.coModerator].filter(Boolean);
    if(people.length) body.push(paragraph(l.contact+" · "+people.join(", ")));
    if(view.meta.createdAt) body.push(paragraph((fr?"Projet créé le ":"Projekt angelegt am ")+displayDate(view.meta.createdAt)));
    if(view.meta.companyId) body.push(paragraph((fr?"N° d’entreprise":"Firmennummer")+" · "+view.meta.companyId));
    const logo = await readFile(view.meta.logoLargePath || "outputs/logo-large.png");
    if(logo) body.push(await picture(await imageToPng(logo),"logo.png",9,3));
    body.push(paragraph(l.sources,"Heading2"),paragraph(l.sourcesNote));
    finish("TITLE");
    for(const [title,anchor] of [[l.foreword,"asa_foreword"],[l.summary,"asa_summary"],[l.comparison,"asa_profile"],...detailTitles,[l.agreed,"asa_actions"]]) body.push(contentsLink(bookmarkTitles.get(anchor) || title,anchor));
    finish("CONTENTS");
    body.push(table([fr?"Abréviation":"Kürzel",fr?"Signification":"Bedeutung"],l.abbreviations,[1600,8000]));
    finish("GLOSSARY");
    body.push(paragraph(l.basis),paragraph(l.limits),paragraph(l.priorities,"Heading2"));
    body.push(table([l.priority,fr?"Signification pour le plan d’action":"Bedeutung für die Planung"],l.legend.map((x,i)=>[String(i+1),x]),[1400,8200]));
    const data = view.company.filter(x=>String(x.value || "").trim() && !/^(unternehmen und hauptsitz|entreprise et siège)/i.test(x.label));
    if(data.length) {
      body.push(paragraph(fr?"Renseignements sur l’entreprise":"Angaben zur Firma","Heading2"),table([fr?"Rubrique":"Thema",fr?"Indication de l’entreprise":"Angabe der Firma"],data.map(x=>[x.label,x.value]),[3800,5800]));
    }
    finish("FRONT");
    if(view.context) body.push(paragraph(view.context));
    for(const s of view.summary) body.push(paragraph(s.title,"Heading2"),list(s.items,l.absent));
    finish("SUMMARY");
    body.push(paragraph(l.comparisonNote,"Light"));
    const charts=[[l.core,view.profiles.core]];
    if(view.scope==="all") charts.push([l.extended,view.profiles.extended]);
    for(const [label,rows] of charts) {
      body.push(paragraph(label,"Heading2"));
      if(!rows.some(x=>x.company!=null || x.consultant!=null)) {body.push(paragraph(l.noChart,"Light"));continue;}
      const blob=await chart.drawToBlob(rows,{width:760,height:500,dpr:2,v2:true,companyLabel:company,suvaLabel:"Suva",type:"image/png"});
      body.push(await picture(blob,rows.length>11?"profil-13.png":"profil-11.png",15,8.9));
    }
    finish("COMPARISON");
    for(const c of view.chapters) {
      body.push(comparisonTable(c,l,pct));
      if(c.overrideReason) body.push(paragraph(l.adjust+" · "+c.overrideReason,"Light"));
      if(c.findings.length) body.push(paragraph(l.findings,"Heading2"),list(c.findings,l.absent));
      finish("CHAPTER"+c.id);
      body.push(list(c.positive,l.absent));
      finish("POSITIVE"+c.id);
      body.push(list(c.improvements,l.absent));
      if(c.evidence.length) body.push(paragraph(l.evidence,"Heading2"),list(c.evidence,l.absent));
      finish("IMPROVE"+c.id);
      const agreed=view.actions.filter(a=>a.chapter===c.id);
      const solutions=c.measures.map(x=>[x.text,x.priority||"—"]);
      if(solutions.length) body.push(table([l.action,l.priority],solutions,[8660,940]));
      else body.push(paragraph(l.absent,"Light"));
      if(agreed.length) body.push(paragraph(l.agreed,"Heading2"),table([l.action,l.priority,l.owner,l.due],
        agreed.map(a=>[a.text,a.priority||"—",a.owner||"—",displayDate(a.due)||"—"]),[4950,1000,2100,1550]));
      finish("SOLUTIONS"+c.id);
      if(c.id==="4") {
        if(c.observations.length) body.push(table([l.sampleFinding,l.action,l.priority],c.observations.map(o=>[[o.text,o.source].filter(Boolean).join("\n"),o.measure||"—",o.priority||"—"]),[4500,4050,1050]));
        else body.push(paragraph(l.absent,"Light"));
        finish("SAMPLES4");
      }
      for(const p of c.photos) {
        const caption=[l.photo+" "+p.number,p.questionId,p.notes].filter(Boolean).join(" · ");
        let img;
        try {
          const file=await readFile(p.path);
          if(file) img=await picture(await imageToPng(file),"beleg.png",13.6,8.5);
        } catch(err) {notify(l.photoUnavailable+" "+p.path+": "+err.message);}
        body.push(img ? img.replace("<w:pPr>","<w:pPr><w:keepNext/>") : paragraph(l.photoUnavailable,"Light"),paragraph(caption,"Light"));
      }
      finish("PHOTOS"+c.id);
    }
    if(view.actions.length) {
      const rows=view.actions.map(a=>[[a.questionId || (a.chapter ? l.chapter+" "+a.chapter : ""),a.text].filter(Boolean).join("\n"),a.priority||"—",
        [a.owner,displayDate(a.due)].filter(Boolean).join("\n")||"—",[a.verification,displayDate(a.verificationDate)].filter(Boolean).join("\n")||"—"]);
      body.push(table([l.action,l.priority,l.owner+" / "+l.due,l.review],rows,[3800,1000,2050,2750]));
    } else body.push(paragraph(l.absent));
    finish("ACTIONPLAN");
    // Match template content only. A literal placeholder in a consultant's own
    // note must never be interpreted as a second instruction to the renderer.
    for(const id of [12,13]) {
      const from="BEGIN"+id+"_V2$$",to="END"+id+"_V2$$";
      if(view.scope==="core") {
        const blocks=[...doc.matchAll(paragraphs)];
        const start=blocks.find(p=>plain(p[0])===from),end=blocks.find(p=>plain(p[0])===to);
        if(!start || !end || start.index>=end.index) throw new Error("Word: "+from+" / "+to);
        doc=doc.slice(0,start.index)+doc.slice(end.index+end[0].length);
      } else { slots.set(from,""); slots.set(to,""); }
    }
    const used=new Set();
    doc=doc.replace(paragraphs,p=>{
      const text=plain(p).trim();
      if(!/^[A-Z]+\d*_V2\$\$$/.test(text)) return p;
      if(!slots.has(text)) throw new Error("Unknown Word template field: "+text);
      used.add(text);
      return slots.get(text);
    });
    for(const key of slots.keys()) {
      if(!used.has(key)) throw new Error((fr?"Champ manquant dans le modèle Word : ":"Feld in der Word-Vorlage fehlt: ")+key);
    }
    write(docPart,doc);
    write(relPart,rels);
    write("[Content_Types].xml",helper.ensurePngContentType(read("[Content_Types].xml")));
    return zip.buildZipStore([...parts.values()]);
  }
  window.AutoBerichtWordV2 = {build};
})();
