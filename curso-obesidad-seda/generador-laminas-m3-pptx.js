// Láminas de las clases M3 · C1 (Farmacoterapia para obesidad) y M3 · C2 (Agonistas del
// receptor de GLP-1). Ambas las dicta la Dra. Omidres Pérez de Carvelli (07/12/2026): M3 · C1
// quedó vacante el 12/11 cuando el Dr. Vanegas la dejó.
//
// Mismo diseño que SEDA_Plantilla_Ponentes.pptx (plantilla-ponentes-generador.js).
// Referencias: verificadas en PubMed el 07/12/2026 (título, revista, volumen, páginas, DOI) y
// comprobadas contra la lista de retractaciones. Cada cifra se copió del resumen publicado.
// Excluida a propósito: Shi Q et al. Lancet 2022;399:259-69 (metaanálisis en red), que PubMed
// marca como «Retracted Publication».
// (FT) = dato de ficha técnica, no de un artículo: verificar con la ficha aprobada por ARCSA.
// Solo denominaciones genéricas: un auspiciante comercializa un agonista de GLP-1.
//
// Uso:  NODE_PATH=<carpeta con pptxgenjs> node generador-laminas-m3-pptx.js
// Salida: SEDA_Laminas_M3C1_Farmacoterapia.pptx · SEDA_Laminas_M3C2_GLP1.pptx

const pptxgen = require("pptxgenjs");

const TEAL="0D5A62", TEAL2="094247", GOLD="B8852B", MINT="C8E1DF",
      PALE="EDF5F4", WARM="FBF1DC", INK="1A2325", GREY="5F7073", W="FFFFFF", RED="9C0006";
const F="Arial";

const PONENTE="Dra. Omidres Pérez de Carvelli";
const CURSO="Curso virtual de actualización en obesidad, diabetes, nutrición clínica y salud digital  ·  SEDA";

function nuevo(titulo){
  const p=new pptxgen();
  p.layout="LAYOUT_16x9";
  p.author=PONENTE; p.company="SEDA"; p.title=titulo;
  return p;
}

// ---------------- piezas ----------------
function encabezado(s,txt,sub){
  s.background={color:W};
  s.addShape("rect",{x:0,y:0,w:0.16,h:5.625,fill:{color:TEAL}});
  s.addText(txt,{x:0.6,y:0.36,w:8.9,h:0.6,fontFace:F,fontSize:24,bold:true,color:TEAL,
    isTextBox:true,margin:0,fit:"shrink"});
  if(sub) s.addText(sub,{x:0.6,y:0.98,w:8.9,h:0.3,fontFace:F,fontSize:11.5,color:GREY,
    italic:true,isTextBox:true,margin:0});
}
function pie(s,n,fuente){
  if(fuente) s.addText(fuente,{x:0.6,y:4.86,w:8.8,h:0.26,fontFace:F,fontSize:7.5,color:GREY,
    isTextBox:true,margin:0});
  s.addText(CURSO,{x:0.6,y:5.18,w:7.8,h:0.24,fontFace:F,fontSize:7.5,color:GREY,isTextBox:true,margin:0});
  s.addText(String(n),{x:9.0,y:5.18,w:0.45,h:0.24,fontFace:F,fontSize:9,color:GOLD,bold:true,
    align:"right",isTextBox:true,margin:0});
}
function vinetas(s,items,o){
  o=o||{};
  s.addText(items.map((t,i)=>({text:t,options:{bullet:{indent:14},breakLine:i<items.length-1}})),
    {x:o.x||0.6,y:o.y||1.5,w:o.w||8.8,h:o.h||3.2,fontFace:F,fontSize:o.fs||14,color:INK,
     paraSpaceAfter:o.sp||8,valign:"top",isTextBox:true,margin:0,fit:"shrink"});
}
function caja(s,x,y,w,h,txt,o){
  o=o||{};
  s.addShape("roundRect",{x,y,w,h,fill:{color:o.fondo||PALE},rectRadius:0.08,
    line:{color:o.borde||MINT,width:1}});
  s.addText(txt,{x:x+0.2,y:y+0.12,w:w-0.4,h:h-0.24,fontFace:F,fontSize:o.fs||12,
    color:o.color||TEAL2,bold:!!o.bold,valign:o.valign||"middle",align:o.align||"left",
    isTextBox:true,margin:0,fit:"shrink"});
}
function tarjetas(s,cards,y,h){
  const n=cards.length, gap=0.2, w=(8.8-gap*(n-1))/n;
  cards.forEach(([t,c],i)=>{
    const x=0.6+i*(w+gap);
    s.addShape("roundRect",{x,y,w,h,fill:{color:PALE},rectRadius:0.1,line:{color:MINT,width:1}});
    s.addShape("ellipse",{x:x+0.2,y:y+0.2,w:0.42,h:0.42,fill:{color:GOLD}});
    s.addText(String(i+1),{x:x+0.2,y:y+0.2,w:0.42,h:0.42,fontFace:F,fontSize:14,bold:true,
      color:W,align:"center",valign:"middle",isTextBox:true,margin:0});
    s.addText(t,{x:x+0.75,y:y+0.2,w:w-0.9,h:0.45,fontFace:F,fontSize:13,bold:true,color:TEAL2,
      valign:"middle",isTextBox:true,margin:0,fit:"shrink"});
    s.addText(c,{x:x+0.2,y:y+0.78,w:w-0.4,h:h-0.95,fontFace:F,fontSize:11,color:INK,
      valign:"top",isTextBox:true,margin:0,fit:"shrink"});
  });
}
function cifras(s,items,y){
  // items: [cifra, etiqueta, colorCifra]
  const n=items.length, gap=0.2, w=(8.8-gap*(n-1))/n;
  items.forEach(([c,t,col],i)=>{
    const x=0.6+i*(w+gap);
    s.addShape("roundRect",{x,y,w,h:1.55,fill:{color:i%2?W:PALE},rectRadius:0.1,line:{color:MINT,width:1}});
    s.addText(c,{x,y:y+0.12,w,h:0.75,fontFace:F,fontSize:30,bold:true,color:col||TEAL,
      align:"center",valign:"middle",isTextBox:true,margin:0,fit:"shrink"});
    s.addText(t,{x:x+0.15,y:y+0.88,w:w-0.3,h:0.6,fontFace:F,fontSize:10.5,color:INK,
      align:"center",valign:"top",isTextBox:true,margin:0,fit:"shrink"});
  });
}
function tabla(s,filas,o){
  o=o||{};
  const cab=filas[0].map(t=>({text:t,options:{bold:true,color:W,fill:{color:TEAL},fontSize:o.fsh||11}}));
  const cuerpo=filas.slice(1).map((f,i)=>f.map((t,j)=>({text:t,options:{
    fill:{color:i%2?W:PALE},bold:j===0,color:j===0?TEAL2:INK,fontSize:o.fs||11}})));
  s.addTable([cab,...cuerpo],{x:o.x||0.6,y:o.y||1.45,w:o.w||8.8,colW:o.colW,fontFace:F,
    border:{type:"solid",pt:0.5,color:MINT},valign:"middle",margin:[3,5,3,5],autoPage:false});
}
function portada(p,titulo,modulo,notas){
  const s=p.addSlide(); s.background={color:TEAL2};
  s.addShape("ellipse",{x:8.05,y:-1.25,w:3.6,h:3.6,fill:{color:TEAL,transparency:55}});
  s.addShape("ellipse",{x:-1.1,y:3.5,w:2.9,h:2.9,fill:{color:TEAL,transparency:65}});
  s.addText("SOCIEDAD DE ENDOCRINOLOGÍA Y DIABETES DEL AUSTRO",{x:0.75,y:0.62,w:8.5,h:0.3,
    fontFace:F,fontSize:10,bold:true,color:MINT,charSpacing:1.6,isTextBox:true,margin:0});
  s.addText(titulo,{x:0.75,y:1.4,w:8.3,h:1.5,fontFace:F,fontSize:34,bold:true,color:W,
    valign:"middle",isTextBox:true,margin:0,fit:"shrink"});
  s.addShape("roundRect",{x:0.75,y:3.05,w:2.05,h:0.4,fill:{color:GOLD},rectRadius:0.06});
  s.addText(modulo,{x:0.75,y:3.05,w:2.05,h:0.4,fontFace:F,fontSize:10,bold:true,color:W,
    align:"center",valign:"middle",isTextBox:true,margin:0});
  s.addText(PONENTE,{x:0.75,y:3.72,w:8.2,h:0.36,fontFace:F,fontSize:17,bold:true,color:W,isTextBox:true,margin:0});
  s.addText("Medicina Interna · Endocrinología y Metabolismo · Cuenca, Ecuador",{x:0.75,y:4.12,w:8.2,h:0.32,
    fontFace:F,fontSize:12,color:MINT,isTextBox:true,margin:0});
  s.addText("Programa de educación continua  ·  Noviembre 2026 – enero 2027",{x:0.75,y:4.82,w:8.5,h:0.3,
    fontFace:F,fontSize:10,color:MINT,isTextBox:true,margin:0});
  s.addNotes(notas);
}
function datosPonente(p,n){
  const s=p.addSlide(); encabezado(s,"Datos de la ponente","Diapositiva obligatoria");
  s.addShape("roundRect",{x:0.6,y:1.5,w:2.65,h:3.1,fill:{color:PALE},rectRadius:0.1,line:{color:MINT,width:1}});
  s.addText("Fotografía\nprofesional",{x:0.6,y:1.5,w:2.65,h:3.1,fontFace:F,fontSize:12,color:GREY,
    align:"center",valign:"middle",italic:true,isTextBox:true,margin:0});
  const d=[["Nombre","Dra. Omidres Pérez de Carvelli"],
           ["Especialidad","Medicina Interna · Endocrinología y Metabolismo"],
           ["Institución","[completar]"],
           ["Ciudad y país","Cuenca, Ecuador"],
           ["En este curso","Coordinadora docente · Sociedad de Endocrinología y Diabetes del Austro"]];
  let y=1.55;
  d.forEach(([k,v])=>{
    s.addText(k,{x:3.55,y,w:5.85,h:0.26,fontFace:F,fontSize:12,bold:true,color:TEAL2,isTextBox:true,margin:0});
    s.addText(v,{x:3.55,y:y+0.27,w:5.85,h:0.28,fontFace:F,fontSize:12,color:INK,isTextBox:true,margin:0});
    y+=0.62;
  });
  pie(s,n);
  s.addNotes("Insertar la fotografía y completar la institución, tal como deben figurar en el certificado. La matriz del curso tiene ese dato vacío.");
}
function conflicto(p,n,extra){
  const s=p.addSlide(); encabezado(s,"Declaración de conflicto de interés","Diapositiva obligatoria · se muestra y se lee en voz alta");
  caja(s,0.6,1.5,8.8,1.25,"Soy socia (50 %) y Presidenta de Omisalud Cía. Ltda., empresa que opera la plataforma saludelearning.com, donde se dicta este curso. La contratación y el cobro se hacen con la compañía; no recibo pago personal por el curso. La docencia es ad honorem.",{fs:12.5,color:INK,fondo:PALE});
  caja(s,0.6,2.95,8.8,0.95,"No tengo vínculos personales (honorarios, consultorías, investigación ni viajes) con los laboratorios que comercializan los fármacos de esta clase en los últimos 24 meses.",{fs:12.5,color:INK,fondo:W});
  s.addText(extra,{x:0.6,y:4.1,w:8.8,h:0.55,fontFace:F,fontSize:11,bold:true,color:TEAL2,isTextBox:true,margin:0,fit:"shrink"});
  pie(s,n);
  s.addNotes("Texto tomado de su declaración de conflicto de interés del expediente (conflictos-de-interes-expediente.md, sección 12). ANTES DE GRABAR: confirmar la segunda frase. La declaración del expediente solo cubre a los tres auspiciantes del curso; esta lámina la amplía a todos los laboratorios de los fármacos de la clase. Si hubiera algún vínculo, reemplazarla.");
}
function objetivos(p,n,obs){
  const s=p.addSlide(); encabezado(s,"Objetivos de aprendizaje","Al terminar esta clase, el participante podrá:");
  obs.forEach((t,i)=>{
    const y=1.5+i*1.06;
    s.addShape("roundRect",{x:0.6,y,w:8.8,h:0.9,fill:{color:PALE},rectRadius:0.08,line:{color:MINT,width:1}});
    s.addShape("ellipse",{x:0.86,y:y+0.23,w:0.44,h:0.44,fill:{color:TEAL}});
    s.addText(String(i+1),{x:0.86,y:y+0.23,w:0.44,h:0.44,fontFace:F,fontSize:16,bold:true,color:W,
      align:"center",valign:"middle",isTextBox:true,margin:0});
    s.addText(t,{x:1.48,y:y+0.12,w:7.75,h:0.66,fontFace:F,fontSize:13,color:INK,valign:"middle",
      isTextBox:true,margin:0,fit:"shrink"});
  });
  pie(s,n);
  s.addNotes("Leer los tres objetivos. Son los mismos que se evalúan al final del módulo.");
}
function caso(p,n,bloques,notas){
  const s=p.addSlide(); encabezado(s,"Caso clínico","Caso ilustrativo, construido para la clase · no corresponde a un paciente real");
  bloques.forEach(([t,c],i)=>{
    const col=i%2,row=Math.floor(i/2),x=0.6+col*4.5,y=1.45+row*1.62;
    s.addShape("roundRect",{x,y,w:4.3,h:1.45,fill:{color:PALE},rectRadius:0.08,line:{color:MINT,width:1}});
    s.addText(t,{x:x+0.22,y:y+0.12,w:3.85,h:0.3,fontFace:F,fontSize:13,bold:true,color:TEAL2,isTextBox:true,margin:0});
    s.addText(c,{x:x+0.22,y:y+0.45,w:3.85,h:0.92,fontFace:F,fontSize:11,color:INK,valign:"top",
      isTextBox:true,margin:0,fit:"shrink"});
  });
  pie(s,n);
  s.addNotes(notas);
}
function mensajes(p,n,ms,notas){
  const s=p.addSlide(); encabezado(s,"Mensajes para llevar a casa");
  ms.forEach((t,i)=>{
    const y=1.35+i*1.12;
    s.addShape("roundRect",{x:0.6,y,w:8.8,h:0.96,fill:{color:TEAL},rectRadius:0.08});
    s.addShape("ellipse",{x:0.88,y:y+0.26,w:0.44,h:0.44,fill:{color:GOLD}});
    s.addText(String(i+1),{x:0.88,y:y+0.26,w:0.44,h:0.44,fontFace:F,fontSize:16,bold:true,color:W,
      align:"center",valign:"middle",isTextBox:true,margin:0});
    s.addText(t,{x:1.5,y:y+0.1,w:7.7,h:0.76,fontFace:F,fontSize:13,bold:true,color:W,valign:"middle",
      isTextBox:true,margin:0,fit:"shrink"});
  });
  pie(s,n);
  s.addNotes(notas);
}
function bibliografia(p,n,refs,desde,hasta,titulo){
  const s=p.addSlide(); encabezado(s,titulo||"Bibliografía","Formato Vancouver · verificadas en PubMed el 07/12/2026");
  const sel=refs.slice(desde,hasta);
  s.addText(sel.map((r,i)=>({text:`${desde+i+1}. ${r}`,options:{breakLine:i<sel.length-1}})),
    {x:0.6,y:1.42,w:8.8,h:3.4,fontFace:F,fontSize:8.6,color:INK,paraSpaceAfter:4,valign:"top",
     isTextBox:true,margin:0,fit:"shrink"});
  pie(s,n);
  s.addNotes("Referencias comprobadas una a una en PubMed (título, revista, volumen, páginas y DOI) y contra la lista de publicaciones retractadas.");
}
function cierre(p,puente){
  const s=p.addSlide(); s.background={color:TEAL2};
  s.addShape("ellipse",{x:-1.3,y:-1.3,w:3.4,h:3.4,fill:{color:TEAL,transparency:60}});
  s.addShape("ellipse",{x:7.9,y:3.3,w:3.3,h:3.3,fill:{color:TEAL,transparency:60}});
  s.addText("Gracias",{x:0.75,y:1.6,w:8.5,h:0.95,fontFace:F,fontSize:44,bold:true,color:W,isTextBox:true,margin:0});
  s.addText(PONENTE+"  ·  info@draomidresperez.com",{x:0.75,y:2.62,w:8.5,h:0.34,fontFace:F,fontSize:14,color:MINT,isTextBox:true,margin:0});
  s.addText(puente,{x:0.75,y:3.3,w:8.3,h:0.6,fontFace:F,fontSize:12,italic:true,color:W,isTextBox:true,margin:0,fit:"shrink"});
  s.addText("Sociedad de Endocrinología y Diabetes del Austro",{x:0.75,y:4.76,w:8.5,h:0.3,fontFace:F,
    fontSize:10,bold:true,color:MINT,charSpacing:1.2,isTextBox:true,margin:0});
  s.addNotes("Despedida y puente a la clase siguiente.");
}


// ---------------- complementos (07/12/2026) ----------------
function flecha(s,x1,y1,x2,y2){
  s.addShape("line",{x:Math.min(x1,x2),y:Math.min(y1,y2),w:Math.abs(x2-x1)||0.001,h:Math.abs(y2-y1)||0.001,
    flipH:x2<x1,line:{color:GREY,width:1.5,endArrowType:"triangle"}});
}
function nodo(s,x,y,w,h,txt,tipo){
  const est={ini:[TEAL,W],dec:[GOLD,W],acc:[PALE,TEAL2],fin:[TEAL2,W],alt:[WARM,INK]}[tipo||"acc"];
  s.addShape(tipo==="dec"?"diamond":"roundRect",{x,y,w,h,fill:{color:est[0]},rectRadius:0.08,
    line:{color:tipo==="acc"||tipo==="alt"?MINT:est[0],width:1}});
  s.addText(txt,{x:x+(tipo==="dec"?0.25:0.1),y,w:w-(tipo==="dec"?0.5:0.2),h,fontFace:F,fontSize:10,bold:true,
    color:est[1],align:"center",valign:"middle",isTextBox:true,margin:0,fit:"shrink"});
}
function separador(p,titulo,sub){
  const s=p.addSlide(); s.background={color:TEAL2};
  s.addText("MATERIAL COMPLEMENTARIO",{x:0.75,y:1.6,w:8.5,h:0.35,fontFace:F,fontSize:12,bold:true,color:GOLD,
    charSpacing:2,isTextBox:true,margin:0});
  s.addText(titulo,{x:0.75,y:2.0,w:8.5,h:0.8,fontFace:F,fontSize:30,bold:true,color:W,isTextBox:true,margin:0});
  s.addText(sub,{x:0.75,y:2.9,w:8.3,h:0.8,fontFace:F,fontSize:13,color:MINT,isTextBox:true,margin:0,fit:"shrink"});
  s.addNotes("Estas láminas no forman parte de los 30 minutos grabados: son para publicar junto con la clase en el aula virtual (repaso, autoevaluación y material para pacientes).");
}
function mapa(p,n,centro,ramas,fuente){
  const s=p.addSlide(); encabezado(s,"Resumen visual","La clase en una lámina");
  const cx=3.75,cy=2.55,cw=2.5,ch=1.0;
  const pos=[[0.6,1.4],[6.6,1.4],[0.6,3.55],[6.6,3.55]];
  ramas.forEach(([t,c],i)=>{
    const [x,y]=pos[i], w=2.8, h=1.2;
    const x1=i%2?x:x+w, y1=y+h/2, x2=i%2?cx+cw*0.85:cx+cw*0.15, y2=cy+ch/2;
    s.addShape("line",{x:Math.min(x1,x2),y:Math.min(y1,y2),w:Math.abs(x2-x1),h:Math.abs(y2-y1)||0.001,
      flipV:(x2-x1)*(y2-y1)<0,line:{color:MINT,width:2}});
    s.addShape("roundRect",{x,y,w,h,fill:{color:i%2?WARM:PALE},rectRadius:0.1,line:{color:i%2?GOLD:TEAL,width:1.2}});
    s.addText(t,{x:x+0.12,y:y+0.08,w:w-0.24,h:0.3,fontFace:F,fontSize:12,bold:true,color:TEAL2,isTextBox:true,margin:0});
    s.addText(c,{x:x+0.12,y:y+0.4,w:w-0.24,h:h-0.48,fontFace:F,fontSize:9.5,color:INK,valign:"top",
      isTextBox:true,margin:0,fit:"shrink"});
  });
  s.addShape("ellipse",{x:cx,y:cy,w:cw,h:ch,fill:{color:TEAL}});
  s.addText(centro,{x:cx+0.15,y:cy,w:cw-0.3,h:ch,fontFace:F,fontSize:13,bold:true,color:W,align:"center",
    valign:"middle",isTextBox:true,margin:0,fit:"shrink"});
  pie(s,n,fuente);
  s.addNotes("Lámina de repaso para el aula virtual. Cada dato está desarrollado y citado en las láminas de la clase.");
}
function preguntas(p,n,qs){
  let s=p.addSlide(); encabezado(s,"Autoevaluación","Elija una respuesta por pregunta");
  qs.forEach(([q,ops],i)=>{
    const y=1.3+i*0.72;
    s.addText(`${i+1}. ${q}`,{x:0.6,y,w:8.8,h:0.32,fontFace:F,fontSize:11.5,bold:true,color:TEAL2,isTextBox:true,margin:0,fit:"shrink"});
    s.addText(ops.map((o,j)=>`${"ABCD"[j]}) ${o}`).join("     "),{x:0.85,y:y+0.31,w:8.55,h:0.34,fontFace:F,
      fontSize:10.5,color:INK,isTextBox:true,margin:0,fit:"shrink"});
  });
  pie(s,n); s.addNotes("Preguntas para el aula virtual o para el examen del módulo. Las respuestas están en la lámina siguiente.");
  return s;
}
function respuestas(p,n,rs){
  const s=p.addSlide(); encabezado(s,"Respuestas","Con la fuente de cada una");
  tabla(s,[["Pregunta","Respuesta","Por qué"],...rs.map((r,i)=>[String(i+1),r[0],r[1]])],{colW:[1.0,1.2,6.6],fs:11,y:1.4});
  pie(s,n); s.addNotes("Clave de respuestas.");
}
function paciente(p,n,titulo,bloques,notas){
  const s=p.addSlide(); s.background={color:W};
  s.addShape("rect",{x:0,y:0,w:10,h:1.1,fill:{color:TEAL}});
  s.addText(titulo,{x:0.6,y:0.18,w:8.8,h:0.5,fontFace:F,fontSize:24,bold:true,color:W,isTextBox:true,margin:0});
  s.addText("Información para usted · Converse cualquier duda con su médico",{x:0.6,y:0.66,w:8.8,h:0.3,fontFace:F,
    fontSize:11,italic:true,color:MINT,isTextBox:true,margin:0});
  bloques.forEach(([ico,t,c],i)=>{
    const col=i%2,row=Math.floor(i/2),x=0.6+col*4.5,y=1.35+row*1.25;
    s.addShape("roundRect",{x,y,w:4.3,h:1.1,fill:{color:row===2?WARM:PALE},rectRadius:0.1,line:{color:MINT,width:1}});
    s.addText(ico,{x:x+0.12,y,w:0.6,h:1.1,fontFace:F,fontSize:24,align:"center",valign:"middle",isTextBox:true,margin:0});
    s.addText(t,{x:x+0.8,y:y+0.1,w:3.35,h:0.3,fontFace:F,fontSize:13,bold:true,color:TEAL2,isTextBox:true,margin:0});
    s.addText(c,{x:x+0.8,y:y+0.4,w:3.35,h:0.65,fontFace:F,fontSize:10.5,color:INK,valign:"top",isTextBox:true,margin:0,fit:"shrink"});
  });
  pie(s,n); s.addNotes(notas);
}


// ---------------- gráficos y cuadros comparativos (07/12/2026) ----------------
function barras(p,n,titulo,sub,cats,serieA,serieB,nomA,nomB,unidad,fuente,notas,o){
  o=o||{};
  const s=p.addSlide(); encabezado(s,titulo,sub);
  const data=[{name:nomA,labels:cats,values:serieA}];
  if(serieB) data.push({name:nomB,labels:cats,values:serieB});
  s.addChart("bar",data,{x:0.6,y:1.35,w:o.w||8.8,h:o.h||3.35,barDir:o.dir||"col",barGrouping:"clustered",
    chartColors:serieB?[TEAL,"B9C4C6"]:[TEAL],showLegend:!!serieB,legendPos:"t",legendFontSize:10,legendFontFace:F,
    showValue:true,dataLabelFontSize:10,dataLabelFontFace:F,dataLabelColor:INK,dataLabelFormatCode:o.fmt||'0.0',
    catAxisLabelFontSize:10,catAxisLabelFontFace:F,catAxisLabelColor:INK,valAxisHidden:true,valGridLine:{style:"none"},
    valAxisMinVal:o.min,valAxisMaxVal:o.max,barGapWidthPct:60});
  if(o.extra) caja(s,o.extra[0],o.extra[1],o.extra[2],o.extra[3],o.extra[4],{fs:11,fondo:WARM,color:INK});
  pie(s,n,fuente); s.addNotes(notas); return s;
}
function mapaCalor(p,n,titulo,sub,cols,filas,fuente,notas,leyenda){
  const s=p.addSlide(); encabezado(s,titulo,sub);
  const C={"++":["2E8B57",W],"+":["A8D5BA",INK],"=":["E3E7E8",INK],"!":["F3C77B",INK],"?":[W,GREY]};
  const cab=[{text:"",options:{fill:{color:W}}},...cols.map(c=>({text:c,options:{bold:true,color:W,fill:{color:TEAL},fontSize:10,align:"center"}}))];
  const cuerpo=filas.map(([nom,...cel])=>[{text:nom,options:{bold:true,color:TEAL2,fill:{color:PALE},fontSize:10.5}},
    ...cel.map(([k,t])=>({text:t,options:{fill:{color:C[k][0]},color:C[k][1],fontSize:8.5,align:"center",bold:k==="++"}}))]);
  s.addTable([cab,...cuerpo],{x:0.6,y:1.35,w:8.8,colW:[1.6,...cols.map(()=>7.2/cols.length)],fontFace:F,
    border:{type:"solid",pt:1,color:W},valign:"middle",margin:[2,3,2,3],autoPage:false});
  const L=leyenda||[["++","Beneficio con cifra en un ensayo"],["+","Mejoría significativa (sin cifra en el resumen) o por mecanismo"],["=","Neutro"],["!","Precaución"],["?","Sin datos en lo revisado"]];
  L.forEach(([k,t],i)=>{const x=0.6+i*1.78;
    s.addShape("rect",{x,y:4.6,w:0.22,h:0.18,fill:{color:C[k][0]},line:{color:MINT,width:0.5}});
    s.addText(t,{x:x+0.27,y:4.55,w:1.5,h:0.3,fontFace:F,fontSize:7.5,color:GREY,isTextBox:true,margin:0,fit:"shrink"});});
  pie(s,n,fuente); s.addNotes(notas); return s;
}

// =====================================================================
// M3 · C1 · FARMACOTERAPIA PARA OBESIDAD
// =====================================================================
const R1=[
 "Apovian CM, Aronne LJ, Bessesen DH, et al. Pharmacological management of obesity: an Endocrine Society clinical practice guideline. J Clin Endocrinol Metab. 2015;100(2):342-62. doi:10.1210/jc.2014-3415",
 "Grunvald E, Shah R, Hernaez R, et al. AGA clinical practice guideline on pharmacological interventions for adults with obesity. Gastroenterology. 2022;163(5):1198-225. doi:10.1053/j.gastro.2022.08.045",
 "Torgerson JS, Hauptman J, Boldrin MN, Sjöström L. XENical in the prevention of diabetes in obese subjects (XENDOS) study. Diabetes Care. 2004;27(1):155-61. doi:10.2337/diacare.27.1.155",
 "Aronne LJ, Wadden TA, Peterson C, et al. Evaluation of phentermine and topiramate versus phentermine/topiramate extended-release in obese adults. Obesity (Silver Spring). 2013;21(11):2163-71. doi:10.1002/oby.20584",
 "Gadde KM, Allison DB, Ryan DH, et al. Effects of low-dose, controlled-release, phentermine plus topiramate combination on weight and associated comorbidities in overweight and obese adults (CONQUER). Lancet. 2011;377(9774):1341-52. doi:10.1016/S0140-6736(11)60205-5",
 "Allison DB, Gadde KM, Garvey WT, et al. Controlled-release phentermine/topiramate in severely obese adults: a randomized controlled trial (EQUIP). Obesity (Silver Spring). 2012;20(2):330-42. doi:10.1038/oby.2011.330",
 "Garvey WT, Ryan DH, Look M, et al. Two-year sustained weight loss and metabolic benefits with controlled-release phentermine/topiramate in obese and overweight adults (SEQUEL). Am J Clin Nutr. 2012;95(2):297-308. doi:10.3945/ajcn.111.024927",
 "Greenway FL, Fujioka K, Plodkowski RA, et al. Effect of naltrexone plus bupropion on weight loss in overweight and obese adults (COR-I). Lancet. 2010;376(9741):595-605. doi:10.1016/S0140-6736(10)60888-4",
 "Hollander P, Gupta AK, Plodkowski R, et al. Effects of naltrexone sustained-release/bupropion sustained-release combination therapy on body weight and glycemic parameters in overweight and obese patients with type 2 diabetes. Diabetes Care. 2013;36(12):4022-9. doi:10.2337/dc13-0234",
 "Nissen SE, Wolski KE, Prcela L, et al. Effect of naltrexone-bupropion on major adverse cardiovascular events in overweight and obese patients with cardiovascular risk factors: a randomized clinical trial. JAMA. 2016;315(10):990-1004. doi:10.1001/jama.2016.1558",
 "Khera R, Murad MH, Chandar AK, et al. Association of pharmacological treatments for obesity with weight loss and adverse events: a systematic review and meta-analysis. JAMA. 2016;315(22):2424-34. doi:10.1001/jama.2016.7602",
 "Garvey WT, Ryan DH, Henry R, et al. Prevention of type 2 diabetes in subjects with prediabetes and metabolic syndrome treated with phentermine and topiramate extended release. Diabetes Care. 2014;37(4):912-21. doi:10.2337/dc13-1518",
 "Wadden TA, Foreyt JP, Foster GD, et al. Weight loss with naltrexone SR/bupropion SR combination therapy as an adjunct to behavior modification: the COR-BMOD trial. Obesity (Silver Spring). 2011;19(1):110-20. doi:10.1038/oby.2010.147",
];

function deckC1(){
  const p=nuevo("M3 · C1 · Farmacoterapia para obesidad");
  let n=0, s;
  portada(p,"Farmacoterapia para obesidad: orlistat, fentermina, fentermina/topiramato y naltrexona/bupropión","MÓDULO 3 · CLASE 1",
    "00:00 · Bienvenida. Esta clase cubre los fármacos clásicos para la obesidad. Los agonistas de GLP-1 se ven en la clase siguiente (M3 · C2) y la tirzepatida en M3 · C3.");
  datosPonente(p,++n);
  conflicto(p,++n,"Se mencionan solo denominaciones genéricas. La disponibilidad de cada fármaco en Ecuador puede variar.");
  objetivos(p,++n,[
    "Identificar a quién está indicado un fármaco para la obesidad y cuándo evaluar la respuesta.",
    "Describir el mecanismo, la dosis y la eficacia de orlistat, fentermina, fentermina/topiramato y naltrexona/bupropión.",
    "Elegir el fármaco según el perfil del paciente, sus comorbilidades y sus contraindicaciones."]);

  // --- 1. Por qué y a quién
  s=p.addSlide(); encabezado(s,"¿A quién indicamos un fármaco?","Las guías coinciden en el umbral");
  cifras(s,[["IMC ≥ 30","kg/m²",TEAL],["IMC ≥ 27","kg/m² con una complicación relacionada con el peso",TEAL],
            ["+","respuesta insuficiente a la intervención en el estilo de vida",GOLD]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"El fármaco se suma al cambio de alimentación y actividad física; no lo reemplaza. La AGA recomienda de forma fuerte la farmacoterapia en estos adultos cuando la intervención en el estilo de vida no basta.",{fs:12.5,color:INK});
  pie(s,++n,"Fuentes: Apovian 2015 [1] · Grunvald 2022, guía AGA [2]");
  s.addNotes("02:00 · La obesidad es una enfermedad crónica y el tratamiento farmacológico también lo es. Umbral: IMC ≥30, o ≥27 con complicaciones (hipertensión, dislipidemia, diabetes o prediabetes, apnea del sueño, entre otras), cuando el estilo de vida solo no alcanzó. Cifras y recomendación: resumen de la guía AGA 2022 [2]; la Endocrine Society 2015 [1] coincide.");

  // --- 2. Mapa
  s=p.addSlide(); encabezado(s,"Dónde actúa cada fármaco","Uno en el intestino; tres en el sistema nervioso central");
  tabla(s,[["Fármaco","Dónde actúa","Cómo reduce el peso"],
    ["Orlistat","Intestino","Inhibe la lipasa: parte de la grasa de la comida no se absorbe"],
    ["Fentermina","Sistema nervioso central","Simpaticomimético: reduce el apetito"],
    ["Fentermina/topiramato","Sistema nervioso central","Suma el efecto anorexígeno de los dos componentes"],
    ["Naltrexona/bupropión","Sistema nervioso central (hipotálamo y circuito de recompensa)","Reduce el apetito y el deseo de comer"]],
    {colW:[2.3,2.6,3.9],fs:12,y:1.5});
  caja(s,0.6,3.95,8.8,0.75,"Los agonistas de GLP-1 (liraglutida, semaglutida) se revisan en la clase siguiente.",{fs:12,fondo:WARM});
  pie(s,++n,"Fuentes: Apovian 2015 [1] · Greenway 2010 [8]");
  s.addNotes("04:00 · Mapa de la clase. Orlistat es el único de acción periférica. Los otros tres actúan en el sistema nervioso central. Naltrexona/bupropión: combinación diseñada para acciones complementarias en las vías centrales que regulan el peso (Greenway 2010, COR-I [8]).");

  // --- 3. Orlistat
  s=p.addSlide(); encabezado(s,"Orlistat","Inhibidor de la lipasa gastrointestinal");
  vinetas(s,["120 mg tres veces al día, con las comidas que contienen grasa",
             "No actúa en el cerebro: el efecto depende de la grasa que se come",
             "Efectos adversos gastrointestinales: heces oleosas, urgencia, flatulencia (FT)",
             "Puede reducir la absorción de vitaminas liposolubles: considerar un suplemento (FT)"],{w:5.2,fs:13.5});
  caja(s,6.0,1.5,3.4,3.1,"XENDOS\n4 años · 3 305 personas\n\nOrlistat −5,8 kg\nPlacebo −3,0 kg\n\nCompletaron el tratamiento: 52 % frente a 34 %",{fs:13,bold:true,align:"center"});
  pie(s,++n,"Fuentes: Torgerson 2004, XENDOS [3] · (FT) ficha técnica");
  s.addNotes("06:00 · Dosis según XENDOS [3]: 120 mg tres veces al día. A 4 años: −5,8 kg con orlistat frente a −3,0 kg con placebo. Solo el 52 % completó el tratamiento con orlistat (34 % con placebo): la adherencia es su punto débil. Efectos gastrointestinales y vitaminas liposolubles: ficha técnica (FT), verificar con la ficha de ARCSA.");

  s=p.addSlide(); encabezado(s,"Orlistat en la prevención de la diabetes","XENDOS · 4 años de seguimiento");
  cifras(s,[["9,0 %","incidencia acumulada de diabetes con placebo",GREY],
            ["6,2 %","con orlistat",TEAL],["−37,3 %","reducción del riesgo",GOLD]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"El beneficio se explicó por el subgrupo con intolerancia a la glucosa al inicio. La guía AGA 2022 sugiere no usar orlistat frente a las otras opciones, por su menor eficacia.",{fs:12.5,color:INK});
  pie(s,++n,"Fuentes: Torgerson 2004 [3] · Grunvald 2022 [2]");
  s.addNotes("07:30 · XENDOS [3]: incidencia de diabetes 9,0 % con placebo frente a 6,2 % con orlistat; reducción del riesgo de 37,3 %. El análisis exploratorio atribuyó el efecto a quienes tenían intolerancia a la glucosa. La AGA 2022 [2] sugiere en contra de orlistat. Mensaje: es una opción, no la primera.");

  // --- 4. Fentermina
  s=p.addSlide(); encabezado(s,"Fentermina","Simpaticomimético de acción central");
  vinetas(s,["Reduce el apetito",
             "Monoterapia en EQUATE (28 semanas): perdieron ≥5 % del peso el 46,2 % con 15 mg y el 43,3 % con 7,5 mg, frente al 15,5 % con placebo",
             "La guía AGA la sugiere, con evidencia de baja certeza",
             "Su ficha técnica la aprueba para uso de corto plazo (FT)",
             "Evitar en enfermedad cardiovascular, hipertensión no controlada, hipertiroidismo, glaucoma o uso de IMAO (FT)"],{fs:13.5});
  pie(s,++n,"Fuentes: Aronne 2013, EQUATE [4] · Grunvald 2022 [2] · (FT) ficha técnica");
  s.addNotes("09:00 · EQUATE [4] comparó cada componente solo y la combinación: con fentermina 15 mg, 46,2 % logró ≥5 % de pérdida; con 7,5 mg, 43,3 %; con placebo, 15,5 %. AGA 2022 [2]: sugerencia con baja certeza de evidencia. Duración aprobada y contraindicaciones: ficha técnica (FT). Disponibilidad en Ecuador: POR CONFIRMAR.");

  // --- 5. PHEN/TPM
  s=p.addSlide(); encabezado(s,"Fentermina/topiramato","Combinación de liberación prolongada · escalada de dosis");
  tabla(s,[["Paso","Dosis (fentermina/topiramato)","Uso"],
    ["Inicio","3,75/23 mg","Dosis de inicio (FT)"],["Dosis media","7,5/46 mg","Dosis de mantenimiento habitual"],
    ["Dosis alta","15/92 mg","Si la respuesta es insuficiente"]],{colW:[2.0,3.4,3.4],fs:12.5,y:1.5});
  caja(s,0.6,3.3,8.8,1.3,"En EQUATE, la combinación logró más pérdida de peso que cada componente por separado, con dosis menores de cada uno.",{fs:12.5,color:INK});
  pie(s,++n,"Fuentes: Aronne 2013 [4] · Allison 2012 [6] · (FT) ficha técnica");
  s.addNotes("10:30 · Las tres dosis son las usadas en los ensayos (3,75/23 en EQUIP [6]; 7,5/46 y 15/92 en CONQUER [5]). El esquema de escalada exacto y los tiempos entre pasos: ficha técnica (FT). EQUATE [4]: a 28 semanas, −8,5 % y −9,2 % con la combinación frente a −1,7 % con placebo, superior a cada componente.");

  s=p.addSlide(); encabezado(s,"Fentermina/topiramato: la evidencia","CONQUER · 56 semanas · 2 487 adultos con IMC 27–45 y comorbilidades");
  cifras(s,[["−1,2 %","placebo",GREY],["−7,8 %","7,5/46 mg",TEAL],["−9,8 %","15/92 mg",TEAL],["70 %","perdió ≥5 % con 15/92 (21 % con placebo)",GOLD]],1.45);
  caja(s,0.6,3.2,4.3,1.45,"EQUIP · IMC ≥35\n−10,9 % con 15/92 frente a −1,6 % con placebo",{fs:12.5,bold:true});
  caja(s,5.1,3.2,4.3,1.45,"SEQUEL · 108 semanas\n−10,5 % con 15/92 frente a −1,8 % con placebo: el efecto se sostiene",{fs:12.5,bold:true});
  pie(s,++n,"Fuentes: Gadde 2011, CONQUER [5] · Allison 2012, EQUIP [6] · Garvey 2012, SEQUEL [7]");
  s.addNotes("12:00 · CONQUER [5]: −1,2 % placebo; −7,8 % con 7,5/46; −9,8 % con 15/92. ≥5 % de pérdida: 21 %, 62 % y 70 %. ≥10 %: 7 %, 37 % y 48 %. EQUIP [6], obesidad clase II y III: −1,6 %, −5,1 % (3,75/23) y −10,9 % (15/92). SEQUEL [7], extensión a 108 semanas: −1,8 %, −9,3 % y −10,5 %, con menos diabetes incidente.");

  s=p.addSlide(); encabezado(s,"Fentermina/topiramato: seguridad","Efectos adversos más frecuentes en CONQUER (15/92 mg frente a placebo)");
  tabla(s,[["Efecto","15/92 mg","Placebo"],["Boca seca","21 %","2 %"],["Parestesias","21 %","2 %"],
    ["Estreñimiento","17 %","6 %"],["Insomnio","10 %","5 %"],["Mareo","10 %","3 %"],["Disgeusia","10 %","1 %"],
    ["Eventos relacionados con ansiedad","8 %","3 %"],["Eventos relacionados con depresión","7 %","4 %"]],
    {colW:[3.0,1.1,1.1],fs:11,y:1.4,x:0.6,w:5.2});
  caja(s,6.0,1.4,3.4,3.3,"Topiramato es teratogénico: prueba de embarazo y anticoncepción eficaz en mujeres en edad fértil (FT)\n\nVigilar el estado de ánimo, la frecuencia cardíaca y la función cognitiva",{fs:11.5,fondo:WARM,color:INK});
  pie(s,++n,"Fuentes: Gadde 2011 [5] · Aronne 2013 [4] · (FT) ficha técnica");
  s.addNotes("13:30 · Cifras de CONQUER [5]. EQUATE [4] encontró deterioro solo en el dominio de atención en la evaluación cognitiva. Teratogenicidad, glaucoma de ángulo cerrado y litiasis renal: ficha técnica (FT).");

  // --- 6. NB
  s=p.addSlide(); encabezado(s,"Naltrexona/bupropión","Combinación de liberación prolongada · 32/360 mg al día");
  tarjetas(s,[["Bupropión","Inhibe la recaptación de dopamina y noradrenalina; estimula las neuronas que reducen el apetito."],
              ["Naltrexona","Antagonista opioide: bloquea el freno que limita la acción del bupropión."],
              ["Juntos","Menos apetito y menos deseo de comer. Escalada de dosis de 3 a 4 semanas."]],1.5,2.0);
  caja(s,0.6,3.7,8.8,0.9,"Dosis de mantenimiento: naltrexona 32 mg + bupropión 360 mg al día, en dos tomas.",{fs:12.5,bold:true});
  pie(s,++n,"Fuentes: Greenway 2010, COR-I [8] · Apovian 2015 [1] · (FT) ficha técnica");
  s.addNotes("15:00 · COR-I [8] usó naltrexona 32 mg + bupropión 360 mg al día, con escalada de 3 semanas. Mecanismo: acciones complementarias en vías centrales que regulan el peso [8]. Detalle de receptores (POMC y autoinhibición por β-endorfina): explicación habitual en revisiones; verificar con la guía de la Endocrine Society [1] si se quiere mostrar en una figura. Esquema de escalada exacto: ficha técnica (FT).");

  s=p.addSlide(); encabezado(s,"Naltrexona/bupropión: la evidencia","56 semanas en ambos ensayos");
  cifras(s,[["−6,1 %","COR-I · 32/360 mg",TEAL],["−1,3 %","COR-I · placebo",GREY],["48 %","perdió ≥5 % (16 % con placebo)",GOLD]],1.45);
  caja(s,0.6,3.2,8.8,1.4,"COR-Diabetes · personas con diabetes tipo 2\nPeso −5,0 % frente a −1,8 % · HbA1c −0,6 % frente a −0,1 %",{fs:13,bold:true});
  pie(s,++n,"Fuentes: Greenway 2010, COR-I [8] · Hollander 2013, COR-Diabetes [9]");
  s.addNotes("16:30 · COR-I [8]: −6,1 % con 32/360 frente a −1,3 % con placebo; 48 % frente a 16 % alcanzó ≥5 %. Solo la mitad completó las 56 semanas. COR-Diabetes [9]: −5,0 % frente a −1,8 %; HbA1c −0,6 frente a −0,1 puntos; 44,1 % frente a 26,3 % llegó a HbA1c <7 %.");

  s=p.addSlide(); encabezado(s,"Naltrexona/bupropión: seguridad");
  vinetas(s,["Náuseas: 29,8 % frente a 5,3 % con placebo (COR-I); también cefalea, estreñimiento, mareo, vómitos y boca seca",
             "Presión arterial: subida transitoria de ~1,5 mmHg y luego descenso de ~1 mmHg bajo el valor inicial",
             "Sin más depresión ni ideación suicida que con placebo en los ensayos",
             "Seguridad cardiovascular: el ensayo LIGHT se detuvo antes de tiempo; sigue sin establecerse",
             "No usar en convulsiones, hipertensión no controlada, uso de opioides o trastornos de la conducta alimentaria (FT)"],{fs:13});
  pie(s,++n,"Fuentes: Greenway 2010 [8] · Hollander 2013 [9] · Nissen 2016, LIGHT [10] · (FT) ficha técnica");
  s.addNotes("18:00 · COR-I [8]: náuseas 29,8 % frente a 5,3 %. Presión: +1,5 mmHg transitorio y luego −1 mmHg. COR-I y COR-Diabetes no mostraron más depresión ni suicidalidad. LIGHT [10]: terminado antes de tiempo tras la divulgación de datos interinos; los autores concluyen que la seguridad cardiovascular sigue incierta. Contraindicaciones: ficha técnica (FT); el bupropión lleva advertencia sobre ideación suicida (FT).");

  // --- 7. Comparación
  s=p.addSlide(); encabezado(s,"¿Cuánto ayuda cada uno?","Metaanálisis en red · 28 ensayos · 29 018 personas · resultados a 1 año");
  tabla(s,[["Fármaco","Perdió ≥5 % del peso","Pérdida adicional frente a placebo"],
    ["Fentermina/topiramato","75 %","8,8 kg"],["Liraglutida *","63 %","5,3 kg"],["Naltrexona/bupropión","55 %","5,0 kg"],
    ["Orlistat","44 %","2,6 kg"],["Placebo","23 %","—"]],{colW:[3.2,2.8,2.8],fs:12.5,y:1.45});
  s.addText("* Liraglutida se revisa en la clase siguiente. El metaanálisis no incluyó semaglutida 2,4 mg ni fentermina en monoterapia. Abandono en los ensayos: 30–45 %.",
    {x:0.6,y:3.95,w:8.8,h:0.6,fontFace:F,fontSize:10.5,italic:true,color:GREY,isTextBox:true,margin:0});
  pie(s,++n,"Fuente: Khera 2016, JAMA [11]");
  s.addNotes("20:00 · Khera 2016 [11]: proporción con ≥5 %: placebo 23 %, orlistat 44 %, naltrexona/bupropión 55 %, liraglutida 63 %, fentermina/topiramato 75 %. Exceso de pérdida frente a placebo: 8,8; 5,3; 5,0 y 2,6 kg. Liraglutida y naltrexona/bupropión tuvieron más abandono por efectos adversos. Ojo: se omitió a propósito un metaanálisis en red de Lancet 2022 que fue retractado.");

  // --- comparativos visuales
  barras(p,++n,"Peso: cuánto más que el placebo","Kilos adicionales perdidos frente a placebo a 1 año · metaanálisis en red",
    ["Fentermina/\ntopiramato","Liraglutida *","Naltrexona/\nbupropión","Orlistat"],[8.8,5.3,5.0,2.6],null,"kg adicionales",null,"kg",
    "Fuente: Khera 2016, JAMA [11] · * liraglutida se revisa en la clase siguiente",
    "20:30 · Khera 2016 [11]: exceso de pérdida frente a placebo a 1 año. Fentermina en monoterapia no está en este metaanálisis: en EQUATE [4], 46,2 % perdió ≥5 % con 15 mg frente a 15,5 % con placebo (28 semanas).",{w:8.8,h:2.75,extra:[0.6,4.15,8.8,0.55,"Fentermina sola: 46,2 % perdió ≥5 % (placebo 15,5 %) · EQUATE [4]"]});
  barras(p,++n,"Menos diabetes","Reducción del riesgo de diabetes tipo 2 frente a placebo",
    ["Orlistat\n(XENDOS, 4 años)","Fentermina/topiramato\n7,5/46 (SEQUEL)","Fentermina/topiramato\n15/92 (SEQUEL)"],[37.3,70.5,78.7],null,"% de reducción del riesgo",null,"%",
    "Fuentes: Torgerson 2004 [3] · Garvey 2014 [12] (personas con prediabetes o síndrome metabólico, 108 semanas)",
    "21:00 · XENDOS [3]: incidencia 6,2 % frente a 9,0 %, reducción de 37,3 %, explicada por el subgrupo con intolerancia a la glucosa. SEQUEL, subanálisis [12]: reducción de 70,5 % y 78,7 % en la incidencia anualizada en personas con prediabetes o síndrome metabólico. Naltrexona/bupropión y fentermina sola: sin datos de prevención de diabetes en lo revisado. Son estudios distintos: no comparar las barras entre sí como si fueran un mismo ensayo.");
  mapaCalor(p,++n,"Cuadro comparativo","Qué aporta cada fármaco más allá del peso",
    ["Peso","Riesgo de diabetes","Lípidos","Presión arterial","Glucemia","Apetito / ansiedad por comer","Ánimo y ansiedad"],
    [["Orlistat",["+","2,6 kg más que placebo"],["++","−37,3 % (XENDOS)"],["?","Sin datos"],["?","Sin datos"],["?","Sin datos"],["=","No actúa en el apetito"],["=","Sin efecto central"]],
     ["Fentermina",["+","≥5 %: 46,2 % vs 15,5 %"],["?","Sin datos"],["?","Sin datos"],["!","Evitar en HTA no controlada (FT)"],["?","Sin datos"],["+","Reduce el apetito"],["!","Insomnio, nerviosismo (FT)"]],
     ["Fentermina/ topiramato",["++","8,8 kg más que placebo"],["++","−70,5 a −78,7 %"],["+","TG, CT, LDL y HDL (EQUIP)"],["+","PAS y PAD (EQUIP)"],["+","Glucosa en ayunas (EQUIP)"],["+","Reduce el apetito"],["!","Ansiedad 8 % vs 3 %; depresión 7 % vs 4 %"]],
     ["Naltrexona/ bupropión",["+","5,0 kg más que placebo"],["?","Sin datos"],["+","TG y HDL (COR-Diabetes)"],["=","+1,5 transitorio, luego −1 mmHg"],["++","HbA1c −0,6 vs −0,1"],["+","Apetito y recompensa"],["=","Sin más depresión que placebo"]]],
    "Fuentes: Khera 2016 [11] · Torgerson 2004 [3] · Aronne 2013 [4] · Gadde 2011 [5] · Allison 2012 [6] · Greenway 2010 [8] · Hollander 2013 [9] · Garvey 2014 [12] · (FT)",
    "21:30 · Cuadro de síntesis. Verde oscuro: beneficio con cifra en un ensayo. Verde claro: mejoría significativa reportada sin cifra en el resumen, o efecto por mecanismo. Gris: neutro. Ámbar: precaución. Blanco: sin datos en los resúmenes revisados. La columna «apetito / ansiedad por comer» refleja el mecanismo de acción: los resúmenes revisados no reportan escalas de deseo de comer. La columna «ánimo y ansiedad» es de seguridad: CONQUER [5] y COR-I [8]. Lípidos y presión: EQUIP [6] y COR-Diabetes [9] reportan mejoría significativa; COR-BMOD [13] reporta mejoría de los marcadores de riesgo cardiometabólico.");

  // --- 8. Elegir
  s=p.addSlide(); encabezado(s,"Cómo elegir según el paciente","Las contraindicaciones mandan (FT)");
  tabla(s,[["Si el paciente tiene…","Evitar","Considerar"],
    ["Hipertensión no controlada o enfermedad cardiovascular","Fentermina · fentermina/topiramato · naltrexona/bupropión","Orlistat"],
    ["Epilepsia o antecedente de convulsiones","Naltrexona/bupropión","Otra opción"],
    ["Uso crónico de opioides","Naltrexona/bupropión","Otra opción"],
    ["Glaucoma o litiasis renal","Fentermina/topiramato","Otra opción"],
    ["Posibilidad de embarazo","Todos durante el embarazo","Anticoncepción eficaz"]],{colW:[3.4,3.4,2.0],fs:11,y:1.45});
  pie(s,++n,"Fuentes: Apovian 2015 [1] · (FT) ficha técnica de cada fármaco");
  s.addNotes("21:30 · Tabla construida con las contraindicaciones de ficha técnica (FT) de cada fármaco; verificar con las fichas de ARCSA antes de grabar. La guía de la Endocrine Society [1] recomienda elegir según las comorbilidades del paciente. Disponibilidad y costo en Ecuador: POR CONFIRMAR; mencionarlo como factor práctico.");

  // --- 9. Evaluar respuesta
  s=p.addSlide(); encabezado(s,"¿Funciona? Evaluar a los 3 meses");
  cifras(s,[["≥ 5 %","de pérdida de peso a las 12 semanas con la dosis de mantenimiento",TEAL],
            ["< 5 %","suspender y cambiar de estrategia",GOLD]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"Revisar en cada control: peso, presión arterial, frecuencia cardíaca, estado de ánimo y efectos adversos. El tratamiento eficaz se mantiene: la obesidad es crónica.",{fs:12.5,color:INK});
  pie(s,++n,"Fuente: Apovian 2015, Endocrine Society [1]");
  s.addNotes("23:00 · Regla de los 3 meses: si no hay ≥5 % de pérdida tras 3 meses con la dosis de mantenimiento, suspender y buscar otra opción. Está en la guía de la Endocrine Society [1]; VERIFICAR la redacción exacta en el texto completo antes de grabar (el resumen no la incluye).");

  // --- 10. Caso
  caso(p,++n,[["Presentación","Mujer de 48 años, IMC 34, hipertensión controlada y prediabetes. Lleva 6 meses de cambio de estilo de vida y bajó 2 %."],
              ["Lo que importa","Ansiedad por comer en la noche. Sin convulsiones, glaucoma ni uso de opioides. No planea embarazo."],
              ["Decisión","Indicación de fármaco (IMC ≥30 + respuesta insuficiente). Opciones razonables: fentermina/topiramato o naltrexona/bupropión, vigilando la presión."],
              ["Seguimiento","Control a las 12 semanas con la dosis de mantenimiento: si bajó ≥5 %, continuar; si no, cambiar."]],
    "25:00 · Caso inventado para la clase. Preguntar a la audiencia antes de mostrar la decisión. Si la presión no estuviera controlada, la opción sería orlistat, o un agonista de GLP-1 (clase siguiente).");

  // --- algoritmo
  s=p.addSlide(); encabezado(s,"Algoritmo de decisión","Del diagnóstico a la evaluación de la respuesta");
  nodo(s,0.6,1.4,2.6,0.75,"Adulto con IMC ≥30, o ≥27 con una complicación","ini");
  nodo(s,3.6,1.3,2.8,0.95,"¿Respuesta suficiente al estilo de vida?","dec");
  nodo(s,6.8,1.4,2.6,0.75,"Sí: continuar el estilo de vida y vigilar","alt");
  nodo(s,3.6,2.65,2.8,0.75,"No: elegir el fármaco según las contraindicaciones","acc");
  nodo(s,3.6,3.7,2.8,0.7,"Escalar hasta la dosis de mantenimiento","acc");
  nodo(s,0.6,3.7,2.6,0.7,"12 semanas: ≥5 % de pérdida → continuar","fin");
  nodo(s,6.8,3.7,2.6,0.7,"12 semanas: <5 % → suspender y cambiar","alt");
  flecha(s,3.2,1.78,3.6,1.78); flecha(s,6.4,1.78,6.8,1.78); flecha(s,5.0,2.25,5.0,2.65);
  flecha(s,5.0,3.4,5.0,3.7); flecha(s,3.6,4.05,3.2,4.05); flecha(s,6.4,4.05,6.8,4.05);
  pie(s,++n,"Fuentes: Grunvald 2022 [2] · Apovian 2015 [1] · (FT) contraindicaciones");
  s.addNotes("24:00 · Algoritmo que resume la clase. La regla de las 12 semanas viene de la Endocrine Society [1]; verificar su redacción en el texto completo. La elección del fármaco sigue la tabla de contraindicaciones (FT).");

  mensajes(p,++n,["Indicar fármaco con IMC ≥30, o ≥27 con complicaciones, cuando el estilo de vida no basta: se suma, no lo reemplaza.",
                  "Fentermina/topiramato es el más eficaz de este grupo; orlistat, el más modesto.",
                  "Elegir según las contraindicaciones y evaluar a los 3 meses: <5 % de pérdida, cambiar de estrategia."],
    "28:00 · Tres mensajes. Puente: en la clase siguiente, los agonistas de GLP-1.");
  bibliografia(p,++n,R1,0,6,"Bibliografía (1 de 2)");
  bibliografia(p,++n,R1,6,13,"Bibliografía (2 de 2)");
  cierre(p,"Siguiente clase · M3 · C2 · Agonistas del receptor de GLP-1");
  separador(p,"Para seguir aprendiendo","Resumen visual · autoevaluación · información para el paciente");
  mapa(p,++n,"Farmacoterapia para obesidad",[
    ["A quién","IMC ≥30, o ≥27 con complicación, si el estilo de vida no basta. Se suma, no reemplaza."],
    ["Qué fármaco","Fentermina/topiramato: el más eficaz del grupo. Orlistat: el más modesto."],
    ["Cuidado con","Hipertensión no controlada, convulsiones, opioides, glaucoma y embarazo (FT)."],
    ["Cuándo revisar","A las 12 semanas: <5 % de pérdida, cambiar de estrategia."]],
    "Fuentes: Grunvald 2022 [2] · Khera 2016 [11] · Apovian 2015 [1]");
  preguntas(p,++n,[
    ["¿Desde qué IMC se considera un fármaco si hay una complicación relacionada con el peso?",["25 kg/m²","27 kg/m²","30 kg/m²","35 kg/m²"]],
    ["En CONQUER, ¿qué porcentaje perdió ≥5 % con fentermina/topiramato 15/92 mg?",["21 %","48 %","62 %","70 %"]],
    ["¿En cuál de estos pacientes evitaría naltrexona/bupropión?",["Prediabetes","Epilepsia","Dislipidemia","Osteoartritis"]],
    ["Según el metaanálisis de Khera 2016, ¿cuál fue el fármaco menos eficaz?",["Orlistat","Liraglutida","Naltrexona/bupropión","Fentermina/topiramato"]],
    ["Con dosis de mantenimiento, ¿qué hacer si a las 12 semanas perdió menos del 5 %?",["Duplicar la dosis","Continuar igual","Suspender y cambiar de estrategia","Añadir un segundo fármaco sin evaluar"]]]);
  respuestas(p,++n,[["B","IMC ≥27 con complicación (guía AGA 2022 [2])."],["D","70 % frente a 21 % con placebo (CONQUER [5])."],
    ["B","Las convulsiones contraindican el bupropión (FT)."],["A","44 % logró ≥5 %; 2,6 kg más que placebo (Khera [11])."],
    ["C","Regla de la Endocrine Society 2015 [1]."]]);
  paciente(p,++n,"Su tratamiento para el peso",[
    ["💊","Qué es","Un medicamento que ayuda a comer menos o a absorber menos grasa. Funciona junto con la alimentación y el movimiento, no en su lugar."],
    ["📅","Cómo tomarlo","Tal como se lo indicó su médico. La dosis puede subir poco a poco las primeras semanas."],
    ["⚖️","Qué esperar","Una pérdida gradual de peso. A los 3 meses su médico revisará si le está funcionando."],
    ["🤢","Molestias posibles","Según el medicamento: boca seca, estreñimiento, náuseas o cambios en las deposiciones. Suelen mejorar."],
    ["🚫","No lo tome si","Está embarazada o planea estarlo. Avise a su médico todos los medicamentos que usa."],
    ["📞","Consulte pronto si","Siente palpitaciones, presión alta, tristeza intensa o cambios de ánimo."]],
    "Lámina para el paciente. Lenguaje sencillo. Las advertencias generales provienen de las fichas técnicas (FT); adaptar a cada fármaco al entregarla.");

  return p;
}

// =====================================================================
// M3 · C2 · AGONISTAS DEL RECEPTOR DE GLP-1
// =====================================================================
const R2=[
 "Drucker DJ. Mechanisms of action and therapeutic application of glucagon-like peptide-1. Cell Metab. 2018;27(4):740-56. doi:10.1016/j.cmet.2018.03.001",
 "Pi-Sunyer X, Astrup A, Fujioka K, et al. A randomized, controlled trial of 3.0 mg of liraglutide in weight management. N Engl J Med. 2015;373(1):11-22. doi:10.1056/NEJMoa1411892",
 "Wilding JPH, Batterham RL, Calanna S, et al. Once-weekly semaglutide in adults with overweight or obesity. N Engl J Med. 2021;384(11):989-1002. doi:10.1056/NEJMoa2032183",
 "Wadden TA, Bailey TS, Billings LK, et al. Effect of subcutaneous semaglutide vs placebo as an adjunct to intensive behavioral therapy on body weight in adults with overweight or obesity: the STEP 3 randomized clinical trial. JAMA. 2021;325(14):1403-13. doi:10.1001/jama.2021.1831",
 "Rubino D, Abrahamsson N, Davies M, et al. Effect of continued weekly subcutaneous semaglutide vs placebo on weight loss maintenance in adults with overweight or obesity: the STEP 4 randomized clinical trial. JAMA. 2021;325(14):1414-25. doi:10.1001/jama.2021.3224",
 "Garvey WT, Batterham RL, Bhatta M, et al. Two-year effects of semaglutide in adults with overweight or obesity: the STEP 5 trial. Nat Med. 2022;28(10):2083-91. doi:10.1038/s41591-022-02026-4",
 "Rubino DM, Greenway FL, Khalid U, et al. Effect of weekly subcutaneous semaglutide vs daily liraglutide on body weight in adults with overweight or obesity without diabetes: the STEP 8 randomized clinical trial. JAMA. 2022;327(2):138-50. doi:10.1001/jama.2021.23619",
 "Davies M, Færch L, Jeppesen OK, et al. Semaglutide 2·4 mg once a week in adults with overweight or obesity, and type 2 diabetes (STEP 2). Lancet. 2021;397(10278):971-84. doi:10.1016/S0140-6736(21)00213-0",
 "Weghuber D, Barrett T, Barrientos-Pérez M, et al. Once-weekly semaglutide in adolescents with obesity. N Engl J Med. 2022;387(24):2245-57. doi:10.1056/NEJMoa2208601",
 "Knop FK, Aroda VR, do Vale RD, et al. Oral semaglutide 50 mg taken once per day in adults with overweight or obesity (OASIS 1). Lancet. 2023;402(10403):705-19. doi:10.1016/S0140-6736(23)01185-6",
 "Wilding JPH, Batterham RL, Davies M, et al. Weight regain and cardiometabolic effects after withdrawal of semaglutide: the STEP 1 trial extension. Diabetes Obes Metab. 2022;24(8):1553-64. doi:10.1111/dom.14725",
 "Wharton S, Calanna S, Davies M, et al. Gastrointestinal tolerability of once-weekly semaglutide 2.4 mg in adults with overweight or obesity, and the relationship between gastrointestinal adverse events and weight loss. Diabetes Obes Metab. 2022;24(1):94-105. doi:10.1111/dom.14551",
 "He L, Wang J, Ping F, et al. Association of glucagon-like peptide-1 receptor agonist use with risk of gallbladder and biliary diseases: a systematic review and meta-analysis of randomized clinical trials. JAMA Intern Med. 2022;182(5):513-9. doi:10.1001/jamainternmed.2022.0338",
 "Lincoff AM, Brown-Frandsen K, Colhoun HM, et al. Semaglutide and cardiovascular outcomes in obesity without diabetes. N Engl J Med. 2023;389(24):2221-32. doi:10.1056/NEJMoa2307563",
 "Hathaway JT, Shah MP, Hathaway DB, et al. Risk of nonarteritic anterior ischemic optic neuropathy in patients prescribed semaglutide. JAMA Ophthalmol. 2024;142(8):732-9. doi:10.1001/jamaophthalmol.2024.2296",
 "Kindel TL, Wang AY, Wadhwa A, et al. Multisociety clinical practice guidance for the safe use of glucagon-like peptide-1 receptor agonists in the perioperative period. Surg Obes Relat Dis. 2024;20(12):1183-6. doi:10.1016/j.soard.2024.08.033",
 "Jastreboff AM, Aronne LJ, Ahmad NN, et al. Tirzepatide once weekly for the treatment of obesity. N Engl J Med. 2022;387(3):205-16. doi:10.1056/NEJMoa2206038",
 "Aronne LJ, Horn DB, le Roux CW, et al. Tirzepatide as compared with semaglutide for the treatment of obesity. N Engl J Med. 2025;393(1):26-36. doi:10.1056/NEJMoa2416394",
 "Jastreboff AM, Kaplan LM, Davies MJ, et al. Retatrutide, a triple hormone receptor agonist, for treatment of obesity. N Engl J Med. 2026;395(18):1781-93. doi:10.1056/NEJMoa2604169",
 "Fonseca VA, Alvarado-Ruiz R, Raccah D, et al. Efficacy and safety of the once-daily GLP-1 receptor agonist lixisenatide in monotherapy: a randomized, double-blind, placebo-controlled trial in patients with type 2 diabetes (GetGoal-Mono). Diabetes Care. 2012;35(6):1225-31. doi:10.2337/dc11-1935",
 "Pfeffer MA, Claggett B, Diaz R, et al. Lixisenatide in patients with type 2 diabetes and acute coronary syndrome. N Engl J Med. 2015;373(23):2247-57. doi:10.1056/NEJMoa1509225",
 "le Roux CW, Astrup A, Fujioka K, et al. 3 years of liraglutide versus placebo for type 2 diabetes risk reduction and weight management in individuals with prediabetes: a randomised, double-blind trial. Lancet. 2017;389(10077):1399-409. doi:10.1016/S0140-6736(17)30069-7",
 "Jastreboff AM, le Roux CW, Stefanski A, et al. Tirzepatide for obesity treatment and diabetes prevention. N Engl J Med. 2025;392(10):958-71. doi:10.1056/NEJMoa2410819",
 "Armstrong MJ, Gaunt P, Aithal GP, et al. Liraglutide safety and efficacy in patients with non-alcoholic steatohepatitis (LEAN). Lancet. 2016;387(10019):679-90. doi:10.1016/S0140-6736(15)00803-X",
 "Sanyal AJ, Newsome PN, Kliers I, et al. Phase 3 trial of semaglutide in metabolic dysfunction-associated steatohepatitis. N Engl J Med. 2025;392(21):2089-99. doi:10.1056/NEJMoa2413258",
 "Loomba R, Hartman ML, Lawitz EJ, et al. Tirzepatide for metabolic dysfunction-associated steatohepatitis with liver fibrosis. N Engl J Med. 2024;391(4):299-310. doi:10.1056/NEJMoa2401943",
 "Sanyal AJ, Kaplan LM, Frias JP, et al. Triple hormone receptor agonist retatrutide for metabolic dysfunction-associated steatotic liver disease: a randomized phase 2a trial. Nat Med. 2024;30(7):2037-48. doi:10.1038/s41591-024-03018-2",
 "Bellido V, le Roux CW, Ekinci EI, et al. Retatrutide in adults with obesity and type 2 diabetes (TRIUMPH-2): a double-blind, parallel-group, randomised, placebo-controlled, phase 3 trial. Lancet. 2026;408(10563):1455-72. doi:10.1016/S0140-6736(26)01861-1",
];

function deckC2(){
  const p=nuevo("M3 · C2 · Agonistas del receptor de GLP-1: simples, duales y triples");
  let n=0, s;
  portada(p,"Agonistas del receptor de GLP-1: simples, duales y triples","MÓDULO 3 · CLASE 2",
    "00:00 · Bienvenida. Alcance: la familia completa (agonista simple de GLP-1, dual GIP/GLP-1 y triple GIP/GLP-1/glucagón), mecanismo, moléculas y dosis, evidencia en obesidad, suspensión y efectos adversos. Tirzepatida y retatrutida se presentan como panorama; su evidencia detallada es de la clase siguiente (M3 · C3, Dra. Cuatecontzi). Fuera de esta clase: uso en diabetes (M4 · C3), beneficio cardiovascular y renal (M6 · C3) y alimentación durante el tratamiento (M5 · C3).");
  datosPonente(p,++n);
  conflicto(p,++n,"Se mencionan solo denominaciones genéricas (lixisenatida, liraglutida, semaglutida, tirzepatida, retatrutida), nunca marcas comerciales.");
  objetivos(p,++n,["Explicar cómo actúan los agonistas simples, duales y triples y por qué reducen el peso.",
                   "Conocer la evidencia en obesidad y qué ocurre al suspender el tratamiento.",
                   "Prevenir y manejar los efectos adversos más frecuentes."]);

  // --- 1. Mecanismo
  s=p.addSlide(); encabezado(s,"De la hormona al fármaco","GLP-1: hormona intestinal que se libera al comer");
  tarjetas(s,[["GLP-1 endógeno","Vida media de minutos: se degrada rápido."],
              ["Agonista farmacológico","Resistente a la degradación: actúa durante horas (liraglutida, diaria) o días (semaglutida, semanal)."],
              ["Resultado","El efecto se sostiene en el tiempo y permite usarlo como tratamiento."]],1.5,2.3);
  pie(s,++n,"Fuente: Drucker 2018 [1]");
  s.addNotes("02:00 · El GLP-1 endógeno dura minutos en la circulación. Los agonistas se modificaron para resistir la degradación y durar más (Drucker 2018 [1]).");

  s=p.addSlide(); encabezado(s,"¿Por qué baja el peso?","El paciente come menos");
  tarjetas(s,[["Cerebro","Hipotálamo y tronco encefálico: más saciedad, menos apetito."],
              ["Estómago","Retrasa el vaciamiento gástrico."],
              ["Páncreas","Insulina dependiente de glucosa y menos glucagón (se profundiza en M4 · C3)."]],1.5,2.0);
  caja(s,0.6,3.7,8.8,0.9,"No hace perder calorías por el intestino: reduce la ingesta.",{fs:14,bold:true,fondo:WARM});
  pie(s,++n,"Fuente: Drucker 2018 [1]");
  s.addNotes("04:00 · Acción central sobre el apetito y la saciedad, más el retraso del vaciamiento gástrico. Los efectos glucémicos solo se mencionan: el detalle es de M4 · C3. Mensaje clave: el peso baja porque se come menos.");

  // --- familia: simple, dual, triple
  s=p.addSlide(); encabezado(s,"Una familia que crece","Del agonista simple al triple");
  tarjetas(s,[["Simple · GLP-1","Lixisenatida, liraglutida, semaglutida. Saciedad, menos apetito, vaciamiento gástrico más lento."],
              ["Dual · GIP + GLP-1","Tirzepatida. Suma la acción sobre el receptor de GIP, otra incretina intestinal."],
              ["Triple · GIP + GLP-1 + glucagón","Retatrutida, en investigación. Añade el receptor de glucagón, que se asocia a mayor gasto energético."]],1.45,2.45);
  caja(s,0.6,4.05,8.8,0.62,"La evidencia detallada de tirzepatida y retatrutida se presenta en M3 · C3.",{fs:12,fondo:WARM,color:INK});
  pie(s,++n,"Fuentes: Drucker 2018 [1] · Jastreboff 2022, SURMOUNT-1 [17] · Jastreboff 2026, TRIUMPH-1 [19]");
  s.addNotes("05:00 · Panorama de la familia. Simple: solo receptor de GLP-1. Dual: GIP y GLP-1 (tirzepatida, SURMOUNT-1 [17]). Triple: GIP, GLP-1 y glucagón (retatrutida, TRIUMPH-1 [19]); en noviembre de 2026 los artículos de fase 3 todavía la describen como en investigación. El efecto del glucagón sobre el gasto energético es la explicación habitual en las revisiones: decirlo como hipótesis mecanística, no como dato de un ensayo. El detalle clínico es de M3 · C3.");

  s=p.addSlide(); encabezado(s,"Las moléculas, de un vistazo","Receptores, frecuencia e indicación principal (FT)");
  tabla(s,[["Molécula","Receptores","Frecuencia","Indicación principal"],
    ["Exenatida","GLP-1","2 veces al día · semanal","Diabetes tipo 2 · retirada en varios mercados"],
    ["Lixisenatida","GLP-1 (acción corta)","Diaria","Diabetes tipo 2 (también con insulina glargina)"],
    ["Liraglutida","GLP-1","Diaria","Diabetes tipo 2 · obesidad (3,0 mg)"],
    ["Semaglutida","GLP-1","Semanal · oral diaria","Diabetes tipo 2 · obesidad (2,4 mg)"],
    ["Tirzepatida","GIP + GLP-1","Semanal","Diabetes tipo 2 · obesidad"],
    ["Retatrutida","GIP + GLP-1 + glucagón","Semanal","En investigación (fase 3)"]],{colW:[1.8,2.2,1.9,2.9],fs:11,y:1.4});
  s.addText("Indicaciones según ficha técnica; las aprobadas en Ecuador deben confirmarse con ARCSA.",{x:0.6,y:4.2,w:8.8,h:0.35,
    fontFace:F,fontSize:10.5,italic:true,color:GREY,isTextBox:true,margin:0});
  pie(s,++n,"Fuentes: Drucker 2018 [1] · Fonseca 2012 [20] · Jastreboff 2026 [19] · (FT) ficha técnica");
  s.addNotes("06:00 · Tabla de clasificación. Las indicaciones aprobadas son de ficha técnica (FT) y cambian por país: verificar con ARCSA cuáles están registradas en Ecuador y para qué indicación. La lixisenatida se aprobó para diabetes tipo 2; no tiene indicación para obesidad. Exenatida: primer agonista de GLP-1; la Comisión Europea retiró la autorización de la formulación de dos veces al día el 01/01/2026 a pedido del fabricante, y la semanal se ha discontinuado en varios mercados (EMA, NHS Escocia 2025). Situación en Ecuador: POR CONFIRMAR con ARCSA. Retatrutida: en investigación según los artículos de fase 3 de 2026 [19].");

  s=p.addSlide(); encabezado(s,"Lixisenatida: GLP-1 de acción corta","Aprobada para diabetes tipo 2, no para obesidad");
  cifras(s,[["−0,66 %","HbA1c frente a placebo a 12 semanas (−0,54 % con escalada en 2 pasos)",TEAL],["≈ −2 kg","en todos los grupos, incluido placebo",GREY],["23 %","náuseas (4,1 % con placebo)",GOLD]],1.45);
  caja(s,0.6,3.2,8.8,1.4,"Efecto marcado sobre la glucosa posprandial y sin diferencia de peso frente a placebo a 12 semanas. En ELIXA (diabetes tipo 2 y síndrome coronario agudo reciente) fue neutra en eventos cardiovasculares: HR 1,02 (IC 95 % 0,89–1,17).",{fs:12,color:INK});
  pie(s,++n,"Fuentes: Fonseca 2012, GetGoal-Mono [20] · Pfeffer 2015, ELIXA [21]");
  s.addNotes("07:00 · GetGoal-Mono [20]: 12 semanas, 361 pacientes con diabetes tipo 2; HbA1c −0,54 % y −0,66 % frente a placebo; reducción de ~75 % de la excursión glucémica posprandial; descenso medio de peso ~2 kg en todos los grupos, incluido placebo. ELIXA [21]: no inferior y no superior a placebo en eventos cardiovasculares. Mensaje: GLP-1 útil en diabetes, sobre todo posprandial; no es un fármaco para tratar la obesidad.");

  // --- 2. Moléculas
  s=p.addSlide(); encabezado(s,"Moléculas y dosis para obesidad","Lo que tiene evidencia de fase 3 en obesidad");
  tabla(s,[["Molécula","Dosis de mantenimiento","Vía y frecuencia"],
    ["Liraglutida","3,0 mg","Subcutánea, una vez al día"],
    ["Semaglutida","2,4 mg","Subcutánea, una vez por semana"],
    ["Semaglutida oral","50 mg","Oral, una vez al día (OASIS 1)"]],{colW:[2.8,3.0,3.0],fs:13,y:1.5});
  caja(s,0.6,3.4,8.8,1.2,"Qué presentaciones están disponibles hoy en Ecuador: confirmar con ARCSA.",{fs:12,fondo:WARM,color:INK});
  pie(s,++n,"Fuentes: Pi-Sunyer 2015 [2] · Wilding 2021 [3] · Knop 2023 [10]");
  s.addNotes("06:00 · Dosis de los ensayos: liraglutida 3,0 mg diaria (SCALE [2]); semaglutida 2,4 mg semanal (STEP 1 [3]); semaglutida oral 50 mg diaria (OASIS 1 [10]). Disponibilidad en Ecuador: POR CONFIRMAR.");

  s=p.addSlide(); encabezado(s,"Escalada de semaglutida 2,4 mg","Subir despacio es la mejor prevención de los efectos gastrointestinales");
  tabla(s,[["Semanas","1–4","5–8","9–12","13–16","17 en adelante"],
    ["Dosis semanal","0,25 mg","0,5 mg","1,0 mg","1,7 mg","2,4 mg"]],{fs:13,y:1.55,colW:[1.8,1.4,1.4,1.4,1.4,1.4]});
  vinetas(s,["16 semanas hasta la dosis de mantenimiento (FT)",
             "Si no tolera 2,4 mg: en STEP 8 se permitió quedarse en 1,7 mg",
             "Si persisten los síntomas, no subir la dosis hasta que mejoren"],{y:2.75,h:1.9,fs:13.5});
  pie(s,++n,"Fuentes: Rubino 2022, STEP 8 [7] · (FT) ficha técnica");
  s.addNotes("07:30 · Esquema de escalada de 16 semanas: ficha técnica (FT), verificar con la ficha de ARCSA. STEP 8 [7] permitió mantener 1,7 mg en quien no toleraba 2,4 mg. Qué hacer si se olvida una dosis: según ficha técnica (FT).");

  // --- 3. Evidencia
  s=p.addSlide(); encabezado(s,"SCALE · liraglutida 3,0 mg","56 semanas");
  cifras(s,[["−8,4 kg","liraglutida",TEAL],["−2,8 kg","placebo",GREY],["63,2 %","perdió ≥5 % del peso",GOLD]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"Primer agonista de GLP-1 aprobado para el control del peso. Es la referencia con la que se comparó después la semaglutida.",{fs:12.5,color:INK});
  pie(s,++n,"Fuente: Pi-Sunyer 2015, SCALE [2]");
  s.addNotes("10:00 · SCALE [2]: −8,4 kg con liraglutida frente a −2,8 kg con placebo a 56 semanas; 63,2 % perdió al menos 5 %.");

  s=p.addSlide(); encabezado(s,"STEP 1 · semaglutida 2,4 mg","68 semanas · adultos con sobrepeso u obesidad sin diabetes");
  cifras(s,[["−14,9 %","semaglutida",TEAL],["−2,4 %","placebo",GREY],["1 de cada 2","perdió ≥15 % del peso",GOLD]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"Ambos grupos recibieron además intervención en el estilo de vida: la diferencia es el efecto del fármaco.",{fs:12.5,color:INK});
  pie(s,++n,"Fuente: Wilding 2021, STEP 1 [3]");
  s.addNotes("11:30 · STEP 1 [3]: −14,9 % frente a −2,4 %; aproximadamente la mitad perdió ≥15 %. Los dos grupos tuvieron intervención en el estilo de vida.");

  s=p.addSlide(); encabezado(s,"El efecto se suma y se sostiene");
  tarjetas(s,[["STEP 3","Con terapia conductual intensiva, 68 semanas: −16,0 % frente a −5,7 %."],
              ["STEP 5","Dos años: −15,2 % frente a −2,6 %. El efecto se mantiene."],
              ["STEP 8","Comparación directa: semaglutida −15,8 % frente a liraglutida −6,4 %."]],1.5,2.6);
  pie(s,++n,"Fuentes: Wadden 2021, STEP 3 [4] · Garvey 2022, STEP 5 [6] · Rubino 2022, STEP 8 [7]");
  s.addNotes("13:00 · STEP 3 [4]: −16,0 % frente a −5,7 %. STEP 5 [6]: −15,2 % frente a −2,6 % a 104 semanas. STEP 8 [7]: −15,8 % con semaglutida semanal frente a −6,4 % con liraglutida diaria.");

  barras(p,++n,"Simple, dual y triple: cuánto peso","% de cambio de peso frente a placebo · ensayos distintos, no comparables entre sí",
    ["Liraglutida 3,0 mg\n160 semanas","Semaglutida 2,4 mg\n68 semanas","Tirzepatida 15 mg\n72 semanas","Retatrutida 12 mg\n80 semanas"],
    [-6.1,-14.9,-20.9,-25.0],[-1.9,-2.4,-3.1,-3.9],"Fármaco","Placebo","%",
    "Fuentes: le Roux 2017 [22] · Wilding 2021 [3] · Jastreboff 2022 [17] · Jastreboff 2026, TRIUMPH-1 [19] · SURMOUNT-5 [18]",
    "15:00 · Panorama. Liraglutida a 160 semanas en personas con prediabetes [22]; semaglutida STEP 1 [3]; tirzepatida SURMOUNT-1 [17]; retatrutida TRIUMPH-1 [19], aún en investigación. Lixisenatida no aparece: en GetGoal-Mono el peso bajó lo mismo que con placebo [20]. La única comparación directa es SURMOUNT-5 [18]: tirzepatida −20,2 % frente a semaglutida −13,7 %. El detalle de tirzepatida y retatrutida, en M3 · C3.",
    {fmt:'0.0',h:2.75,extra:[0.6,4.15,8.8,0.55,"Comparación directa (SURMOUNT-5, 72 semanas): tirzepatida −20,2 % frente a semaglutida −13,7 % [18]"]});

  s=p.addSlide(); encabezado(s,"Otras poblaciones y otra vía");
  tabla(s,[["Ensayo","Población","Resultado"],
    ["STEP 2","Obesidad y diabetes tipo 2","−9,6 % frente a −3,4 %: la pérdida es menor con diabetes"],
    ["STEP TEENS","Adolescentes con obesidad","IMC −16,1 % frente a +0,6 %"],
    ["OASIS 1","Adultos · semaglutida oral 50 mg","−15,1 % frente a −2,4 %"]],{colW:[1.8,3.0,4.0],fs:12.5,y:1.5});
  caja(s,0.6,3.5,8.8,1.1,"El manejo en la persona con diabetes se profundiza en M4 · C3.",{fs:12,fondo:WARM,color:INK});
  pie(s,++n,"Fuentes: Davies 2021, STEP 2 [8] · Weghuber 2022, STEP TEENS [9] · Knop 2023, OASIS 1 [10]");
  s.addNotes("15:00 · STEP 2 [8]: −9,6 % frente a −3,4 %. STEP TEENS [9]: IMC −16,1 % frente a +0,6 %. OASIS 1 [10]: −15,1 % frente a −2,4 %.");

  s=p.addSlide(); encabezado(s,"Más allá del peso: SELECT","Adultos con enfermedad cardiovascular, IMC ≥27 y sin diabetes · seguimiento medio de 39,8 meses");
  cifras(s,[["6,5 %","eventos cardiovasculares mayores con semaglutida",TEAL],["8,0 %","con placebo",GREY],["HR 0,80","IC 95 % 0,72–0,90",GOLD]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"El beneficio cardiovascular y renal se desarrolla en M6 · C3.",{fs:12.5,fondo:WARM,color:INK});
  pie(s,++n,"Fuente: Lincoff 2023, SELECT [14]");
  s.addNotes("16:30 · Solo una lámina: SELECT [14], 17 604 pacientes; muerte cardiovascular, infarto o ictus no fatal: 6,5 % frente a 8,0 % (HR 0,80; IC 95 % 0,72–0,90). Suspensión por eventos adversos: 16,6 % frente a 8,2 %. Remitir a M6 · C3.");

  barras(p,++n,"Menos diabetes","% que desarrolló diabetes tipo 2 · personas con obesidad y prediabetes",
    ["Liraglutida 3,0 mg\n160 semanas","Tirzepatida\n176 semanas"],[2,1.3],[6,13.3],"Fármaco","Placebo","%",
    "Fuentes: le Roux 2017, SCALE [22] · Jastreboff 2025, SURMOUNT-1 a 3 años [23]",
    "16:00 · Liraglutida [22]: 2 % frente a 6 %; tiempo hasta la diabetes 2,7 veces más largo (HR 0,21). Tirzepatida [23]: 1,3 % frente a 13,3 % (HR 0,07); 17 semanas después de suspender, 2,4 % frente a 13,7 %. Semaglutida y retatrutida: sin datos de prevención de diabetes en lo revisado.",
    {fmt:'0.0',w:5.6,extra:[6.4,1.6,3.0,2.4,"Riesgo relativo frente a placebo:\n\nLiraglutida HR 0,21\nTirzepatida HR 0,07\n\nAl suspender tirzepatida, el riesgo sube: 2,4 % frente a 13,7 %"]});
  barras(p,++n,"Hígado graso","% con resolución de esteatohepatitis (MASH) sin empeorar la fibrosis",
    ["Liraglutida 1,8 mg\n48 sem (LEAN)","Semaglutida 2,4 mg\n72 sem (ESSENCE)","Tirzepatida 15 mg\n52 sem (SYNERGY)"],[39,62.9,62],[9,34.3,10],"Fármaco","Placebo","%",
    "Fuentes: Armstrong 2016 [24] · Sanyal 2025 [25] · Loomba 2024 [26] · Sanyal 2024 [27]",
    "16:30 · LEAN [24]: 39 % frente a 9 % (fase 2, 52 pacientes). ESSENCE [25]: 62,9 % frente a 34,3 % (fase 3, F2–F3); mejoría de fibrosis 36,8 % frente a 22,4 %. SYNERGY-NASH [26]: 62 % frente a 10 % con 15 mg (fase 2); fibrosis 51 % frente a 30 %. Retatrutida [27]: otro desenlace, grasa hepática normal (<5 %) a 24 semanas en 86 % con 12 mg frente a 0 % con placebo. Ensayos distintos: no comparar barras entre sí.",
    {fmt:'0.0',w:5.9,extra:[6.7,1.5,2.7,3.0,"Retatrutida 12 mg (fase 2):\n\n86 % normalizó la grasa hepática a 24 semanas (placebo 0 %)\n\nEs otro desenlace: resonancia, no biopsia"]});
  mapaCalor(p,++n,"Cuadro comparativo de la familia","Qué aporta cada molécula más allá del peso",
    ["Peso","Riesgo de diabetes","Lípidos","Presión arterial","Hígado graso","Eventos cardiovasculares"],
    [["Lixisenatida",["=","≈ −2 kg, igual a placebo"],["?","Indicada en DM2"],["?","Sin datos"],["?","Sin datos"],["?","Sin datos"],["=","Neutra (ELIXA)"]],
     ["Liraglutida 3,0 mg",["++","−6,1 % (3 años)"],["++","HR 0,21"],["+","Mejor control metabólico *"],["+","Mejor control metabólico *"],["++","MASH 39 % vs 9 % (1,8 mg)"],["?","Sin datos en obesidad"]],
     ["Semaglutida 2,4 mg",["++","−14,9 %"],["?","Sin datos"],["+","Factores cardiometabólicos *"],["+","Factores cardiometabólicos *"],["++","MASH 62,9 % vs 34,3 %"],["++","HR 0,80 (SELECT)"]],
     ["Tirzepatida",["++","−20,9 %"],["++","HR 0,07"],["+","Todas las medidas cardiometabólicas *"],["+","Todas las medidas cardiometabólicas *"],["++","MASH 62 % vs 10 % (fase 2)"],["?","Sin datos en lo revisado"]],
     ["Retatrutida (investigación)",["++","−25,0 %"],["?","Sin datos"],["?","Sin datos"],["!","Hipotensión 5–6 % (TRIUMPH-2)"],["++","Grasa hepática normal 86 %"],["?","Sin datos"]]],
    "* El resumen reporta mejoría significativa sin cifras. Fuentes: [3] [14] [17] [19] [20] [21] [22] [23] [24] [25] [26] [27] [28]",
    "17:00 · Síntesis visual. Verde oscuro: cifra en un ensayo. Verde claro: mejoría significativa descrita en el resumen sin cifras (SCALE [2], STEP 1 [3], SURMOUNT-1 [17]). Ámbar: precaución; la hipotensión con retatrutida 9 y 12 mg (5 % y 6 % frente a <1 %) es de TRIUMPH-2 [28]. Blanco: no hallado en los resúmenes revisados; no significa que no exista evidencia. Las cifras de lípidos y presión arterial están en los artículos completos y conviene añadirlas antes de grabar.");

  // --- 4. Suspensión
  s=p.addSlide(); encabezado(s,"¿Qué pasa al suspenderlo?","STEP 4 · todos recibieron semaglutida 20 semanas y luego se aleatorizaron");
  cifras(s,[["−7,9 %","pérdida adicional de quien siguió con semaglutida",TEAL],["+6,9 %","peso recuperado por quien pasó a placebo",RED]],1.5);
  caja(s,0.6,3.3,8.8,1.3,"La obesidad es una enfermedad crónica: el tratamiento también lo es. Hay que conversarlo con el paciente antes de empezar.",{fs:13,bold:true});
  pie(s,++n,"Fuente: Rubino 2021, STEP 4 [5]");
  s.addNotes("18:00 · STEP 4 [5]: tras 20 semanas de semaglutida, quien continuó perdió otro 7,9 %; quien pasó a placebo recuperó 6,9 %.");

  s=p.addSlide(); encabezado(s,"Un año después de suspender","Extensión de STEP 1");
  vinetas(s,["Se recuperaron dos tercios del peso perdido",
             "Los factores cardiometabólicos volvieron hacia sus valores iniciales",
             "Plantear desde el inicio: tratamiento de largo plazo, metas realistas y plan si se suspende"],{fs:15});
  pie(s,++n,"Fuente: Wilding 2022, STEP 1 extensión [11]");
  s.addNotes("19:30 · Extensión de STEP 1 [11]: un año después de suspender, se recuperaron dos tercios del peso perdido y las mejoras cardiometabólicas se revirtieron hacia el inicio.");

  // --- 5. Seguridad
  s=p.addSlide(); encabezado(s,"Efectos gastrointestinales","Análisis de STEP 1 a 3 · semaglutida frente a placebo");
  tabla(s,[["Efecto","Con semaglutida"],["Náuseas","43,9 % (placebo 16,1 %)"],["Diarrea","29,7 %"],
    ["Vómitos","24,5 %"],["Estreñimiento","24,2 %"]],{colW:[2.2,3.0],fs:12.5,y:1.45,w:5.2});
  caja(s,6.0,1.45,3.4,3.2,"Casi todos leves o moderados, transitorios y concentrados en la escalada.\n\nSolo 4,3 % suspendió por ellos.\n\nLa pérdida de peso no depende de tener náuseas.",{fs:12,fondo:WARM,color:INK});
  pie(s,++n,"Fuente: Wharton 2022 [12]");
  s.addNotes("21:00 · Wharton 2022 [12]: náuseas 43,9 % frente a 16,1 %; diarrea 29,7 %; vómitos 24,5 %; estreñimiento 24,2 % con semaglutida. Del grupo placebo solo está verificada la cifra de náuseas; si se quieren mostrar las demás, tomarlas del artículo completo. Solo 4,3 % suspendió por efectos gastrointestinales.");

  s=p.addSlide(); encabezado(s,"Cómo prevenirlos y manejarlos");
  tarjetas(s,[["Escalar despacio","Respetar las 4 semanas por paso; no subir si persisten los síntomas."],
              ["Comer distinto","Porciones pequeñas, parar al sentir saciedad, evitar comidas muy grasas (detalle en M5 · C3)."],
              ["Hidratación","Vigilar vómitos o diarrea persistentes y la hidratación."]],1.5,2.5);
  pie(s,++n,"Fuentes: Wharton 2022 [12] · (FT) ficha técnica");
  s.addNotes("22:30 · Recomendaciones prácticas. La escalada lenta y no subir dosis con síntomas son la base. La parte nutricional se profundiza en M5 · C3. La vigilancia de la hidratación por riesgo renal ante pérdidas gastrointestinales: ficha técnica (FT).");

  s=p.addSlide(); encabezado(s,"Otros riesgos que conviene conocer");
  tarjetas(s,[["Vesícula y vías biliares","Metaanálisis de 76 ensayos: RR 1,37; mayor en ensayos de pérdida de peso (RR 2,29), con dosis altas y uso prolongado."],
              ["Neuropatía óptica (NAION)","Una cohorte retrospectiva de un solo centro encontró asociación. Es una señal, no causalidad demostrada."],
              ["Cirugía y endoscopia","Riesgo de contenido gástrico retenido: estratificar el riesgo y decidir en conjunto si se suspende."]],1.45,3.15);
  pie(s,++n,"Fuentes: He 2022 [13] · Hathaway 2024 [15] · Kindel 2024, guía multisocietaria [16]");
  s.addNotes("24:00 · He 2022 [13]: RR 1,37 global para eventos biliares; 2,29 en ensayos de pérdida de peso. Hathaway 2024 [15]: estudio retrospectivo, un centro; presentarlo con prudencia. Kindel 2024 [16]: guía multisocietaria perioperatoria; no suspender de rutina, evaluar el riesgo de cada caso.");

  s=p.addSlide(); encabezado(s,"Contraindicaciones y precauciones","Según ficha técnica (FT)");
  vinetas(s,["Antecedente personal o familiar de carcinoma medular de tiroides o de neoplasia endocrina múltiple tipo 2",
             "Antecedente de pancreatitis: usar con precaución",
             "Embarazo: no usar; suspender si se planifica un embarazo",
             "Retinopatía diabética: vigilar si hay mejora rápida de la glucemia"],{fs:14});
  pie(s,++n,"Fuente: (FT) ficha técnica · verificar con la ficha aprobada por ARCSA");
  s.addNotes("25:30 · Todo lo de esta lámina es de ficha técnica (FT). Verificar cada punto con la ficha aprobada en Ecuador antes de grabar, en especial el plazo para suspender antes de un embarazo y la advertencia de retinopatía.");

  // --- caso, mensajes, biblio
  caso(p,++n,[["Presentación","Hombre de 52 años, IMC 37, sin diabetes. Apnea del sueño. Probó dos planes de alimentación y bajó 3 %."],
              ["Inicio","Semaglutida 0,25 mg semanal, con plan de escalada de 16 semanas y control de síntomas."],
              ["Semana 10","Náuseas con 1,0 mg. Se mantiene la dosis 4 semanas más hasta que ceden; luego se sigue subiendo."],
              ["Conversación clave","Desde el inicio se habló de tratamiento de largo plazo y de lo que pasa al suspender."]],
    "26:30 · Caso inventado para la clase. Muestra la escalada flexible y la conversación sobre la duración del tratamiento.");
  // --- algoritmo
  s=p.addSlide(); encabezado(s,"Algoritmo práctico","Inicio, escalada y manejo de los síntomas");
  nodo(s,0.6,1.35,2.6,0.8,"Indicación de fármaco para la obesidad","ini");
  nodo(s,3.6,1.35,2.8,0.8,"Descartar contraindicaciones: CMT o MEN 2, embarazo (FT)","acc");
  nodo(s,6.8,1.35,2.6,0.8,"Conversar: tratamiento de largo plazo","acc");
  nodo(s,6.8,2.55,2.6,0.75,"Iniciar dosis baja y subir cada 4 semanas (FT)","acc");
  nodo(s,3.6,2.45,2.8,0.95,"¿Síntomas digestivos molestos?","dec");
  nodo(s,0.6,2.55,2.6,0.75,"Sí: mantener la dosis hasta que cedan","alt");
  nodo(s,3.6,3.75,2.8,0.75,"No: seguir subiendo hasta el mantenimiento (o 1,7 mg si no tolera)","fin");
  flecha(s,3.2,1.75,3.6,1.75); flecha(s,6.4,1.75,6.8,1.75); flecha(s,8.1,2.15,8.1,2.55);
  flecha(s,6.8,2.92,6.4,2.92); flecha(s,3.6,2.92,3.2,2.92); flecha(s,5.0,3.4,5.0,3.75);
  pie(s,++n,"Fuentes: Rubino 2022, STEP 8 [7] · Wharton 2022 [12] · Rubino 2021, STEP 4 [5] · (FT) ficha técnica");
  s.addNotes("27:00 · Algoritmo que resume la parte práctica. La opción de quedarse en 1,7 mg viene de STEP 8 [7]. Escalada cada 4 semanas y contraindicaciones: ficha técnica (FT).");

  mensajes(p,++n,["Actúan sobre el apetito y la saciedad: la pérdida de peso es clínicamente relevante y se sostiene a dos años.",
                  "Al suspenderlos, el peso vuelve: se plantean como tratamiento crónico.",
                  "Los efectos gastrointestinales se previenen con una escalada lenta."],
    "28:00 · Tres mensajes. Puente: en la clase siguiente, tirzepatida y terapias nuevas (M3 · C3).");
  bibliografia(p,++n,R2,0,8,"Bibliografía (1 de 3)");
  bibliografia(p,++n,R2,8,16,"Bibliografía (2 de 3)");
  bibliografia(p,++n,R2,16,28,"Bibliografía (3 de 3)");
  cierre(p,"Siguiente clase · M3 · C3 · Tirzepatida y terapias nuevas");
  separador(p,"Para seguir aprendiendo","Resumen visual · autoevaluación · información para el paciente");
  mapa(p,++n,"Agonistas de GLP-1: simples, duales y triples",[
    ["Una familia","Simple (GLP-1), dual (GIP + GLP-1: tirzepatida) y triple (+ glucagón: retatrutida, en investigación)."],
    ["Cuánto ayudan","Semaglutida 2,4 mg: −14,9 % a 68 semanas (STEP 1); el efecto se sostiene a 2 años."],
    ["Al suspender","El peso vuelve: dos tercios en un año. Es un tratamiento crónico."],
    ["Seguridad","Síntomas digestivos frecuentes y transitorios: escalar despacio. Vigilar vesícula."]],
    "Fuentes: Drucker 2018 [1] · Wilding 2021 [3] · Wilding 2022 [11] · Wharton 2022 [12] · He 2022 [13]");
  preguntas(p,++n,[
    ["¿Sobre qué receptores actúa la tirzepatida?",["Solo GLP-1","GIP y GLP-1","GLP-1 y glucagón","GIP, GLP-1 y glucagón"]],
    ["En STEP 1, ¿cuánto peso perdió el grupo con semaglutida 2,4 mg a 68 semanas?",["−6,4 %","−9,6 %","−14,9 %","−20,0 %"]],
    ["En STEP 4, ¿qué ocurrió con quien pasó de semaglutida a placebo?",["Siguió perdiendo peso","Mantuvo el peso","Recuperó 6,9 %","Recuperó todo el peso"]],
    ["¿Cuál es la mejor medida para prevenir los síntomas digestivos?",["Iniciar con la dosis máxima","Escalar la dosis lentamente","Tomarlo en ayunas prolongado","Suspender cada semana"]],
    ["¿Cuál es una contraindicación según la ficha técnica?",["Hipotiroidismo","Antecedente familiar de carcinoma medular de tiroides","Dislipidemia","Hígado graso"]]]);
  respuestas(p,++n,[["B","Agonista dual GIP/GLP-1 (SURMOUNT-1 [17])."],["C","−14,9 % frente a −2,4 % (STEP 1 [3])."],
    ["C","Quien continuó perdió 7,9 % más (STEP 4 [5])."],["B","Los síntomas se concentran en la escalada (Wharton [12])."],
    ["B","Carcinoma medular de tiroides o MEN 2 (FT)."]]);
  paciente(p,++n,"Su medicamento para el peso",[
    ["💉","Qué es","Un medicamento que le ayuda a sentirse satisfecho antes y a comer menos. Acompaña a la alimentación y al movimiento."],
    ["📅","Cómo usarlo","Siempre el mismo día de la semana (o cada día, según el que use). La dosis sube poco a poco, cada 4 semanas."],
    ["🍽️","Para sentirse mejor","Coma porciones pequeñas, despacio, y pare al sentirse lleno. Evite comidas muy grasosas."],
    ["⏳","Es de largo plazo","Si lo deja, el peso tiende a volver. No lo suspenda por su cuenta: hable antes con su médico."],
    ["🚫","Avise a su médico si","Planea un embarazo, va a tener una cirugía o una endoscopia."],
    ["📞","Consulte pronto si","Tiene dolor de barriga fuerte que no se quita, vómitos que no paran o cambios en la vista."]],
    "Lámina para el paciente. Lenguaje sencillo. Dolor abdominal intenso persistente (posible pancreatitis) y planificación del embarazo: ficha técnica (FT). Cirugía y endoscopia: guía multisocietaria 2024 [16]. Recuperación del peso al suspender: STEP 4 [5] y extensión de STEP 1 [11]. Cambios en la vista: señal de NAION [15], presentada con prudencia.");

  return p;
}

(async()=>{
  await deckC1().writeFile({fileName:"SEDA_Laminas_M3C1_Farmacoterapia.pptx"});
  await deckC2().writeFile({fileName:"SEDA_Laminas_M3C2_GLP1.pptx"});
  console.log("Generadas las dos presentaciones");
})();
