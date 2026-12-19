/* Al-Maktab Smart Office - browser-side prototype */
const $=id=>document.getElementById(id);
let currentFile=null, currentTask="", workbook=null, extractedText="", pdfDoc=null;
const supported=["docx","xlsx","xls","pdf","png","jpg","jpeg"];
function extOf(f){return f.name.split(".").pop().toLowerCase()}
function setStatus(s,kind="info"){$("status").textContent=s;$("status").dataset.kind=kind}
function showFile(f){
 if(!f)return;const ext=extOf(f);
 if(!supported.includes(ext)){setStatus("نوع الملف غير مدعوم. اختر Word أو Excel أو PDF أو صورة.","error");return}
 currentFile=f;$("fileName").textContent=f.name;$("fileSize").textContent=`${(f.size/1024/1024).toFixed(2)} MB`;$("fileSymbol").textContent=ext.toUpperCase();$("filePanel").classList.remove("hidden");
 $("recent").textContent=`${f.name} — ${ext.toUpperCase()}`; $("preview").classList.add("hidden");$("previewText").textContent="";
 extractedText="";workbook=null;pdfDoc=null;setStatus("تم اختيار الملف. اضغط «قراءة الملف» لمعاينة محتواه.");
}
$("fileInput").addEventListener("change",e=>showFile(e.target.files[0]));
$("dropzone").addEventListener("dragover",e=>{e.preventDefault();$("dropzone").classList.add("drag")});
$("dropzone").addEventListener("dragleave",()=>$("dropzone").classList.remove("drag"));
$("dropzone").addEventListener("drop",e=>{e.preventDefault();$("dropzone").classList.remove("drag");showFile(e.dataTransfer.files[0])});
$("removeFile").onclick=()=>{currentFile=null;$("fileInput").value="";$("filePanel").classList.add("hidden");$("preview").classList.add("hidden");setStatus("ارفع ملفاً للبدء.")};
document.querySelectorAll(".task").forEach(b=>b.onclick=()=>{document.querySelectorAll(".task").forEach(x=>x.classList.remove("selected"));b.classList.add("selected");currentTask=b.dataset.task;});
function needLib(name){if(!window[name])throw Error("مكتبة معالجة الملفات لم تُحمّل. تحقق من اتصال الإنترنت ثم أعد تحميل الصفحة.")}
async function readFile(){
 if(!currentFile)throw Error("اختر ملفاً أولاً.");
 const ext=extOf(currentFile);let text="";
 if(ext==="txt"){text=await currentFile.text()}
 else if(ext==="xlsx"||ext==="xls"){
  needLib("XLSX");const data=await currentFile.arrayBuffer();workbook=XLSX.read(data,{type:"array"});
  text=workbook.SheetNames.map(n=>`ورقة: ${n}\n`+XLSX.utils.sheet_to_csv(workbook.Sheets[n])).join("\n\n");
 } else if(ext==="docx"){
  needLib("mammoth");const data=await currentFile.arrayBuffer();const result=await mammoth.extractRawText({arrayBuffer:data});text=result.value;
 } else if(ext==="pdf"){
  needLib("pdfjsLib");const data=await currentFile.arrayBuffer();pdfDoc=await pdfjsLib.getDocument({data}).promise;
  const pages=[];for(let i=1;i<=pdfDoc.numPages;i++){const page=await pdfDoc.getPage(i);const content=await page.getTextContent();pages.push(`--- الصفحة ${i} ---\n`+content.items.map(x=>x.str).join(" "))}
  text=pages.join("\n\n");if(!text.trim())text="لم يُعثر على نص قابل للاستخراج. يبدو أن PDF مصوّر؛ يلزم OCR في إصدار لاحق.";
 } else if(["png","jpg","jpeg"].includes(ext)){text="تم رفع صورة. يمكن معاينتها، لكن تحويلها إلى نص (OCR) غير مفعّل في هذه النسخة."}
 extractedText=text;$("previewText").textContent=text.slice(0,30000)||"لم يتم العثور على نص قابل للعرض.";$("preview").classList.remove("hidden");
 setStatus("اكتملت قراءة الملف. يمكنك نسخ النص أو تنفيذ استبدال نصي أساسي.","success");
}
$("readBtn").onclick=async()=>{try{setStatus("جارٍ قراءة الملف...");await readFile()}catch(e){setStatus(e.message,"error")}};
$("copyText").onclick=async()=>{if(!extractedText)return setStatus("لا يوجد نص لنسخه.","error");await navigator.clipboard.writeText(extractedText);setStatus("تم نسخ النص المستخرج.","success")};
$("startBtn").onclick=async()=>{
 if(!currentFile)return setStatus("يرجى رفع ملف أولاً.","error");
 if(!currentTask)return setStatus("يرجى اختيار نوع المهمة.","error");
 const instruction=$("instruction").value.trim();if(!instruction)return setStatus("اكتب التعليمات المطلوبة.","error");
 try{
  if(!extractedText)await readFile();
  if(currentTask==="extract"){setStatus("تم استخراج المحتوى وعرضه في منطقة المعاينة. استخدم زر النسخ لحفظه.","success");return}
  const match=instruction.match(/(?:استبدل|بدّل|غير|غيّر)\s+(.+?)\s+(?:بـ|ب|إلى|الى)\s+(.+?)(?:[،,.]|$)/);
  if(!match){setStatus("تمت قراءة الملف، لكن تنفيذ هذه التعليمات يحتاج محرّك ذكاء اصطناعي. جرّب صيغة: استبدل [النص القديم] بـ [النص الجديد]، أو استخدم الاستخراج.","error");return}
  const oldText=match[1].trim(),newText=match[2].trim();
  if(extOf(currentFile)==="xlsx"||extOf(currentFile)==="xls"){
   needLib("XLSX");let count=0;for(const sheetName of workbook.SheetNames){const ws=workbook.Sheets[sheetName];for(const cell of Object.keys(ws)){if(cell[0]==="!")continue;const v=ws[cell];if(v&&typeof v.v==="string"&&v.v.includes(oldText)){v.v=v.v.split(oldText).join(newText);count++}}}
   if(!count)return setStatus("لم يتم العثور على النص القديم في خلايا Excel.","error");
   const out=XLSX.write(workbook,{bookType:"xlsx",type:"array"});download(new Blob([out],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),currentFile.name.replace(/\.(xlsx|xls)$/i,"")+"_معدل.xlsx");
   setStatus(`تم استبدال النص في ${count} خلية وتنزيل نسخة Excel معدلة.`,"success");
  } else if(extOf(currentFile)==="docx"){
   needLib("JSZip");const zip=await JSZip.loadAsync(await currentFile.arrayBuffer());const doc=zip.file("word/document.xml");
   if(!doc)throw Error("تعذر العثور على محتوى Word داخل الملف.");
   let xml=await doc.async("string");const escaped=oldText.replace(/[.*+?^${}()|[\]\\]/g,"\\$&");const re=new RegExp(escaped,"g");
   const count=(xml.match(re)||[]).length;if(!count)return setStatus("لم يتم العثور على النص القديم في ملف Word.","error");
   // Replace within XML text nodes; formatting runs and document structure are otherwise retained.
   xml=xml.replace(re,newText.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;"));
   zip.file("word/document.xml",xml);const out=await zip.generateAsync({type:"blob",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"});
   download(out,currentFile.name.replace(/\.docx$/i,"")+"_معدل.docx");setStatus(`تم استبدال ${count} ظهوراً داخل XML وتنزيل نسخة Word. راجع توزيع النص إذا كان موزعاً على عدة أجزاء تنسيق.`,"success");
  } else if(extOf(currentFile)==="pdf"){
   setStatus("تم استخراج النص. لا يمكن استبدال النص الأصلي داخل PDF بشكل موثوق مع الحفاظ على تخطيطه في هذه النسخة. يمكنك تصدير النص المستخرج إلى PDF جديد.","error");
  } else setStatus("هذا النوع من الملفات يدعم المعاينة فقط حالياً.","error");
 }catch(e){setStatus(e.message,"error")}
};
function download(blob,name){const url=URL.createObjectURL(blob);const a=document.createElement("a");a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1500)}

$("ocrBtn").onclick=async()=>{
 if(!currentFile)return setStatus("اختر صورة أو PDF أولاً.","error");
 try{
  needLib("Tesseract");let canvases=[];
  if(["png","jpg","jpeg"].includes(extOf(currentFile))){
   const img=new Image();img.src=URL.createObjectURL(currentFile);await img.decode();const c=document.createElement("canvas");c.width=img.naturalWidth;c.height=img.naturalHeight;c.getContext("2d").drawImage(img,0,0);canvases=[c];URL.revokeObjectURL(img.src);
  }else if(extOf(currentFile)==="pdf"){
   needLib("pdfjsLib");const data=await currentFile.arrayBuffer();const doc=await pdfjsLib.getDocument({data}).promise;
   for(let i=1;i<=Math.min(doc.numPages,10);i++){const page=await doc.getPage(i);const vp=page.getViewport({scale:1.5});const c=document.createElement("canvas");c.width=vp.width;c.height=vp.height;await page.render({canvasContext:c.getContext("2d"),viewport:vp}).promise;canvases.push(c);}
  }else return setStatus("OCR متاح للصور وPDF فقط.","error");
  const worker=await Tesseract.createWorker("ara+eng");let out=[];
  for(let i=0;i<canvases.length;i++){setStatus(`جارٍ التعرف الضوئي على الصفحة ${i+1} من ${canvases.length}...`);const r=await worker.recognize(canvases[i]);out.push(r.data.text)}
  await worker.terminate();extractedText=out.join("\n\n");$("previewText").textContent=extractedText;$("preview").classList.remove("hidden");setStatus("انتهى OCR. راجع النص لأن دقة التعرف تعتمد على وضوح الصورة.","success");
 }catch(e){setStatus("تعذر تشغيل OCR: "+e.message,"error")}
};
$("exportPdf").onclick=async()=>{
 if(!extractedText)return setStatus("اقرأ الملف أو نفّذ OCR أولاً.","error");
 try{needLib("PDFLib");const {PDFDocument,StandardFonts,rgb}=PDFLib;const pdf=await PDFDocument.create();const font=await pdf.embedFont(StandardFonts.Helvetica);const lines=extractedText.replace(/[^\x00-\x7F]/g,"?").split(/\r?\n/);let page=pdf.addPage([595,842]),y=800;
 for(const line of lines){if(y<45){page=pdf.addPage([595,842]);y=800;}page.drawText(line.slice(0,110),{x:40,y,size:9,font,color:rgb(0.1,0.1,0.1)});y-=14;}
 const bytes=await pdf.save();download(new Blob([bytes],{type:"application/pdf"}),"مستند-مستخرج.pdf");setStatus("تم إنشاء PDF جديد من النص المستخرج. ملاحظة: دعم العربية وتشكيلها في هذا التصدير محدود.","success");
 }catch(e){setStatus("تعذر إنشاء PDF: "+e.message,"error")}
};


// Installable PWA support (Android Chrome / supported browsers).
let deferredInstallPrompt = null;
const installButton = document.getElementById('installApp');
window.addEventListener('beforeinstallprompt', (event) => {
  event.preventDefault();
  deferredInstallPrompt = event;
  if (installButton) installButton.hidden = false;
});
if (installButton) {
  installButton.addEventListener('click', async () => {
    if (!deferredInstallPrompt) {
      alert('إذا لم يظهر خيار التثبيت، افتح قائمة المتصفح ⋮ ثم اختر «إضافة إلى الشاشة الرئيسية» أو «تثبيت التطبيق».');
      return;
    }
    deferredInstallPrompt.prompt();
    await deferredInstallPrompt.userChoice;
    deferredInstallPrompt = null;
    installButton.hidden = true;
  });
}
window.addEventListener('appinstalled', () => {
  if (installButton) installButton.hidden = true;
});
if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  });
}
