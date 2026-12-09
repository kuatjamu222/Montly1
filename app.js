let chart;
function setTheme(t){ document.body.dataset.theme=t; localStorage.setItem('tema',t); }
function hitung(){
  const batubara=parseFloat(document.getElementById('batubara').value)||0;
  const ob=parseFloat(document.getElementById('ob').value)||0;
  const ritase=parseFloat(document.getElementById('ritase').value)||0;
  const bbm=parseFloat(document.getElementById('bbm').value)||0;
  const sr= batubara? (ob/batubara):0;
  const bbmBcm= ob? (bbm/ob):0;
  const bbmMt= batubara? (bbm/batubara):0;
  const perRit= ritase? (batubara/ritase):0;
  document.getElementById('kBatubara').innerText=batubara.toLocaleString('id-ID');
  document.getElementById('kOB').innerText=ob.toLocaleString('id-ID');
  document.getElementById('kSR').innerText='1 : '+sr.toFixed(2);
  document.getElementById('kBBM1').innerText=bbmBcm.toFixed(2)+' L/BCM';
  document.getElementById('kBBM2').innerText=bbmMt.toFixed(2)+' L/MT';
  document.getElementById('kRit').innerText=perRit.toFixed(1)+' MT';
  const data={periode:document.getElementById('periode').value,batubara,ob,ritase,bbm,sr,bbmBcm,bbmMt,perRit,tujuan:document.getElementById('tujuan').value};
  localStorage.setItem('laporan',JSON.stringify(data));
  gambarChart(batubara,ob);
}
function gambarChart(batubara,ob){
  const ctx=document.getElementById('chartProduksi');
  if(chart) chart.destroy();
  chart=new Chart(ctx,{type:'bar',data:{labels:['Batubara (MT)','OB (BCM)'],datasets:[{label:'Produksi',data:[batubara,ob],backgroundColor:['#facc15','#38bdf8']}]},options:{responsive:true,plugins:{title:{display:true,text:'Produksi vs Overburden'}}}});
}
function getData(){ return JSON.parse(localStorage.getItem('laporan')||'{}'); }

function exportExcel(){
  const d=getData(); const ws=XLSX.utils.json_to_sheet([{Periode:d.periode,Batubara_MT:d.batubara,OB_BCM:d.ob,Ritase:d.ritase,BBM_Liter:d.bbm,SR:d.sr,BBM_per_BCM:d.bbmBcm,BBM_per_MT:d.bbmMt}]);
  const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Laporan"); XLSX.writeFile(wb,"Laporan_KASMILI-BMB.xlsx");
}
async function exportPPTX(){
  const d=getData(); let pptx=new PptxGenJS();
  let s1=pptx.addSlide(); s1.addText("LAPORAN BULANAN - PIT KASMILI-BMB",{x:0.5,y:0.5,fontSize:28,bold:true});
  s1.addText(`Periode: ${d.periode}\nPT. Indomarta Multi Mining\nTujuan: ${d.tujuan}`,{x:0.5,y:1.5,fontSize:16});
  let s2=pptx.addSlide(); s2.addText("Ringkasan Kinerja",{x:0.5,y:0.3,fontSize:24,bold:true});
  s2.addText(`Batubara: ${d.batubara} MT\nOverburden: ${d.ob} BCM\nSR: 1 : ${d.sr?.toFixed(2)}\nBBM: ${d.bbm} Liter (${d.bbmBcm?.toFixed(2)} L/BCM, ${d.bbmMt?.toFixed(2)} L/MT)\nRitase: ${d.ritase} (${d.perRit?.toFixed(1)} MT/ritase)`,{x:0.5,y:1,fontSize:16});
  await pptx.writeFile({fileName:"Laporan_KASMILI-BMB.pptx"});
}
function exportPDF(){
  const {jsPDF}=window.jspdf; const d=getData(); const doc=new jsPDF();
  doc.setFontSize(18); doc.text("LAPORAN BULANAN PIT KASMILI-BMB",10,15);
  doc.setFontSize(12); doc.text(`Periode: ${d.periode}`,10,25);
  doc.text(`Batubara: ${d.batubara} MT`,10,35); doc.text(`Overburden: ${d.ob} BCM`,10,45);
  doc.text(`SR: 1 : ${d.sr?.toFixed(2)}`,10,55); doc.text(`BBM: ${d.bbm} Liter`,10,65);
  doc.text(`Ritase: ${d.ritase}`,10,75); doc.save("Laporan_KASMILI-BMB.pdf");
}
window.onload=()=>{ const t=localStorage.getItem('tema'); if(t){document.body.dataset.theme=t; document.getElementById('themeSelect').value=t;} hitung(); if('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js'); }