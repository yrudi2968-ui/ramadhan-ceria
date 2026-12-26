/* ===== MODUL CBT: bank soal, jadwal ujian, pengerjaan, dan nilai otomatis ===== */
const CBT_HEAD={
 soal:['ID','Mapel','Pertanyaan','A','B','C','D','Kunci','Bobot','Dibuat oleh','Waktu buat'],
 ujian:['ID','Judul','Mapel','Kelas','Mulai','Selesai','Durasi','Soal ID','Status'],
 hasil:['Ujian ID','NIS','Nama','Kelas','Jawaban','Nilai','Mulai','Selesai']
};
const CBT_FMT='yyyy-MM-dd HH:mm';
const CBT_TOLERANSI_MS=30000;

/* Jalankan SEKALI. Sheet yang sudah ada tidak diubah. */
function setupCBT(){
 const ss=SpreadsheetApp.getActive();
 sheet_(ss,'Bank Soal',CBT_HEAD.soal,null);
 sheet_(ss,'Ujian',CBT_HEAD.ujian,null);
 sheet_(ss,'Hasil',CBT_HEAD.hasil,null);
 ss.getSheetByName('Ujian').getRange('E2:F').setNumberFormat('@');
 ss.getSheetByName('Hasil').getRange('G2:H').setNumberFormat('@');
}

function cbtGuru_(idToken){
 const u=cariPengguna_(verifikasiToken_(idToken));
 if(!(u.modul.indexOf('*')>=0||u.modul.indexOf('cbt')>=0)) throw new Error('Peran Anda tidak boleh mengelola CBT.');
 return u;
}
function siswaValid_(nis,kelas){
 const s=data_('Siswa').find(r=>r[0]===String(nis).trim());
 if(!s||s[2]!==kelas) throw new Error('NIS atau kelas tidak cocok.');
 return {nis:s[0],nama:s[1],kelas:s[2]};
}
function nowCbt_(){return Utilities.formatDate(new Date(),TZ,CBT_FMT);}
function msCbt_(s){return Utilities.parseDate(s,TZ,CBT_FMT).getTime();}
function ujianRow_(id){return data_('Ujian').find(r=>r[0]===id)||null;}
function hasilInfo_(ujianId,nis){
 const sh=SpreadsheetApp.getActive().getSheetByName('Hasil');
 const n=sh.getLastRow()-1; if(n<1) return null;
 const data=sh.getRange(2,1,n,8).getDisplayValues();
 const i=data.findIndex(r=>r[0]===ujianId&&r[1]===nis);
 return i<0?null:{row:i+2,data:data[i]};
}

/* ----- Guru: bank soal ----- */
function cbtTambahSoal(idToken,d){
 const u=cbtGuru_(idToken);
 const pil=['A','B','C','D'].map(k=>String((d||{})[k]||'').trim());
 if(!d.pertanyaan||!String(d.pertanyaan).trim()) throw new Error('Pertanyaan wajib diisi.');
 if(pil.some(x=>!x)) throw new Error('Pilihan A sampai D wajib diisi.');
 if(['A','B','C','D'].indexOf(d.kunci)<0) throw new Error('Kunci jawaban harus A, B, C, atau D.');
 const id='S'+Utilities.formatDate(new Date(),TZ,'yyyyMMddHHmmss')+Math.floor(10+Math.random()*90);
 const lock=LockService.getScriptLock(); lock.waitLock(20000);
 try{
  SpreadsheetApp.getActive().getSheetByName('Bank Soal').appendRow([id,aman_(d.mapel||''),aman_(d.pertanyaan),
   aman_(pil[0]),aman_(pil[1]),aman_(pil[2]),aman_(pil[3]),d.kunci,Number(d.bobot)||1,u.email,nowCbt_()]);
 }finally{lock.releaseLock();}
 return {id:id};
}
function cbtDaftarSoal(idToken){
 cbtGuru_(idToken);
 return data_('Bank Soal').filter(r=>r[0]).map(r=>({id:r[0],mapel:r[1],pertanyaan:r[2],kunci:r[7],bobot:Number(r[8])||1}));
}

/* ----- Guru: jadwal ujian ----- */
function cbtBuatUjian(idToken,d){
 const u=cbtGuru_(idToken);
 const mulai=String(d.mulai||'').replace('T',' '), selesai=String(d.selesai||'').replace('T',' ');
 const re=/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/;
 if(!d.judul||!d.mapel||!d.kelas) throw new Error('Judul, mapel, dan kelas wajib diisi.');
 if(!re.test(mulai)||!re.test(selesai)) throw new Error('Tanggal mulai dan selesai wajib diisi.');
 if(msCbt_(selesai)<=msCbt_(mulai)) throw new Error('Waktu selesai harus setelah waktu mulai.');
 const durasi=Math.floor(Number(d.durasi));
 if(!(durasi>=5&&durasi<=240)) throw new Error('Durasi harus 5 sampai 240 menit.');
 if(!Array.isArray(d.soalIds)||!d.soalIds.length) throw new Error('Pilih minimal satu soal.');
 const bank=data_('Bank Soal').map(r=>r[0]);
 if(d.soalIds.some(id=>bank.indexOf(id)<0)) throw new Error('Ada soal yang tidak ditemukan di bank soal.');
 const id='U'+Utilities.formatDate(new Date(),TZ,'yyyyMMddHHmmss');
 const lock=LockService.getScriptLock(); lock.waitLock(20000);
 try{
  SpreadsheetApp.getActive().getSheetByName('Ujian').appendRow([id,aman_(d.judul),aman_(d.mapel),d.kelas,mulai,selesai,durasi,d.soalIds.join(','),'Aktif']);
 }finally{lock.releaseLock();}
 return {id:id};
}
function cbtDaftarUjian(idToken){
 cbtGuru_(idToken);
 return data_('Ujian').filter(r=>r[0]).map(r=>({id:r[0],judul:r[1],mapel:r[2],kelas:r[3],mulai:r[4],selesai:r[5],durasi:r[6],jumlahSoal:String(r[7]).split(',').length,status:r[8]}));
}
function cbtHasilUjian(idToken,ujianId){
 cbtGuru_(idToken);
 return data_('Hasil').filter(r=>r[0]===ujianId).map(r=>({nis:r[1],nama:r[2],kelas:r[3],nilai:r[5],selesai:r[7]}));
}

/* ----- Siswa ----- */
function cbtUjianSiswa(nis,kelas){
 const s=siswaValid_(nis,kelas), now=nowCbt_();
 return data_('Ujian').filter(r=>r[0]&&r[3]===kelas&&r[8]==='Aktif'&&r[4]<=now&&now<=r[5]).map(r=>{
  const h=hasilInfo_(r[0],s.nis);
  return {id:r[0],judul:r[1],mapel:r[2],durasi:Number(r[6]),selesai:r[5],sudah:!!(h&&h.data[5]!==''),nilai:h?h.data[5]:''};
 });
}
function cbtMulai(nis,kelas,ujianId){
 const s=siswaValid_(nis,kelas), u=ujianRow_(ujianId);
 if(!u||u[3]!==kelas||u[8]!=='Aktif') throw new Error('Ujian tidak tersedia untuk kelas Anda.');
 const now=nowCbt_();
 if(!(u[4]<=now&&now<=u[5])) throw new Error('Ujian belum dibuka atau sudah ditutup.');
 let h=hasilInfo_(ujianId,s.nis);
 if(h&&h.data[5]!=='') throw new Error('Anda sudah mengerjakan ujian ini.');
 if(!h){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
   SpreadsheetApp.getActive().getSheetByName('Hasil').appendRow([ujianId,s.nis,s.nama,s.kelas,'','',now,'']);
  }finally{lock.releaseLock();}
  h=hasilInfo_(ujianId,s.nis);
 }
 const batas=Math.min(msCbt_(h.data[6])+Number(u[6])*60000,msCbt_(u[5]));
 const sisa=Math.floor((batas-Date.now())/1000);
 if(sisa<=0) throw new Error('Waktu ujian sudah habis.');
 const bank=data_('Bank Soal');
 const soal=String(u[7]).split(',').map(id=>bank.find(r=>r[0]===id)).filter(Boolean)
  .map(r=>({id:r[0],pertanyaan:r[2],pilihan:{A:r[3],B:r[4],C:r[5],D:r[6]}}));
 let jawaban={};
 try{jawaban=h.data[4]?JSON.parse(h.data[4]):{};}catch(e){}
 return {judul:u[1],durasi:Number(u[6]),sisaDetik:sisa,soal:soal,jawaban:jawaban};
}
function cbtSimpanJawaban(nis,kelas,ujianId,jawaban){
 const s=siswaValid_(nis,kelas);
 const h=hasilInfo_(ujianId,s.nis);
 if(!h) throw new Error('Mulai ujian terlebih dahulu.');
 if(h.data[5]!=='') throw new Error('Ujian sudah dikirim.');
 SpreadsheetApp.getActive().getSheetByName('Hasil').getRange(h.row,5).setValue(JSON.stringify(jawaban||{}));
 return {ok:true};
}
function cbtKirim(nis,kelas,ujianId,jawaban){
 const s=siswaValid_(nis,kelas), u=ujianRow_(ujianId);
 if(!u) throw new Error('Ujian tidak ditemukan.');
 const h=hasilInfo_(ujianId,s.nis);
 if(!h) throw new Error('Mulai ujian terlebih dahulu.');
 if(h.data[5]!=='') throw new Error('Ujian sudah dikirim.');
 const batas=Math.min(msCbt_(h.data[6])+Number(u[6])*60000,msCbt_(u[5]));
 let ans=jawaban||{};
 if(Date.now()>batas+CBT_TOLERANSI_MS){try{ans=h.data[4]?JSON.parse(h.data[4]):{}}catch(e){ans={}}}
 const bank=data_('Bank Soal');
 let total=0,skor=0;
 String(u[7]).split(',').forEach(id=>{
  const r=bank.find(x=>x[0]===id); if(!r) return;
  const bobot=Number(r[8])||1; total+=bobot;
  if(ans[id]===r[7]) skor+=bobot;
 });
 const nilai=total?Math.round(skor/total*100):0;
 const now=nowCbt_();
 const lock=LockService.getScriptLock(); lock.waitLock(20000);
 try{
  SpreadsheetApp.getActive().getSheetByName('Hasil').getRange(h.row,5,1,4)
   .setValues([[JSON.stringify(ans),nilai,h.data[6],now]]);
  SpreadsheetApp.flush();
 }finally{lock.releaseLock();}
 return {nilai:nilai};
}
