/**
 * YEARBOOOK DARI HQ x NASYWA
 * Google Apps Script backend: Sheets database + Drive photo storage.
 * Deploy as Web App: Execute as Me; access Anyone.
 */
const APP = {
  title: 'Yearboook dari HQ x Nasywa',
  sheets: {
    Users: ['id','name','username','passwordHash','salt','role','classAccess','createdAt','active'],
    Classes: ['id','name','createdAt'],
    Majors: ['id','name','createdAt'],
    GroupPhotos: ['id','type','className','major','sessionName','teacher','date','notes','driveFileId','driveUrl','thumbnailUrl','createdAt','createdBy'],
    ProfilePhotos: ['id','type','personType','className','major','name','quotes','date','driveFileId','driveUrl','thumbnailUrl','createdAt','createdBy'],
    ActivityLogs: ['id','user','action','detail','createdAt'],
    Settings: ['key','value']
  }
};
function doGet(){ return json_({ok:true,app:APP.title,status:'online'}); }
function doPost(e){
  try {
    const req=JSON.parse((e.postData&&e.postData.contents)||'{}');
    const result=dispatch_(req);
    return json_({ok:true,...result});
  } catch(err){ return json_({ok:false,error:String(err.message||err)}); }
}
function json_(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
function db_(){const id=PropertiesService.getScriptProperties().getProperty('DB_ID');if(!id)throw new Error('Database belum disiapkan. Jalankan setupHQ() dari Apps Script.');return SpreadsheetApp.openById(id);}
function sheet_(name){const s=db_().getSheetByName(name);if(!s)throw new Error('Sheet '+name+' tidak ditemukan. Jalankan setupHQ().');return s;}
function rows_(name){const s=sheet_(name),v=s.getDataRange().getValues();if(v.length<2)return [];const h=v[0];return v.slice(1).filter(r=>r.some(x=>x!=='')).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])));}
function append_(name,obj){const s=sheet_(name),h=s.getRange(1,1,1,s.getLastColumn()).getValues()[0];s.appendRow(h.map(k=>obj[k]===undefined?'':obj[k]));}
function id_(){return Utilities.getUuid();}
function now_(){return new Date().toISOString();}
function hash_(p,s){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s+'|'+p,Utilities.Charset.UTF_8));}
function dispatch_(r){
  if(r.action==='login')return login_(r);
  if(r.action==='health')return {status:'ok'};
  const u=auth_(r.token);
  if(r.action==='me')return {user:publicUser_(u)};
  if(r.action==='bootstrap')return bootstrap_(u);
  if(r.action==='saveGroup')return savePhoto_(u,r.record,'Group');
  if(r.action==='saveProfile')return savePhoto_(u,r.record,'Profil');
  if(r.action==='addCategory')return addCategory_(u,r);
  if(r.action==='updateCategory')return updateCategory_(u,r);
  if(r.action==='deleteCategory')return deleteCategory_(u,r);
  if(r.action==='createUser')return createUser_(u,r.user);
  if(r.action==='updateUser')return updateUser_(u,r.user);
  if(r.action==='deleteUser')return deleteUser_(u,r);
  if(r.action==='updatePhoto')return updatePhoto_(u,r);
  if(r.action==='deletePhoto')return deletePhoto_(u,r);
  if(r.action==='changePassword')return changePassword_(u,r);
  throw new Error('Aksi tidak dikenal.');
}
function login_(r){
  const username=String(r.username||'').trim();
  const user=rows_('Users').find(x=>String(x.username).toLowerCase()===username.toLowerCase()&&String(x.active)!=='false');
  if(!user||hash_(String(r.password||''),user.salt)!==user.passwordHash)throw new Error('Username atau password salah.');
  const token=Utilities.getUuid()+Utilities.getUuid();
  CacheService.getScriptCache().put('sess_'+token,JSON.stringify({id:user.id,username:user.username}),21600);
  log_(user.username,'LOGIN','Login berhasil');
  return {session:{token,user:publicUser_(user)}};
}
function auth_(token){
  if(!token)throw new Error('Sesi tidak ditemukan. Silakan login kembali.');
  const s=CacheService.getScriptCache().get('sess_'+token);
  if(!s)throw new Error('Sesi berakhir. Silakan login kembali.');
  const v=JSON.parse(s),u=rows_('Users').find(x=>x.id===v.id&&String(x.active)!=='false');
  if(!u)throw new Error('Akun tidak aktif.');
  return u;
}
function publicUser_(u){return {id:u.id,name:u.name,username:u.username,role:u.role,classAccess:u.classAccess||'',active:String(u.active)!=='false'};}
function requireAdmin_(u){if(u.role!=='Administrator')throw new Error('Akses khusus Administrator.');}
function bootstrap_(u){
  let groups=rows_('GroupPhotos'),profiles=rows_('ProfilePhotos');
  if(u.role==='Guru'||u.role==='Percetakan'){
    const allowed=String(u.classAccess||'').split(',').map(x=>x.trim()).filter(Boolean);
    if(allowed.length&&!allowed.includes('Semua')){groups=groups.filter(x=>allowed.includes(x.className));profiles=profiles.filter(x=>allowed.includes(x.className));}
  }
  const settings=Object.fromEntries(rows_('Settings').map(x=>[x.key,x.value]));
  return {data:{classes:rows_('Classes'),majors:rows_('Majors'),groupPhotos:groups,profilePhotos:profiles,users:u.role==='Administrator'?rows_('Users').map(publicUser_):[],driveRootUrl:settings.driveRootUrl||''}};
}
function addCategory_(u,r){requireAdmin_(u);const kind=r.kind;if(!['classes','majors'].includes(kind))throw new Error('Kategori tidak valid.');const name=String(r.name||'').trim();if(!name)throw new Error('Nama kategori wajib diisi.');const sh=kind==='classes'?'Classes':'Majors';if(rows_(sh).some(x=>String(x.name).toLowerCase()===name.toLowerCase()))throw new Error('Kategori sudah ada.');append_(sh,{id:id_(),name,createdAt:now_()});log_(u.username,'ADD_CATEGORY',sh+': '+name);return {success:true};}
function createUser_(u,v){requireAdmin_(u);if(!v)throw new Error('Data pengguna kosong.');const username=String(v.username||'').trim();if(!username||!v.name||String(v.password||'').length<8)throw new Error('Nama, username, dan password minimal 8 karakter wajib diisi.');if(!['Guru','Percetakan'].includes(v.role))throw new Error('Role tidak valid.');if(rows_('Users').some(x=>String(x.username).toLowerCase()===username.toLowerCase()))throw new Error('Username sudah digunakan.');const salt=id_();append_('Users',{id:id_(),name:String(v.name).trim(),username,passwordHash:hash_(v.password,salt),salt,role:v.role,classAccess:String(v.classAccess||'Semua'),createdAt:now_(),active:true});log_(u.username,'CREATE_USER',username+' / '+v.role);return {success:true};}

function rowById_(shName,id){const sh=sheet_(shName),v=sh.getDataRange().getValues(),h=v[0],ix=h.indexOf('id');if(ix<0)throw new Error('Kolom ID tidak ditemukan.');const n=v.findIndex((r,i)=>i>0&&String(r[ix])===String(id));if(n<1)throw new Error('Data tidak ditemukan.');return {sh,v,h,row:n+1,values:v[n]};}
function patchRow_(ref,obj){Object.keys(obj).forEach(k=>{const c=ref.h.indexOf(k);if(c>=0)ref.sh.getRange(ref.row,c+1).setValue(obj[k]);});}
function updateCategory_(u,r){requireAdmin_(u);const kind=r.kind,sh=kind==='classes'?'Classes':kind==='majors'?'Majors':'';if(!sh)throw new Error('Kategori tidak valid.');const name=String(r.name||'').trim();if(!name)throw new Error('Nama kategori wajib diisi.');const ref=rowById_(sh,r.id);if(rows_(sh).some(x=>x.id!==r.id&&String(x.name).toLowerCase()===name.toLowerCase()))throw new Error('Nama kategori sudah digunakan.');patchRow_(ref,{name});log_(u.username,'UPDATE_CATEGORY',sh+': '+name);return {success:true};}
function deleteCategory_(u,r){requireAdmin_(u);const kind=r.kind,sh=kind==='classes'?'Classes':kind==='majors'?'Majors':'';if(!sh)throw new Error('Kategori tidak valid.');const ref=rowById_(sh,r.id),name=String(ref.values[ref.h.indexOf('name')]);const linked=[...rows_('GroupPhotos'),...rows_('ProfilePhotos')].some(x=>(kind==='classes'?x.className:x.major)===name);if(linked)throw new Error('Kategori masih digunakan oleh data foto. Ubah/hapus data foto terkait terlebih dahulu.');ref.sh.deleteRow(ref.row);log_(u.username,'DELETE_CATEGORY',sh+': '+name);return {success:true};}
function updateUser_(u,v){requireAdmin_(u);if(v&&String(v.id)===String(u.id)&&v.active===false)throw new Error('Akun administrator yang sedang digunakan tidak dapat dinonaktifkan.');if(!v||!v.id)throw new Error('Pengguna tidak valid.');const ref=rowById_('Users',v.id),target=String(ref.values[ref.h.indexOf('username')]);const name=String(v.name||'').trim(),username=String(v.username||'').trim(),role=String(v.role||'');if(!name||!username||!['Guru','Percetakan','Administrator'].includes(role))throw new Error('Nama, username, dan role wajib diisi.');if(rows_('Users').some(x=>x.id!==v.id&&String(x.username).toLowerCase()===username.toLowerCase()))throw new Error('Username sudah digunakan.');const patch={name,username,role,classAccess:String(v.classAccess||'Semua'),active:v.active!==false&&v.active!=='false'};if(v.password){if(String(v.password).length<8)throw new Error('Password minimal 8 karakter.');const salt=id_();patch.salt=salt;patch.passwordHash=hash_(v.password,salt);}patchRow_(ref,patch);log_(u.username,'UPDATE_USER',target);return {success:true};}
function deleteUser_(u,r){requireAdmin_(u);if(String(r.id)===String(u.id))throw new Error('Akun yang sedang digunakan tidak dapat dihapus.');const ref=rowById_('Users',r.id),username=String(ref.values[ref.h.indexOf('username')]);if(ref.values[ref.h.indexOf('role')]==='Administrator'&&rows_('Users').filter(x=>x.role==='Administrator'&&String(x.active)!=='false').length<=1)throw new Error('Administrator aktif terakhir tidak boleh dihapus.');ref.sh.deleteRow(ref.row);log_(u.username,'DELETE_USER',username);return {success:true};}
function photoSheet_(type){if(type==='Group')return 'GroupPhotos';if(type==='Profil')return 'ProfilePhotos';throw new Error('Jenis foto tidak valid.');}
function updatePhoto_(u,r){if(u.role==='Percetakan')throw new Error('Tidak memiliki izin mengubah data.');const sh=photoSheet_(r.type),ref=rowById_(sh,r.id),v=r.record||{};const cls=String(v.className||'').trim(),major=String(v.major||'').trim();if(!cls||!major)throw new Error('Kelas dan jurusan wajib diisi.');const allowed=String(u.classAccess||'Semua').split(',').map(x=>x.trim());if(u.role!=='Administrator'&&allowed.length&&!allowed.includes('Semua')&&!allowed.includes(cls))throw new Error('Tidak memiliki akses ke kelas ini.');const patch={className:cls,major,date:String(v.date||'')};if(r.type==='Group'){if(!String(v.sessionName||'').trim())throw new Error('Nama sesi wajib diisi.');Object.assign(patch,{sessionName:String(v.sessionName),teacher:String(v.teacher||''),notes:String(v.notes||'')});}else{if(!String(v.name||'').trim())throw new Error('Nama wajib diisi.');Object.assign(patch,{name:String(v.name),quotes:String(v.quotes||''),personType:String(v.personType||'Siswa'),type:'Profil'});}
 if(!v.imageData){const existingId=String(ref.values[ref.h.indexOf('driveFileId')]||'');if(existingId)try{DriveApp.getFileById(existingId).moveTo(getClassFolder_(cls,major,r.type))}catch(e){throw new Error('Metadata berubah tetapi file Drive gagal dipindahkan: '+e.message)}}
 if(v.imageData){const m=String(v.imageData).match(/^data:image\/(jpeg|png|webp);base64,([\s\S]+)$/);if(!m)throw new Error('Foto pengganti tidak valid.');const bytes=Utilities.base64Decode(m[2]);if(bytes.length>12*1024*1024)throw new Error('Foto terlalu besar (maksimal 12 MB).');const folder=getClassFolder_(cls,major,r.type),oldId=String(ref.values[ref.h.indexOf('driveFileId')]||'');const ext=m[1]==='jpeg'?'jpg':m[1],base=r.type==='Group'?v.sessionName:v.name;const file=folder.createFile(Utilities.newBlob(bytes,'image/'+m[1],safe_(base)+'_'+Date.now()+'.'+ext));file.setDescription(`${APP.title} | ${cls} | ${major}`);patch.driveFileId=file.getId();patch.driveUrl=file.getUrl();patch.thumbnailUrl='https://drive.google.com/thumbnail?id='+file.getId()+'&sz=w600';if(oldId)try{DriveApp.getFileById(oldId).setTrashed(true)}catch(e){}}
 patchRow_(ref,patch);log_(u.username,'UPDATE_'+r.type,String(r.id));return {success:true};}
function deletePhoto_(u,r){if(u.role==='Percetakan')throw new Error('Tidak memiliki izin menghapus foto.');const sh=photoSheet_(r.type),ref=rowById_(sh,r.id),fileId=String(ref.values[ref.h.indexOf('driveFileId')]||'');ref.sh.deleteRow(ref.row);if(fileId)try{DriveApp.getFileById(fileId).setTrashed(true)}catch(e){}log_(u.username,'DELETE_'+r.type,String(r.id));return {success:true};}

function savePhoto_(u,r,type){
  if(!r)throw new Error('Data foto kosong.');
  if(u.role==='Percetakan')throw new Error('Akun Percetakan hanya memiliki akses melihat dan mengunduh foto.');
  const cls=String(r.className||'').trim(),major=String(r.major||'').trim();
  if(!cls||!major)throw new Error('Kelas dan jurusan wajib dipilih.');
  if(type==='Group'&&!String(r.sessionName||'').trim())throw new Error('Nama sesi wajib diisi.');
  if(type==='Profil'&&!String(r.name||'').trim())throw new Error('Nama wajib diisi.');
  const allowed=String(u.classAccess||'Semua').split(',').map(x=>x.trim());
  if(u.role!=='Administrator'&&allowed.length&&!allowed.includes('Semua')&&!allowed.includes(cls))throw new Error('Anda tidak memiliki akses ke kelas ini.');
  const folder=getClassFolder_(cls,major,type);
  const raw=String(r.imageData||'');const m=raw.match(/^data:image\/(jpeg|png|webp);base64,([\s\S]+)$/);if(!m)throw new Error('Data foto tidak valid.');
  const bytes=Utilities.base64Decode(m[2]);if(bytes.length>12*1024*1024)throw new Error('Foto terlalu besar (maksimal 12 MB).');
  const ext=m[1]==='jpeg'?'jpg':m[1],name=type==='Group'?`${safe_(r.sessionName)}_${Date.now()}.${ext}`:`${safe_(r.name)}_${Date.now()}.${ext}`;
  const file=folder.createFile(Utilities.newBlob(bytes,'image/'+m[1],name));file.setDescription(`${APP.title} | ${cls} | ${major}`);
  const url=file.getUrl(),date=r.date||now_().slice(0,10);
  const rec=type==='Group'?{id:id_(),type:'Group',className:cls,major,sessionName:String(r.sessionName),teacher:String(r.teacher||''),date,notes:String(r.notes||''),driveFileId:file.getId(),driveUrl:url,thumbnailUrl:'https://drive.google.com/thumbnail?id='+file.getId()+'&sz=w600',createdAt:now_(),createdBy:u.username}:{id:id_(),type:'Profil',personType:String(r.personType||'Siswa'),className:cls,major,name:String(r.name),quotes:String(r.quotes||''),date,driveFileId:file.getId(),driveUrl:url,thumbnailUrl:'https://drive.google.com/thumbnail?id='+file.getId()+'&sz=w600',createdAt:now_(),createdBy:u.username};
  append_(type==='Group'?'GroupPhotos':'ProfilePhotos',rec);log_(u.username,'UPLOAD_'+type,name);return {success:true,driveUrl:url};
}
function getClassFolder_(cls,major,type){
  const root=getRootFolder_(),classFolder=folder_(root,safe_(cls)),majorFolder=folder_(classFolder,safe_(major)),typeFolder=folder_(majorFolder,type==='Group'?'PHOTO GROUP':'PHOTO PROFIL');return typeFolder;
}
function getRootFolder_(){
  const props=PropertiesService.getScriptProperties();let id=props.getProperty('DRIVE_ROOT_ID');
  if(id){try{return DriveApp.getFolderById(id)}catch(e){}}
  const f=DriveApp.createFolder('YEARBOOOK DARI HQ x NASYWA');props.setProperty('DRIVE_ROOT_ID',f.getId());
  const set=rows_('Settings');const row=set.find(x=>x.key==='driveRootUrl');if(row){const s=sheet_('Settings');const rr=set.findIndex(x=>x.key==='driveRootUrl')+2;s.getRange(rr,2).setValue(f.getUrl())}else append_('Settings',{key:'driveRootUrl',value:f.getUrl()});
  return f;
}
function folder_(parent,name){const it=parent.getFoldersByName(name);return it.hasNext()?it.next():parent.createFolder(name);}
function safe_(s){return String(s||'').replace(/[\\/:*?"<>|#%{}~&]/g,'-').trim().slice(0,90)||'Tanpa Nama';}
function changePassword_(u,r){const old=String(r.oldPassword||''),p=String(r.newPassword||'');if(hash_(old,u.salt)!==u.passwordHash)throw new Error('Password lama salah.');if(p.length<10)throw new Error('Password baru minimal 10 karakter.');const salt=id_();const s=sheet_('Users'),v=s.getDataRange().getValues(),h=v[0],row=v.findIndex((x,i)=>i>0&&x[h.indexOf('id')]===u.id);s.getRange(row+1,h.indexOf('salt')+1).setValue(salt);s.getRange(row+1,h.indexOf('passwordHash')+1).setValue(hash_(p,salt));return {success:true};}
function log_(user,action,detail){try{append_('ActivityLogs',{id:id_(),user,action,detail,createdAt:now_()})}catch(e){}}
function setupHQ(){
  const props = PropertiesService.getScriptProperties();
  const oldId = props.getProperty('DB_ID');
  let ss = null;
  let createdNewDatabase = false;

  // Pakai database lama jika masih bisa diakses.
  // Jika ID lama tidak valid / tidak memiliki akses, buat database baru
  // tanpa menghapus file spreadsheet lama.
  if (oldId) {
    try {
      ss = SpreadsheetApp.openById(oldId);
      Logger.log('Database lama berhasil diakses: ' + ss.getUrl());
    } catch (err) {
      Logger.log('DB_ID lama tidak dapat diakses. Membuat database baru. Detail: ' + err.message);
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create('DATABASE - YEARBOOOK HQ x NASYWA');
    props.setProperty('DB_ID', ss.getId());
    createdNewDatabase = true;
  }

  // Buat sheet yang belum ada. Tidak mengosongkan sheet yang sudah berisi data.
  Object.keys(APP.sheets).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      const headers = APP.sheets[name];
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#17181b')
        .setFontColor('#ffffff');
      sh.autoResizeColumns(1, headers.length);
    } else if (sh.getLastRow() === 0) {
      const headers = APP.sheets[name];
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#17181b')
        .setFontColor('#ffffff');
      sh.autoResizeColumns(1, headers.length);
    } else {
      const headers = APP.sheets[name];
      const current = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].filter(String);
      const missing = headers.filter(h => !current.includes(h));
      if (missing.length) sh.getRange(1, current.length + 1, 1, missing.length).setValues([missing]);
    }
  });

  // Hapus Sheet1 bawaan hanya jika masih kosong.
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  // Buat akun awal hanya jika sheet Users belum memiliki pengguna.
  if (rows_('Users').length === 0) {
    const salt = id_();
    append_('Users', {
      id: id_(),
      name: 'Administrator HQ',
      username: 'HQ',
      passwordHash: hash_('adminhq1234', salt),
      salt: salt,
      role: 'Administrator',
      classAccess: 'Semua',
      createdAt: now_(),
      active: true
    });
  }

  if (rows_('Classes').length === 0) {
    append_('Classes', {id:id_(), name:'XII', createdAt:now_()});
  }

  if (rows_('Majors').length === 0) {
    append_('Majors', {id:id_(), name:'Belum diatur', createdAt:now_()});
  }

  Logger.log('Database URL: ' + ss.getUrl());
  Logger.log('Database ID: ' + ss.getId());
  Logger.log(createdNewDatabase
    ? 'Database baru dibuat karena DB_ID sebelumnya tidak dapat diakses.'
    : 'Database yang sudah ada digunakan; data lama tidak dikosongkan.');

  return ss.getUrl();
}
function resetAdminPassword(){const u=rows_('Users').find(x=>x.username==='HQ');if(!u)throw new Error('Admin HQ tidak ditemukan.');const salt=id_(),s=sheet_('Users'),v=s.getDataRange().getValues(),h=v[0],i=v.findIndex((x,n)=>n>0&&x[h.indexOf('id')]===u.id);s.getRange(i+1,h.indexOf('salt')+1).setValue(salt);s.getRange(i+1,h.indexOf('passwordHash')+1).setValue(hash_('adminhq1234',salt));}
