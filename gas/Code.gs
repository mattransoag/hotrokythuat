/** MTTQ An Giang - backend V4.3 – Một Admin. Chạy setup() một lần trong Apps Script gắn với Sheet riêng. */
const SHEETS={TICKETS:'YeuCau',LOG:'LichSu',SETTINGS:'CauHinh',DASH:'TongQuan',REPORT:'BaoCaoHoTro'};
const HEADERS=['MaPhieu','MaXacThucHash','NgayGui','HoTen','DonVi','Email','DienThoai','NhomHoTro','MucDo','TieuDe','MoTa','TrangThai','KetQua','NgayCapNhat','DaThongBao','AnhMinhChung','NguoiPhuTrach','GhiChuNoiBo','HoanThanh','AnhKetQua','HinhThucHoTro','TienDoThucHien','TyLeHoanThanh','SoVanBanDienTu','TongVanBan','TyLeVBDT','NgayHoanThanh'];
const STATUS=['Chờ tiếp nhận','Đang xử lý','Hoàn thành','Đã tiếp nhận','Chờ đơn vị bổ sung'];
function setup(){
 if(!SpreadsheetApp.getActiveSpreadsheet())throw Error("Chỉ chạy trong Sheet");
 const ss=SpreadsheetApp.getActiveSpreadsheet();if(!ss)throw Error('Hãy mở Apps Script từ Google Sheets mới.');
 let sh=ss.getSheetByName(SHEETS.TICKETS)||ss.insertSheet(SHEETS.TICKETS);
 if(sh.getLastRow()===0){sh.appendRow(HEADERS);sh.setFrozenRows(1);sh.getRange('A:A').setNumberFormat('@');sh.getRange('B:B').setNumberFormat('@');}else{const existing=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];HEADERS.forEach((h,i)=>{if(!existing[i])sh.getRange(1,i+1).setValue(h)})}
 let log=ss.getSheetByName(SHEETS.LOG)||ss.insertSheet(SHEETS.LOG);if(!log.getLastRow())log.appendRow(['ThoiGian','MaPhieu','HanhDong','ChiTiet']);
 let cfg=ss.getSheetByName(SHEETS.SETTINGS)||ss.insertSheet(SHEETS.SETTINGS);if(!cfg.getLastRow())cfg.appendRow(['ThietLap','GiaTri']);
 const validation=SpreadsheetApp.newDataValidation().requireValueInList(STATUS,true).setAllowInvalid(false).build();sh.getRange('L2:L').setDataValidation(validation);
 sh.getRange('S2:S').insertCheckboxes();
 sh.getRange(1,1,1,HEADERS.length).setFontWeight('bold').setBackground('#b91c1c').setFontColor('#ffffff');
 sh.setFrozenRows(1);if(!sh.getFilter())sh.getRange(1,1,Math.max(2,sh.getLastRow()),HEADERS.length).createFilter();
 createDashboard_(ss);setupSupportReport_(ss);
 PropertiesService.getScriptProperties().setProperty('SHEET_ID',ss.getId());
 const props=PropertiesService.getScriptProperties();if(!props.getProperty('EVIDENCE_FOLDER_ID')){const folder=DriveApp.createFolder('MTTQ An Giang - Minh chung ho so');props.setProperty('EVIDENCE_FOLDER_ID',folder.getId())}
 ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='onTicketEdit').forEach(t=>ScriptApp.deleteTrigger(t));
 ScriptApp.newTrigger('onTicketEdit').forSpreadsheet(ss).onEdit().create();
 return 'Đã cập nhật YeuCau, BaoCaoHoTro, TongQuan; giữ nguyên hồ sơ cũ.';
}
/** Khôi phục hiển thị tất cả hồ sơ trên tab YeuCau, không xóa dữ liệu. */
function hienThiTatCaHoSo(){
 if(!SpreadsheetApp.getActiveSpreadsheet())throw Error("Chỉ chạy trong Sheet");
 const sh=db().getSheetByName(SHEETS.TICKETS);
 const filter=sh.getFilter();
 if(filter)filter.remove();
 if(sh.getMaxRows()>1)sh.showRows(2,sh.getMaxRows()-1);
 setupSupportReport_(db());
 return 'Đã hiển thị tất cả dòng trong YeuCau và làm mới BaoCaoHoTro. Không xóa dữ liệu.';
}
const SUPPORT_FORMS=['Trực tuyến','Trực tiếp'];
const PROGRESS=['Chờ tiếp nhận','Đang tiến hành','Hoàn thành'];
function reportRow_(r,i){return [i+1,r[0],safeCell(r[4]),safeCell(r[9]+(r[10]?' – '+r[10]:'')),r[20]||'',r[21]|| (r[11]==='Hoàn thành'?'Hoàn thành':r[11]==='Đang xử lý'?'Đang tiến hành':'Chờ tiếp nhận'),r[22]===''?'':r[22],r[23]===''?'':r[23],r[24]===''?'':r[24],r[25]===''?'':r[25],safeCell(r[12]||''),r[26]||'']}
function syncReportRow_(ss,r){
 const sheet=ss.getSheetByName(SHEETS.REPORT);
 const last=sheet&&sheet.getLastRow();
 const index=last>1?sheet.getRange(2,2,last-1,1).getDisplayValues().findIndex(x=>x[0]===r[0]):-1;
 if(index<0)return setupSupportReport_(ss);
 sheet.getRange(index+2,1,1,12).setValues([reportRow_(r,index)]);
}
function setupSupportReport_(ss){
 let sh=ss.getSheetByName(SHEETS.REPORT)||ss.insertSheet(SHEETS.REPORT);
 const heads=['STT','Mã phiếu','Đơn vị được hỗ trợ','Nội dung kỹ thuật hỗ trợ cụ thể','Hình thức','Tiến độ thực hiện','Tỷ lệ hoàn thành (%)','Số VBĐT','Tổng VB','Tỷ lệ VBĐT (%)','Kết quả xử lý','Ngày hoàn thành'];
 sh.getRange(1,1,1,heads.length).setValues([heads]).setBackground('#b91c1c').setFontColor('#ffffff').setFontWeight('bold');
 sh.setFrozenRows(1);sh.setColumnWidth(3,220);sh.setColumnWidth(4,360);sh.setColumnWidth(11,300);
 const source=ss.getSheetByName(SHEETS.TICKETS),last=source.getLastRow();
 const rows=last<2?[]:source.getRange(2,1,last-1,HEADERS.length).getValues().filter(r=>validTicketId_(r[0]));
 const out=rows.map((r,i)=>reportRow_(r,i));
 if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,heads.length).clearContent();
 if(out.length)sh.getRange(2,1,out.length,heads.length).setValues(out);
}
function db(){const id=PropertiesService.getScriptProperties().getProperty('SHEET_ID');if(!id)throw Error('Chưa chạy setup().');return SpreadsheetApp.openById(id)}
function digest(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('')}
function clean(v,n){return String(v==null?'':v).trim().slice(0,n).replace(/[<>]/g,'')}
function safeCell(v){return /^[=+\-@]/.test(v)?"'"+v:v}
function logTicket_(id,action,detail){db().getSheetByName(SHEETS.LOG).appendRow([new Date(),id,action,detail||''])}
function submitTicket(p){
 if(!p||typeof p!=='object')throw Error('Dữ liệu không hợp lệ');
 const name=clean(p.name,100),unit=clean(p.unit,150),email=clean(p.email,160).toLowerCase(),phone=clean(p.phone,20),category=clean(p.category,80),priority=clean(p.priority,20),subject=clean(p.subject,180),detail=clean(p.detail,5000);
 if(!name||!unit||!email||!category||!subject||!detail||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw Error('Vui lòng điền đầy đủ thông tin hợp lệ.');
 if(!['Phần mềm tác nghiệp','Chữ ký số','Chuyển đổi số','Khác'].includes(category))throw Error('Nhóm hỗ trợ không hợp lệ');
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 let id,code;try{
  const sh=db().getSheetByName(SHEETS.TICKETS);id='AG-'+Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','yyyyMMdd')+'-'+Utilities.getUuid().slice(0,8).toUpperCase();
  code=Utilities.getUuid().replace(/-/g,'').slice(0,12).toUpperCase();
  const attachment=saveEvidence_(p.image,id);
  try{sh.appendRow([id,digest(id+':'+code),new Date(),safeCell(name),safeCell(unit),email,safeCell(phone),category,priority==='Khẩn'?'Khẩn':'Bình thường',safeCell(subject),safeCell(detail),STATUS[0],'',new Date(),'',attachment.url,'','',false,'']);}catch(err){if(attachment.fileId)DriveApp.getFileById(attachment.fileId).setTrashed(true);throw err}
 }finally{lock.releaseLock()}
 logTicket_(id,'Tiếp nhận','Yêu cầu mới');refreshDashboard_(db());setupSupportReport_(db());
 let mailed=false;
 try{MailApp.sendEmail({to:email,subject:'[MTTQ An Giang] Đã tiếp nhận yêu cầu '+id,body:'Kính gửi '+name+',\n\nYêu cầu hỗ trợ của anh/chị đã được tiếp nhận.\nMã phiếu: '+id+'\nMã xác thực: '+code+'\n\nVui lòng giữ kín mã xác thực. Tra cứu tại https://mattransoag.github.io/hotrokythuat/\n\nỦy ban MTTQ Việt Nam tỉnh An Giang.'});mailed=true;}catch(e){logTicket_(id,'Lỗi gửi Gmail',String(e).slice(0,250))}
 return {ok:true,id:id,verificationCode:code,emailSent:mailed};
}
/** Ảnh chỉ lưu riêng tư trong Drive; không cấp quyền 'anyone with link'. */
function saveEvidence_(image,id){
 if(!image)return {url:'',fileId:''};
 if(typeof image!=='object'||typeof image.data!=='string')throw Error('Ảnh minh chứng không hợp lệ');
 const type=String(image.type||'');
 const ext={'image/jpeg':'jpg','image/png':'png','image/webp':'webp'}[type];
 if(!ext)throw Error('Chỉ nhận ảnh JPG, PNG hoặc WebP');
 if(image.data.length>4200000)throw Error('Ảnh vượt quá 3 MB');
 let bytes;try{bytes=Utilities.base64Decode(image.data)}catch(e){throw Error('Dữ liệu ảnh không hợp lệ')}
 if(bytes.length>3*1024*1024)throw Error('Ảnh vượt quá 3 MB');
 const folderId=PropertiesService.getScriptProperties().getProperty('EVIDENCE_FOLDER_ID');
 if(!folderId)throw Error('Chưa chạy setup() để tạo thư mục minh chứng');
 const blob=Utilities.newBlob(bytes,type,id+'.'+ext);
 const file=DriveApp.getFolderById(folderId).createFile(blob);
 return {url:file.getUrl(),fileId:file.getId()};
}
function lookupTicket(id,code){
 id=clean(id,50).toUpperCase();code=clean(code,80).toUpperCase();
 if(!id||!code)throw Error('Cần nhập mã phiếu và mã xác thực');
 const sh=db().getSheetByName(SHEETS.TICKETS),last=sh.getLastRow();if(last<2)throw Error('Không tìm thấy phiếu hoặc mã xác thực không đúng');
 const ids=sh.getRange(2,1,last-1,1).getDisplayValues();
 let index=ids.findIndex(r=>r[0]===id);if(index<0)throw Error('Không tìm thấy phiếu hoặc mã xác thực không đúng');
 const r=sh.getRange(index+2,1,1,HEADERS.length).getValues()[0];
 if(r[1]!==digest(id+':'+code))throw Error('Không tìm thấy phiếu hoặc mã xác thực không đúng');
 return {id:r[0],date:String(r[2]),name:r[3],unit:r[4],category:r[7],subject:r[9],detail:r[10],status:r[11],result:r[12]||'',updated:String(r[13])};
}
/** Tra cứu công khai bằng mã phiếu: chỉ trả trạng thái, không tiết lộ dữ liệu cá nhân. */
function lookupTicketById(id){
 id=clean(id,50).toUpperCase();
 if(!/^AG-[0-9]{8}-[A-F0-9]{8}$/.test(id))throw Error('Mã hồ sơ không hợp lệ');
 const sh=db().getSheetByName(SHEETS.TICKETS),last=sh.getLastRow();
 if(last<2)throw Error('Không tìm thấy mã hồ sơ');
 const ids=sh.getRange(2,1,last-1,1).getDisplayValues();
 const index=ids.findIndex(r=>r[0]===id);
 if(index<0)throw Error('Không tìm thấy mã hồ sơ');
 const r=sh.getRange(index+2,1,1,HEADERS.length).getValues()[0];
 return {id:r[0],status:r[11]||'Chờ tiếp nhận',updated:r[13]?Utilities.formatDate(new Date(r[13]),Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm'):''};
}
/** Bảng tổng quan riêng tư: chỉ ai được chia sẻ Sheet mới xem được. */
function createDashboard_(ss){
 let sh=ss.getSheetByName(SHEETS.DASH)||ss.insertSheet(SHEETS.DASH);
 sh.clear();
 sh.getRange('A1:D1').merge().setValue('ỦY BAN MTTQ VIỆT NAM TỈNH AN GIANG – DASHBOARD ADMIN').setBackground('#b91c1c').setFontColor('#ffffff').setFontWeight('bold').setFontSize(15);
 const stats=[['TỔNG HỒ SƠ',0],['CHỜ TIẾP NHẬN',0],['ĐANG XỬ LÝ',0],['HOÀN THÀNH',0]];
 sh.getRange(3,1,stats.length,2).setValues(stats);refreshDashboard_(ss);sh.getRange('A3:A6').setFontWeight('bold');sh.getRange('B3:B6').setFontSize(18).setFontWeight('bold');
 sh.getRange('A8:D8').merge().setValue('QUẢN LÝ: Mở tab YeuCau → lọc trạng thái → nhập kết quả cột M → tích ô HoanThanh cột S.').setWrap(true);
 sh.getRange('A9:D9').merge().setValue('Ảnh minh chứng và ảnh kết quả lưu trong Google Drive riêng; không chia sẻ Sheet hoặc thư mục công khai.').setWrap(true);
 sh.setColumnWidths(1,4,210);sh.setRowHeight(8,55);sh.setRowHeight(9,55);
}
/** Ghi số liệu trực tiếp, không phụ thuộc dấu phân cách công thức theo ngôn ngữ Sheets. */
function refreshDashboard_(ss){
 const tickets=ss.getSheetByName(SHEETS.TICKETS),dash=ss.getSheetByName(SHEETS.DASH);
 if(!tickets||!dash)return;
 const last=tickets.getLastRow(),counts=[0,0,0,0];
 if(last>=2){
  const rows=tickets.getRange(2,1,last-1,12).getDisplayValues();
  rows.forEach(r=>{if(!validTicketId_(r[0]))return;counts[0]++;if(r[11]==='Chờ tiếp nhận')counts[1]++;else if(STATUS.slice(3).includes(r[11])||r[11]==='Đang xử lý')counts[2]++;else if(r[11]==='Hoàn thành')counts[3]++});
 }
 dash.getRange(3,2,4,1).setValues(counts.map(x=>[x]));
}
// Chạy bằng tài khoản chủ dự án trong trình soạn thảo gắn với bảng tính.
function install43(){
 const active=SpreadsheetApp.getActiveSpreadsheet();
 if(!active||active.getId()!==props43_().getProperty('SHEET_ID'))
   throw Error('Hãy mở Apps Script từ bảng tính quản lý hồ sơ đã cấu hình.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{install43_()}finally{lock.releaseLock()}
 console.log('V4.3 đã sao lưu và cài lịch Gmail, sao lưu tự động.');
}
function confirmInstall43_(){
 const ui=SpreadsheetApp.getUi();
 if(ui.alert('Kích hoạt V4.3','Tạo bản sao, cập nhật trạng thái và cài lịch Gmail, sao lưu bằng tài khoản hiện tại?',ui.ButtonSet.YES_NO)===ui.Button.YES){install43();ui.alert('Đã kích hoạt V4.3.')}
}
function onOpen(){
 SpreadsheetApp.getUi().createMenu('MTTQ - Quản lý hồ sơ')
 .addItem('Mở Dashboard','openDashboard_')
 .addItem('Trả lời nhanh: Đã tiếp nhận','quickAcknowledge_')
 .addItem('Trả lời nhanh: Đang kiểm tra','quickChecking_')
 .addItem('Đánh dấu hoàn thành hồ sơ đang chọn','completeSelected_')
 .addSeparator().addItem('Kích hoạt V4.3','confirmInstall43_')
 .addToUi();
}
function openDashboard_(){SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(SHEETS.DASH))}
function selectedTicketRow_(){const sh=SpreadsheetApp.getActiveSheet(),row=sh.getActiveRange().getRow();if(sh.getName()!==SHEETS.TICKETS||row<2)throw Error('Hãy chọn một dòng hồ sơ trong tab YeuCau.');return {sh,row}}
function quickAcknowledge_(){setQuickResult_('Đã tiếp nhận yêu cầu. Đang kiểm tra và sẽ phản hồi khi có kết quả.')}
function quickChecking_(){setQuickResult_('Đang kiểm tra sự cố. Vui lòng chờ cập nhật tiếp theo.')}
function setQuickResult_(message){const o=selectedTicketRow_();o.sh.getRange(o.row,13).setValue(message);o.sh.getRange(o.row,12).setValue('Đang xử lý');notifyTicketRow_(o.sh,o.row)}
function completeSelected_(){const o=selectedTicketRow_();o.sh.getRange(o.row,19).setValue(true);notifyTicketRow_(o.sh,o.row)}
function onTicketEdit(e){
 if(!e||!e.range||e.range.getSheet().getName()!==SHEETS.TICKETS||e.range.getRow()<2)return;
 const col=e.range.getColumn();if(![12,13,19,21,22,23,24,25].includes(col))return;
 const sh=e.range.getSheet(),row=e.range.getRow();
 if([21,22,23,24,25].includes(col)){setupSupportReport_(db());return}
 if(col===19&&e.range.getValue()!==true)return;
 if(col===13)return; // ghi kết quả trước, chỉ gửi khi thay đổi trạng thái hoặc hoàn thành
 if(sh.getRange(row,12).getValue()==='Hoàn thành'){sh.getRange(row,22).setValue('Hoàn thành');sh.getRange(row,23).setValue(100);if(!sh.getRange(row,27).getValue())sh.getRange(row,27).setValue(new Date())}else if(col===12){sh.getRange(row,22).setValue(sh.getRange(row,12).getValue()==='Đang xử lý'?'Đang tiến hành':'Chờ tiếp nhận')}
 setupSupportReport_(db());
 notifyTicketRow_(sh,row);
}
function notifyTicketRow_(sh,row){
 const r=sh.getRange(row,1,1,HEADERS.length).getValues()[0];
 if(r[18]===true){if(!String(r[12]||'').trim()){sh.getRange(row,19).setValue(false);throw Error('Vui lòng nhập Kết quả xử lý (cột M) trước khi hoàn thành.')}sh.getRange(row,12).setValue('Hoàn thành')}
 if(!STATUS.includes(sh.getRange(row,12).getValue()))return;
 const status=sh.getRange(row,12).getValue(),result=String(sh.getRange(row,13).getValue()||'');
 sh.getRange(row,14).setValue(new Date());setupSupportReport_(db());logTicket_(r[0],'Cập nhật trạng thái',status);refreshDashboard_(db());
 return sendUpdateMail_(sh,row,r,status,result);
}
function sendUpdateMail_(sh,row,r,status,result){
 try{MailApp.sendEmail({to:r[5],subject:'[MTTQ An Giang] Cập nhật phiếu '+r[0],body:'Mã phiếu: '+r[0]+'\nTrạng thái: '+status+'\nKết quả: '+(result||'Chưa có')+'\n\nVui lòng tra cứu bằng mã phiếu và mã xác thực đã nhận.'});sh.getRange(row,15).setValue(new Date());return {mailSent:true}}catch(err){logTicket_(r[0],'Lỗi gửi Gmail',String(err).slice(0,250));return {mailSent:false,mailError:String(err).slice(0,250)}}
}

/** Tài khoản quản trị chính: cấu hình ADMIN_PASSWORD trong Script Properties, tuyệt đối không lưu vào GitHub. */
function adminLogin(username,password){
 username=String(username).trim();
 const account=account43_(username);
 const configured=PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
 if(!configured)throw Error('Admin chưa được cấu hình. Vào Project Settings → Script properties.');
 const attempts=CacheService.getScriptCache(),key='admin_failed_count',failed=Number(attempts.get(key)||0);
 if(failed>=10)throw Error('Đăng nhập tạm khóa 15 phút. Vui lòng thử lại sau.');
 if(!account||typeof password!=='string'||!password||(username==='admin'?password!==configured:digest(account.salt+password)!==account.hash)){attempts.put(key,String(failed+1),900);throw Error('Sai tên đăng nhập hoặc mật khẩu')}
 attempts.remove(key);
 const token=Utilities.getUuid()+Utilities.getUuid();
 attempts.put('admin_session_'+token,JSON.stringify([username,account.role,account.salt]),1200);
 return {token,expiresMinutes:20,username,role:account.role};
}
function requireAdmin_(token,owner){
 const session=typeof token==='string'&&/^[-a-f0-9]{72}$/.test(token)&&CacheService.getScriptCache().get('admin_session_'+token);
 if(!session||session==='1')throw Error('Phiên đã hết hạn. Hãy đăng nhập lại.');
 const [name,role,salt]=JSON.parse(session),account=account43_(name);
 if(!account||account.salt!==salt||account.role!==role)throw Error('Phiên đã hết hạn');
 if(owner&&role!=='admin')throw Error('Chỉ quản trị viên được phép thực hiện');
 return {name,role};
}
function adminLogout(token){if(typeof token==='string')CacheService.getScriptCache().remove('admin_session_'+token);return true}
function validTicketId_(id){return /^AG-\d{8}-[A-F0-9]{8}$/.test(String(id||'').trim())}
function adminListTickets(token){
 requireAdmin_(token);const ratings=ratings43_(),rows=rows43_().reverse();
 const items=rows.map(r=>{
 const extra=meta43_(r,ratings);
 return {id:r[0],...extra,date:extra.day,name:r[3],unit:r[4],email:r[5],category:r[7],subject:r[9],detail:r[10],status:r[11],result:r[12]||'',image:r[15]||'',imageResult:r[19]||'',supportForm:r[20]||'',progress:r[21]||'',completion:r[22]===''?'':r[22],digitalCount:r[23]===''?'':r[23],documentCount:r[24]===''?'':r[24],digitalRate:r[25]===''?'':r[25]}
 });
 return {items,templates:templates43_(),hours:hours43_(),background:props43_().getProperty('WORKER43')==='1',backup:props43_().getProperty('BACKUP43')||''};
}
function adminGetEvidence(token,ticketId){
 requireAdmin_(token);
 ticketId=clean(ticketId,50).toUpperCase();
 if(!validTicketId_(ticketId))throw Error('Mã hồ sơ không hợp lệ');
 const sh=db().getSheetByName(SHEETS.TICKETS),last=sh.getLastRow();
 if(last<2)throw Error('Không tìm thấy hồ sơ');
 const ids=sh.getRange(2,1,last-1,1).getDisplayValues();
 const i=ids.findIndex(r=>r[0]===ticketId);
 if(i<0)throw Error('Không tìm thấy hồ sơ');
 const url=String(sh.getRange(i+2,16).getValue()||'');
 const match=url.match(/\/file\/d\/([a-zA-Z0-9_-]+)/)||url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
 if(!match)throw Error('Hồ sơ không có ảnh minh chứng hợp lệ');
 const file=DriveApp.getFileById(match[1]);
 const folderId=PropertiesService.getScriptProperties().getProperty('EVIDENCE_FOLDER_ID');
 if(!folderId)throw Error('Chưa cấu hình thư mục ảnh');
 const parents=file.getParents();let belongs=false;
 while(parents.hasNext())if(parents.next().getId()===folderId)belongs=true;
 if(!belongs||file.isTrashed())throw Error('Ảnh không thuộc thư mục minh chứng được quản lý');
 const type=file.getMimeType();
 if(!['image/jpeg','image/png','image/webp'].includes(type))throw Error('Định dạng ảnh không được hỗ trợ');
 if(file.getSize()>3*1024*1024)throw Error('Ảnh vượt giới hạn hiển thị 3 MB');
 return {mime:type,base64:Utilities.base64Encode(file.getBlob().getBytes()),name:file.getName()};
}
function adminUpdateTicket(token,id,status,result,report){
 if(String(result||"").length>5000)throw Error("Kết quả tối đa 5000 ký tự");
 const actor=requireAdmin_(token);id=clean(id,50);result=clean(result,5000);
 if(status!=='Hoàn thành'&&report&&(report.progress==='Hoàn thành'||Number(report.completion)===100))throw Error('Chọn trạng thái Hoàn thành hoặc giảm tiến độ');
 if(!STATUS.includes(status))throw Error('Trạng thái không hợp lệ');
 if(status==='Hoàn thành'&&!result)throw Error('Cần nhập kết quả trước khi hoàn thành');
 const sh=db().getSheetByName(SHEETS.TICKETS),last=sh.getLastRow();
 if(last<2)throw Error('Không tìm thấy hồ sơ');
 const ids=sh.getRange(2,1,last-1,1).getDisplayValues(),i=ids.findIndex(r=>r[0]===id);
 if(i<0||!validTicketId_(id))throw Error('Không tìm thấy hồ sơ');
 const row=i+2;
 report=report&&typeof report==='object'?report:{};
 const supportForm=clean(report.supportForm,30),progress=clean(report.progress,30);
 if(supportForm&&!SUPPORT_FORMS.includes(supportForm))throw Error('Hình thức hỗ trợ không hợp lệ');
 if(progress&&!PROGRESS.includes(progress))throw Error('Tiến độ không hợp lệ');
 const completion=report.completion===''||report.completion==null?'':Number(report.completion);
 const digitalCount=report.digitalCount===''||report.digitalCount==null?'':Number(report.digitalCount);
 const documentCount=report.documentCount===''||report.documentCount==null?'':Number(report.documentCount);
 if(completion!==''&&(!Number.isFinite(completion)||completion<0||completion>100))throw Error('Tỷ lệ hoàn thành phải từ 0 đến 100');
 if([digitalCount,documentCount].some(n=>n!==''&&(!Number.isInteger(n)||n<0)))throw Error('Số lượng văn bản phải là số nguyên không âm');
 if(digitalCount!==''&&documentCount!==''&&digitalCount>documentCount)throw Error('Số VBĐT không thể lớn hơn tổng văn bản');
 const effectiveProgress=status==='Hoàn thành'?'Hoàn thành':progress|| (status==='Đang xử lý'?'Đang tiến hành':'Chờ tiếp nhận');
 const effectiveCompletion=status==='Hoàn thành'?100:completion;
 const rate=digitalCount!==''&&documentCount!==''&&documentCount>0?Math.round(digitalCount/documentCount*10000)/100:'';
 const lock=LockService.getScriptLock();
 if(!lock.tryLock(10000))throw Error('Hệ thống đang bận. Vui lòng thử lại.');
 try{
 const range=sh.getRange(row,1,1,HEADERS.length);
 const before=range.getValues()[0];
 if(before[0]!==id)throw Error('Vị trí hồ sơ đã thay đổi. Hãy làm mới.');
 const prior=before.slice(20,27);
 const next=[supportForm,effectiveProgress,effectiveCompletion,digitalCount,documentCount,rate,status==='Hoàn thành'?prior[6]||new Date():''];
 const done=status==='Hoàn thành';
 const matches=r=>r[0]===id&&r[11]===status&&String(r[12])===result&&
   (r[18]===true)===done&&next.every((v,j)=>v instanceof Date?r[20+j] instanceof Date:String(v)===String(r[20+j]));
 const reply={ok:true,status,result,supportForm,progress:effectiveProgress,completion:effectiveCompletion};
 if(matches(before))return {...reply,unchanged:true,...meta43_(before,{})};
 if(report.version!==version43_(before))throw Error('Hồ sơ đã thay đổi. Hãy làm mới để đối chiếu bản nháp.');
 if(report.expectedStatus!=null&&(before[11]!==report.expectedStatus||String(before[12])!==report.expectedResult))
   throw Error('Hồ sơ đã được cập nhật ở cửa sổ khác. Hãy làm mới trước khi lưu.');
 sh.getRange(row,21,1,7).setValues([next]);
 sh.getRange(row,19).setValue(done);
 sh.getRange(row,13).setNumberFormat("@");
 sh.getRange(row,12,1,3).setValues([[status,safeCell(result),new Date()]]);
 SpreadsheetApp.flush();
 const saved=range.getValues()[0];
 if(!matches(saved))throw Error('Chưa xác nhận đủ dữ liệu. Hãy làm mới để kiểm tra.');
 const warnings=[];
 function attempt(label,fn){
   try{return fn()}catch(e){console.error(label,String(e));warnings.push(label)}
 }
 const ss=sh.getParent();
 attempt('báo cáo',()=>syncReportRow_(ss,saved));
 attempt('thống kê',()=>refreshDashboard_(ss));
 attempt('lịch sử',()=>logTicket_(id,actor.name+' · '+status,safeCell(result)));
 const queued=props43_().getProperty('WORKER43')==='1'&&attempt('hàng đợi',()=>queue43_(ss,id,saved));
 const mail=!queued&&attempt('thông báo',()=>sendUpdateMail_(sh,row,saved,status,result));
 return {...reply,...meta43_(saved,{}),warnings,queued:!!queued,mailSent:!!(mail&&mail.mailSent)};
 }finally{lock.releaseLock()}
}

/** Đếm phiên truy cập công khai, không lưu IP, email hoặc dữ liệu cá nhân. */
function getPublicVisitStats(visitorId){
 const props=PropertiesService.getScriptProperties();
 const tz=Session.getScriptTimeZone()||'Asia/Ho_Chi_Minh';
 const day=Utilities.formatDate(new Date(),tz,'yyyyMMdd');
 const dailyKey='VISITS_DAY_'+day;
 const totalKey='VISITS_TOTAL';
 const key=String(visitorId||'').trim();
 const valid=/^[a-zA-Z0-9_-]{16,80}$/.test(key);
 const cache=CacheService.getScriptCache();
 const lock=LockService.getScriptLock();
 lock.waitLock(10000);
 try{
  const cacheKey=valid?'visitor_'+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,key)).slice(0,45):'';
  if(!valid||!cache.get(cacheKey)){
   props.setProperty(dailyKey,String(Number(props.getProperty(dailyKey)||0)+1));
   props.setProperty(totalKey,String(Number(props.getProperty(totalKey)||0)+1));
   if(valid)cache.put(cacheKey,'1',21600);
  }
  return {today:Number(props.getProperty(dailyKey)||0),total:Number(props.getProperty(totalKey)||0)};
 }finally{lock.releaseLock()}
}
function doGet(e){const t=HtmlService.createTemplateFromFile('App');t.visitorId=e&&e.parameter?String(e.parameter.visitor||'').replace(/[^a-zA-Z0-9_-]/g,'').slice(0,80):'';t.entryView=e&&e.parameter&&['send','lookup','sim','admin'].includes(e.parameter.view)?e.parameter.view:'send';return t.evaluate().setTitle('Hỗ trợ kỹ thuật MTTQ An Giang').addMetaTag('viewport','width=device-width,initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)}

const TZ43='Asia/Ho_Chi_Minh';
function props43_(){return PropertiesService.getScriptProperties()}
function account43_(name){
 if(name==='admin')return {role:'admin',salt:'owner'};
 if(!/^[a-zA-Z0-9._-]{3,40}$/.test(name))return null;
 return JSON.parse(props43_().getProperty('USER43_'+name)||'null');
}
function staff43(token,name,password,remove){
 requireAdmin_(token,true);
 if(!/^[a-zA-Z0-9._-]{3,40}$/.test(name)||name.toLowerCase()==='admin')throw Error('Tên tài khoản không hợp lệ');
 const key='USER43_'+name,p=props43_();
 if(remove)p.deleteProperty(key);
 else{
  if(typeof password!=='string'||password.length<12||password.length>128)throw Error('Mật khẩu cần 12–128 ký tự');
  const salt=Utilities.getUuid();
  p.setProperty(key,JSON.stringify({salt,hash:digest(salt+password),role:'staff'}));
 }
 return 'Đã cập nhật tài khoản '+name;
}
function templates43_(){
 return JSON.parse(props43_().getProperty('REPLIES43')||'null')||['Đã tiếp nhận yêu cầu và đang kiểm tra.','Đề nghị đơn vị bổ sung ảnh chụp màn hình lỗi.','Đã hỗ trợ xử lý. Đề nghị đơn vị kiểm tra lại.'];
}
function hours43_(){return Number(props43_().getProperty('HOURS43'))||0}
function settings43(token,lines,hours){
 requireAdmin_(token,true);
 if(!Array.isArray(lines)||lines.length>20||lines.some(x=>typeof x!=='string'||x.length>300)||Utilities.newBlob(JSON.stringify(lines)).getBytes().length>8000||!Number.isInteger(hours)||hours<0||hours>8760)throw Error('Kiểm tra mẫu trả lời hoặc số giờ');
 props43_().setProperties({REPLIES43:JSON.stringify(lines),HOURS43:String(hours)});
 return 'Đã lưu cấu hình';
}
function rows43_(){
 const sh=db().getSheetByName(SHEETS.TICKETS),n=sh.getLastRow()-1;
 return n>0?sh.getRange(2,1,n,HEADERS.length).getValues().filter(r=>validTicketId_(r[0])):[];
}
function version43_(r){return digest(JSON.stringify([r[0],...r.slice(11,14),r[18],...r.slice(20,27)]))}
function meta43_(r,ratings){
 return {version:version43_(r),day:r[2] instanceof Date?Utilities.formatDate(r[2],TZ43,'yyyy-MM-dd'):'',created:r[2] instanceof Date?+r[2]:0,closed:r[26] instanceof Date?+r[26]:0,priority:r[8],rating:ratings[r[0]]||0};
}
function history43(token,id){
 requireAdmin_(token);
 const sh=db().getSheetByName(SHEETS.LOG);
 return sh.getDataRange().getDisplayValues().filter(r=>r[1]===id).reverse().map(r=>[r[0],r[2],r[3]].join(' · ')).join('\n')||'Chưa có lịch sử';
}
function table43_(ss,name,headers){
 let sh=ss.getSheetByName(name);
 if(!sh){sh=ss.insertSheet(name);sh.appendRow(headers)}
 return sh;
}
function ratings43_(){
 const sh=db().getSheetByName('DanhGia43');
 return sh?Object.fromEntries(sh.getDataRange().getValues().slice(1).map(r=>[r[1],Number(r[2])])):{};
}
function rate43(id,code,score){
 if(!Number.isInteger(score)||score<1||score>5)throw Error('Chọn 1–5 sao');
 const ticket=lookupTicket(id,code);
 if(ticket.status!=='Hoàn thành')throw Error('Chỉ đánh giá hồ sơ hoàn thành');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  if(ratings43_()[ticket.id])throw Error('Hồ sơ đã được đánh giá');
  table43_(db(),'DanhGia43',['Ngày','Mã','Sao']).appendRow([new Date(),ticket.id,score]);
  SpreadsheetApp.flush();return 'Cảm ơn đơn vị đã đánh giá!';
 }finally{lock.releaseLock()}
}
function queue43_(ss,id,r){
 table43_(ss,'ThuCho43',['Mã','Phiên bản','Trạng thái','Lần thử']).appendRow([id,version43_(r),'Chờ',0]);
 SpreadsheetApp.flush();return true;
}
function mailWorker43_(){
 const guard=LockService.getUserLock();if(!guard.tryLock(100))return;
 try{
  const ss=db(),q=ss.getSheetByName('ThuCho43');if(!q)return;
  const tasks=q.getDataRange().getValues(),sh=ss.getSheetByName(SHEETS.TICKETS);
  let ids,count=0;
  for(let i=1;i<tasks.length&&count<10;i++){
   const [id,v,state,n]=tasks[i];if(state!=='Chờ')continue;
   if(!ids)ids=sh.getRange(1,1,sh.getLastRow(),1).getDisplayValues().map(x=>x[0]);
   const row=ids.indexOf(id)+1,cell=q.getRange(i+1,3);
   const r=row&&sh.getRange(row,1,1,HEADERS.length).getValues()[0];
   if(!r||version43_(r)!==v){cell.setValue('Đã thay đổi');continue}
   count++;cell.setValue('Đang gửi');SpreadsheetApp.flush();
   const res=sendUpdateMail_(sh,row,r,r[11],r[12]);
   q.getRange(i+1,3,1,2).setValues([[res.mailSent?'Đã gửi':n>=2?'Lỗi':'Chờ',n+1]]);
  }
 }finally{SpreadsheetApp.flush();guard.releaseLock()}
}
function backup43_(){
 const ss=db(),stamp=Utilities.formatDate(new Date(),TZ43,'yyyy-MM-dd HHmmss');
 const copy=ss.copy('Sao lưu hồ sơ '+stamp);
 props43_().setProperty('BACKUP43',stamp);return copy.getUrl();
}
function backup43(token){requireAdmin_(token,true);return backup43_()}
function install43_(){
 const sh=db().getSheetByName(SHEETS.TICKETS);
 backup43_();
 sh.getRange('L2:L').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS,true).setAllowInvalid(false).build());
 const handlers=ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction());
 if(!handlers.includes('mailWorker43_'))ScriptApp.newTrigger('mailWorker43_').timeBased().everyMinutes(1).create();
 if(!handlers.includes('backup43_'))ScriptApp.newTrigger('backup43_').timeBased().atHour(2).everyDays(1).inTimezone(TZ43).create();
 props43_().setProperty('WORKER43','1');
}
function export43(token,format,from,to){
 requireAdmin_(token,true);
 const mime={xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',pdf:'application/pdf'};
 if(!['xlsx','docx','pdf'].includes(format))throw Error('Sai định dạng');
 if([from,to].some(x=>typeof x!=='string'||(x&&!/^\d{4}-\d{2}-\d{2}$/.test(x)))||(from&&to&&from>to))throw Error('Khoảng ngày không hợp lệ');
 const ratings=ratings43_();
 const rows=rows43_().filter(r=>{
  const day=r[2] instanceof Date?Utilities.formatDate(r[2],TZ43,'yyyy-MM-dd'):'';
  return (!from||day>=from)&&(!to||day&&day<=to);
 });
 if(!rows.length)throw Error('Kỳ báo cáo chưa có hồ sơ');
 const title='BÁO CÁO HỖ TRỢ KỸ THUẬT • MTTQ TỈNH AN GIANG';
 const done=rows.filter(r=>r[11]==='Hoàn thành').length;
 const sum=(from||'Đầu kỳ')+' – '+(to||'Hiện tại')+' | '+rows.length+' hồ sơ · '+new Set(rows.map(r=>r[4])).size+' đơn vị · Hoàn thành '+done+' ('+(100*done/rows.length).toFixed(1)+'%)';
 const date=v=>v instanceof Date?Utilities.formatDate(v,TZ43,'dd/MM/yyyy'):'';
 const table=[['Mã','Ngày gửi','Đơn vị','Nội dung','Nhóm','Hình thức','Trạng thái','Tiến độ','Hoàn thành (%)','VBĐT','Tổng VB','VBĐT (%)','Kết quả','Ngày xong','Sao'],...rows.map(r=>[r[0],date(r[2]),r[4],r[9],r[7],r[20],r[11],r[21],r[22],r[23],r[24],r[25],r[12],date(r[26]),ratings[r[0]]||''])];
 let id;
 try{
  if(format==='xlsx'){
   const ss=SpreadsheetApp.create('Bao cao ho tro');id=ss.getId();
   const s=ss.getSheets()[0];
   if(s.getMaxRows()<table.length+2)s.insertRowsAfter(s.getMaxRows(),table.length+2-s.getMaxRows());
   s.getRange('A1:O1').merge().setValue(title);s.getRange('A2:O2').merge().setValue(safeCell(sum));
   s.getRange(3,1,table.length,15).setValues(table.map(row=>row.map(safeCell))).setWrap(true);
   s.getRange('A3:O3').setBackground('#164478').setFontColor('white').setFontWeight('bold');
   s.setFrozenRows(3);s.setColumnWidths(1,15,125);s.setColumnWidth(13,310);SpreadsheetApp.flush();
  }else{
   const doc=DocumentApp.create('Bao cao ho tro');id=doc.getId();
   const body=doc.getBody();body.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.HEADING1);
   body.appendParagraph(sum);
   for(const status of STATUS)body.appendParagraph(status+' — '+rows.filter(r=>r[11]===status).length);
   table.slice(1).forEach((r,i)=>{
    body.appendParagraph((i+1)+'. '+r[2]+' · '+r[0]).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph(r[1]+' · '+r[3]+' · '+r[4]+'\n'+[r[5],r[6],r[7],r[13]].filter(Boolean).join(' · ')+'\nKết quả xử lý: '+(r[12]||'Chưa ghi nhận')+(r[11]!==''?'\nTỷ lệ VBĐT: '+r[11]+'%':''));
   });doc.saveAndClose();
  }
  const file=UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/'+id+'/export?mimeType='+encodeURIComponent(mime[format]),{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()}});
  return {mime:mime[format],data:Utilities.base64Encode(file.getContent())};
 }finally{if(id)DriveApp.getFileById(id).setTrashed(true)}
}
function latest43(token){
 requireAdmin_(token);
 const sh=db().getSheetByName(SHEETS.TICKETS),n=sh.getLastRow()-1;
 return n>0?sh.getRange(2,1,n,1).getDisplayValues().reverse().find(r=>validTicketId_(r[0]))?.[0]||'':'';
}
function activate43(token){
 requireAdmin_(token,true);
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{install43_();return 'Đã sao lưu, cập nhật trạng thái và cài lịch gửi thư, sao lưu.'}
 finally{lock.releaseLock()}
}
function normalizeSimPhone_(v){let s=String(v||'').replace(/\D/g,'');if(s.indexOf('84')===0&&s.length===11)s='0'+s.slice(2);return s}
function parseSimDate_(s){const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s||''));if(!m)return null;const d=new Date(+m[1],+m[2]-1,+m[3]);return d.getFullYear()===+m[1]&&d.getMonth()===+m[2]-1&&d.getDate()===+m[3]?d:null}
function submitSimRegistration(p){
 p=p||{};
 const fullName=clean(p.fullName,120),birthDate=clean(p.birthDate,20),idNumber=String(p.idNumber||'').replace(/\D/g,''),issueDate=clean(p.issueDate,20),email=clean(p.email,160).toLowerCase(),organization=clean(p.organization,250),position=clean(p.position,150),phone=normalizeSimPhone_(p.phone),carrier=clean(p.carrier,30);
 if(!fullName||!birthDate||!issueDate||!email||!organization||!position||!carrier)throw Error('Vui lòng nhập đầy đủ thông tin đăng ký SIM ký số.');
 if(!/^\d{12}$/.test(idNumber))throw Error('Số định danh phải gồm đúng 12 chữ số.');
 if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw Error('Email công vụ chưa đúng định dạng.');
 if(!/^0\d{9}$/.test(phone))throw Error('Số điện thoại di động phải gồm 10 chữ số và bắt đầu bằng 0.');
 if(['Viettel','Vinaphone','Mobifone','Khác'].indexOf(carrier)<0)throw Error('Vui lòng chọn nhà mạng.');
 const bd=parseSimDate_(birthDate),idd=parseSimDate_(issueDate);
 if(!bd||!idd||bd>=idd||idd>new Date())throw Error('Ngày sinh hoặc ngày cấp số định danh chưa hợp lệ.');
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const ss=db(),headers=['ThoiGianDangKy','HoTen','NgaySinh','SoDinhDanh','NgayCap','EmailCongVu','CoQuanToChuc','ChucVu','SoDienThoai','NhaMang'];
  let sh=ss.getSheetByName('DangKySimSo');
  if(!sh)sh=ss.insertSheet('DangKySimSo');
  if(sh.getLastRow()===0){sh.appendRow(headers);sh.setFrozenRows(1);['C','D','E','I'].forEach(c=>sh.getRange(c+':'+c).setNumberFormat('@'));sh.getRange(1,1,1,headers.length).setFontWeight('bold');}
  const rows=sh.getLastRow()>1?sh.getRange(2,4,sh.getLastRow()-1,6).getDisplayValues():[];
  for(let i=0;i<rows.length;i++){
   if(String(rows[i][0]||'').replace(/\D/g,'')===idNumber)throw Error('Số định danh này đã được đăng ký SIM ký số. Vui lòng không đăng ký lại.');
   if(normalizeSimPhone_(rows[i][5])===phone)throw Error('Số điện thoại này đã được đăng ký SIM ký số. Vui lòng không đăng ký lại.');
  }
  sh.appendRow([new Date(),safeCell(fullName),birthDate,idNumber,issueDate,safeCell(email),safeCell(organization),safeCell(position),phone,carrier]);
  SpreadsheetApp.flush();
  return {ok:true,message:'Đăng ký SIM ký số thành công. Thông tin đã được ghi nhận.'};
 }finally{lock.releaseLock()}
}
