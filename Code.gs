// 3 trang tính tách biệt rõ ràng:
// 1. DonHang: Bảng danh sách đơn gọn (phục vụ Module 1 Tạo QR & Module 3 Báo cáo)
// 2. KhachHang: Bảng danh sách khách theo SĐT (phục vụ Module 2 Tìm kiếm bản đồ, Module 4 Thêm mới khách & cảnh báo lệch GPS)
// 3. Shipper: Tài khoản đăng nhập & phân quyền Quản lý (x)
const ORDER_HEAD=['Mã vận đơn','Tiền phải thu','Hình thức thu','Shipper','Giờ giao','SĐT nhận','Bản đồ GPS'];
const CUST_HEAD=['SĐT','Tên khách','Địa chỉ','Ghi chú vị trí','Vĩ độ','Kinh độ','Sai số (m)','Bản đồ','Cập nhật lúc','Người cập nhật'];
const SHIPPER_HEAD=['Tên','PIN','Quản lý (x)'];
const METHODS=['QR','Tiền mặt','Chuyển khoản'];
const TZ='Asia/Ho_Chi_Minh';
const DEFAULT_MODEL='gemini-3.5-flash-lite';
const KEEP_OLD_TAG='[Giữ vị trí cũ]';
const prop=k=>PropertiesService.getScriptProperties().getProperty(k);
const now=()=>Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm:ss');

// Chạy hàm này 1 lần để tạo 3 trang tính (DonHang, KhachHang, Shipper).
// Nếu trang DonHang đang dùng cấu trúc cũ (cột B là 'SĐT nhận'), hàm tự sao lưu sang DonHang_Backup
// và chuyển đổi toàn bộ dữ liệu cũ sang DonHang (7 cột) + KhachHang (10 cột) mà không mất dữ liệu.
function setup(){
  const ss=SpreadsheetApp.getActive();

  // 1. Trang Shipper
  const shSp=ss.getSheetByName('Shipper')||ss.insertSheet('Shipper');
  shSp.getRange('A:C').setNumberFormat('@');
  shSp.getRange(1,1,1,SHIPPER_HEAD.length).setValues([SHIPPER_HEAD]).setFontWeight('bold');
  shSp.setFrozenRows(1);

  // 2. Trang KhachHang
  const shCust=ss.getSheetByName('KhachHang')||ss.insertSheet('KhachHang');
  formatCustomerSheet(shCust);

  // 3. Kiểm tra xem DonHang hiện tại có phải cấu trúc cũ (cột B = 'SĐT nhận') hay không
  let shOrder=ss.getSheetByName('DonHang');
  if(shOrder&&shOrder.getLastRow()>=1){
    const h2=String(shOrder.getRange(1,2).getDisplayValue()||'').trim();
    if(h2==='SĐT nhận'){
      migrateLegacyDonHang(ss,shOrder,shCust);
      return;
    }
  }
  shOrder=shOrder||ss.insertSheet('DonHang');
  formatOrderSheet(shOrder);
}

function formatOrderSheet(s){
  s.getRange('A:A').setNumberFormat('@');
  s.getRange('B:B').setNumberFormat('#,##0');
  s.getRange('C:G').setNumberFormat('@');
  s.getRange(1,1,1,ORDER_HEAD.length).setValues([ORDER_HEAD]).setFontWeight('bold');
  s.setFrozenRows(1);
}

function formatCustomerSheet(s){
  s.getRange('A:D').setNumberFormat('@');
  s.getRange('H:J').setNumberFormat('@');
  s.getRange(1,1,1,CUST_HEAD.length).setValues([CUST_HEAD]).setFontWeight('bold');
  s.setFrozenRows(1);
}

// Chuyển đổi an toàn dữ liệu cũ từ DonHang (12–15 cột) -> DonHang (7 cột) + KhachHang (10 cột), giữ nguyên bản sao DonHang_Backup
function migrateLegacyDonHang(ss,oldOrderSheet,custSheet){
  const lastRow=oldOrderSheet.getLastRow();
  const lastCol=Math.max(oldOrderSheet.getLastColumn(),12);
  const oldRows=lastRow>1?oldOrderSheet.getRange(2,1,lastRow-1,Math.min(lastCol,15)).getValues():[];

  // Đổi tên sheet cũ thành bản sao lưu an toàn (tránh ghi đè nếu đã có backup)
  let bakName='DonHang_Backup';
  if(ss.getSheetByName(bakName)) bakName='DonHang_Backup_'+Utilities.formatDate(new Date(),TZ,'yyyyMMdd_HHmmss');
  oldOrderSheet.setName(bakName);

  // Tạo trang DonHang mới gọn 7 cột
  const newOrderSheet=ss.insertSheet('DonHang',0);
  formatOrderSheet(newOrderSheet);

  const newOrders=[];
  const custByPhone={};

  // Nạp trước khách đã có sẵn trong KhachHang (nếu có)
  if(custSheet.getLastRow()>1){
    const existing=custSheet.getRange(2,1,custSheet.getLastRow()-1,CUST_HEAD.length).getValues();
    for(let i=0;i<existing.length;i++){
      const r=existing[i];
      const p=normalizePhone(r[0]);
      if(!p) continue;
      custByPhone[p]={
        phone:p,name:String(r[1]||'').trim(),address:String(r[2]||'').trim(),note:String(r[3]||'').trim(),
        lat:Number(r[4]),lng:Number(r[5]),acc:r[6],map:String(r[7]||'').trim(),
        updatedAt:fmtDateCell(r[8]),updatedBy:String(r[9]||'').trim()
      };
    }
  }

  for(let i=0;i<oldRows.length;i++){
    const r=oldRows[i];
    const code=String(r[0]||'').trim();
    if(!code) continue;
    const phone=normalizePhone(r[1]);
    const amt=parseAmount(r[2]);
    const shipper=String(r[3]||'').trim();
    const status=String(r[4]||'').trim();
    const method=String(r[5]||'').trim();
    const ts=fmtDateCell(r[7]||r[6]);
    const lat=Number(r[8]), lng=Number(r[9]);
    const acc=r[10]!==''&&r[10]!==null&&r[10]!==undefined?Number(r[10]):'';
    const map=String(r[11]||'').trim()||(validCoord(lat,lng)?'https://maps.google.com/?q='+lat+','+lng:'');
    const rawNote=String(r[12]||'').trim();
    const isKeptOld=rawNote.startsWith(KEEP_OLD_TAG);
    const cleanNote=isKeptOld?rawNote.slice(KEEP_OLD_TAG.length).trim():rawNote;
    const custName=String(r[13]||'').trim();
    const custAddr=String(r[14]||'').trim();

    if(status==='Thành công'){
      newOrders.push([code,Number.isFinite(amt)?amt:0,method,shipper,ts,phone,map]);
    }
    if(phone&&validCoord(lat,lng)&&!isKeptOld){
      const prev=custByPhone[phone];
      if(!prev||ts>=prev.updatedAt){
        custByPhone[phone]={
          phone,
          name:custName||(prev&&prev.name)||'',
          address:custAddr||(prev&&prev.address)||'',
          note:cleanNote||(prev&&prev.note)||'',
          lat,lng,acc,map,updatedAt:ts,updatedBy:shipper
        };
      }
    }
  }

  if(newOrders.length){
    newOrderSheet.getRange(2,1,newOrders.length,ORDER_HEAD.length).setValues(newOrders);
  }
  const custRows=Object.keys(custByPhone).map(p=>{
    const c=custByPhone[p];
    return [c.phone,c.name,c.address,c.note,c.lat,c.lng,c.acc,c.map,c.updatedAt,c.updatedBy];
  });
  if(custSheet.getLastRow()>1){
    custSheet.getRange(2,1,custSheet.getLastRow()-1,CUST_HEAD.length).clearContent();
  }
  if(custRows.length){
    custSheet.getRange(2,1,custRows.length,CUST_HEAD.length).setValues(custRows);
  }
}

function jsonOut(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(){
  return jsonOut({ok:true,service:'SoGiaoHang',version:'4.0',sheets:['DonHang','KhachHang','Shipper'],time:now()});
}

function doPost(e){
  let out;
  try{
    if(!e||!e.postData||!e.postData.contents) throw new Error('Thiếu dữ liệu gửi lên');
    let q;
    try{ q=JSON.parse(e.postData.contents); }
    catch(_){ throw new Error('Dữ liệu JSON không hợp lệ'); }
    const u=auth(q);
    if(q.action==='login') out={name:u.name,admin:u.admin,shippers:u.admin?getShipperNames():[u.name]};
    else if(q.action==='read') out=readImage(q);
    else if(q.action==='lookup') out=lookupCustomers(q);
    else if(q.action==='report') out=reportOrders(u,q);
    else if(q.action==='list') out={orders:reportOrders(u,{fromDay:q.day||'',toDay:q.day||'',search:q.search||''}).orders,name:u.name,admin:u.admin,shippers:u.admin?getShipperNames():[u.name]};
    else if(q.action==='save'||q.action==='saveCustomer'){
      const lock=LockService.getScriptLock();
      try{ lock.waitLock(20000); }
      catch(_){ throw new Error('Hệ thống đang bận vì nhiều người lưu cùng lúc, vui lòng thử lại'); }
      try{
        out=q.action==='save'?save(q,u):saveCustomer(q,u);
        SpreadsheetApp.flush();
      }finally{
        lock.releaseLock();
      }
    }else{
      throw new Error('Hành động không hợp lệ');
    }
    out.ok=true;
  }catch(err){
    out={ok:false,error:err.message||'Có lỗi xảy ra'};
    if(err&&err.authError) out.authError=true;
  }
  return jsonOut(out);
}

function authError(msg){
  const e=new Error(msg);
  e.authError=true;
  return e;
}

function getShipperNames(){
  const sh=SpreadsheetApp.getActive().getSheetByName('Shipper');
  if(!sh||sh.getLastRow()<=1) return [];
  const rows=sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues();
  const seen={};
  const out=[];
  for(let i=0;i<rows.length;i++){
    const name=String(rows[i][0]||'').trim();
    if(name&&!seen[name]){seen[name]=true;out.push(name);}
  }
  return out;
}

function auth(q){
  const nameIn=String(q.name||'').trim(), pinIn=String(q.pin||'').trim();
  if(!nameIn||!pinIn) throw authError('Nhập đủ tên và mã PIN');
  const cache=CacheService.getScriptCache();
  const key='fail_'+nameIn.toLowerCase().slice(0,100);
  const n=Number(cache.get(key)||0);
  if(n>=5) throw authError('Sai PIN quá nhiều lần, thử lại sau 10 phút');
  const sh=SpreadsheetApp.getActive().getSheetByName('Shipper');
  if(!sh) throw new Error('Chưa tạo trang tính Shipper. Hãy chạy hàm setup() trước.');
  const data=sh.getDataRange().getDisplayValues().slice(1);
  const target=nameIn.toLowerCase();
  const r=data.find(row=>String(row[0]||'').trim().toLowerCase()===target&&String(row[1]||'').trim()===pinIn);
  if(!r){
    cache.put(key,String(n+1),600);
    throw authError('Sai tên hoặc PIN');
  }
  if(n>0) cache.remove(key);
  return {name:String(r[0]).trim(),admin:String(r[2]||'').trim().toLowerCase()==='x'};
}

function readImage(q){
  const apiKey=prop('GEMINI_KEY');
  if(!apiKey) throw new Error('Chưa cấu hình GEMINI_KEY trong Thuộc tính tập lệnh');
  const img=String(q.image||'').trim();
  if(!img) throw new Error('Thiếu dữ liệu ảnh');
  if(img.length>8*1024*1024) throw new Error('Ảnh quá lớn, vui lòng chụp hoặc chọn ảnh nhỏ hơn');
  const model=(prop('GEMINI_MODEL')||DEFAULT_MODEL).trim();
  const prompt=[
    'Đọc ảnh đơn giao hàng tại Việt Nam (có thể là ảnh chụp màn hình app "Thông tin đơn hàng" hoặc ảnh chụp tem/phiếu gửi hàng) và trích xuất JSON gồm 5 trường:',
    '- code: Mã đơn hàng / mã vận đơn. Với ảnh màn hình app, lấy đúng mã ngay sau nhãn "Mã đơn hàng:" (có thể chỉ gồm chữ số hoặc chữ cái + số); bỏ qua thẻ dịch vụ (như VIP-KHHT), ngày tháng, giờ. Với tem giấy, lấy mã vận đơn chính cạnh mã vạch/QR. Xóa khoảng trắng thừa.',
    '- phone: CHỈ lấy số điện thoại NGƯỜI NHẬN trong mục "Thông tin người nhận" (ngay dưới tên người nhận; hoặc mục Đến / To / Người nhận trên tem giấy). TUYỆT ĐỐI KHÔNG lấy số điện thoại trong mục "Thông tin người gửi" (nằm phía trên) hay hotline bưu cục; bỏ qua thời lượng cuộc gọi như (29s) hoặc giờ gọi trong lịch sử cuộc gọi.',
    '- amount: Tổng tiền phải thu của người nhận, lấy đúng số ở dòng "Tổng tiền phải thu" trong mục "Tiền thu hộ" (hoặc COD / Phải thu trên tem giấy), trả về số nguyên VND chính xác từng đồng, bỏ dấu phẩy/chấm và ký hiệu đ (ví dụ "1,250,000 đ" -> 1250000). Nếu không thu tiền hoặc 0 đ thì trả về 0. Không lấy nhầm giá trị khai giá hay trọng lượng.',
    '- receiverName: Tên người nhận trong mục "Thông tin người nhận" (không lấy tên người gửi).',
    '- address: Địa chỉ người nhận trong mục "Thông tin người nhận" (không lấy địa chỉ người gửi).',
    'Trường nào không có hoặc bị che/mờ không đọc rõ thì trả về null.'
  ].join('\n');
  const res=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+encodeURIComponent(model)+':generateContent',{
    method:'post',contentType:'application/json',muteHttpExceptions:true,
    headers:{'x-goog-api-key':apiKey},
    payload:JSON.stringify({
      contents:[{parts:[
        {text:prompt},
        {inline_data:{mime_type:'image/jpeg',data:img}}
      ]}],
      generationConfig:{
        temperature:0,
        responseMimeType:'application/json',
        responseSchema:{
          type:'OBJECT',
          properties:{
            code:{type:'STRING',nullable:true},
            phone:{type:'STRING',nullable:true},
            amount:{type:'INTEGER',nullable:true},
            receiverName:{type:'STRING',nullable:true},
            address:{type:'STRING',nullable:true}
          },
          required:['code','phone','amount']
        }
      }
    })
  });
  const status=res.getResponseCode();
  if(status!==200){
    if(status===429) throw new Error('Gemini đang quá tải (429), chờ vài giây rồi thử lại');
    throw new Error('Không đọc được ảnh (Gemini lỗi '+status+')');
  }
  const body=JSON.parse(res.getContentText());
  const parts=body&&body.candidates&&body.candidates[0]&&body.candidates[0].content&&body.candidates[0].content.parts;
  const textPart=Array.isArray(parts)?parts.find(p=>p&&typeof p.text==='string'&&!p.thought):null;
  if(!textPart) throw new Error('Gemini không trả về kết quả đọc ảnh');
  const rawText=textPart.text.trim().replace(/^```(?:json)?\s*/i,'').replace(/\s*```$/,'');
  let parsed=JSON.parse(rawText);
  if(Array.isArray(parsed)) parsed=parsed[0]||{};
  return {data:{
    code:parsed.code!=null?String(parsed.code).trim():'',
    phone:parsed.phone!=null?String(parsed.phone).trim():'',
    amount:parsed.amount!==null&&parsed.amount!==undefined&&parsed.amount!==''?parseAmount(parsed.amount):'',
    receiverName:parsed.receiverName!=null?String(parsed.receiverName).trim():'',
    address:parsed.address!=null?String(parsed.address).trim():''
  }};
}

function orderSheet(){
  const s=SpreadsheetApp.getActive().getSheetByName('DonHang');
  if(!s) throw new Error('Chưa tạo trang tính DonHang. Hãy chạy hàm setup() trước.');
  const h2=String(s.getRange(1,2).getDisplayValue()||'').trim();
  if(h2==='SĐT nhận') throw new Error('Trang tính DonHang đang ở cấu trúc cũ. Hãy chạy hàm setup() 1 lần để tự động tách sang DonHang + KhachHang.');
  return s;
}

function customerSheet(autoCreate){
  const ss=SpreadsheetApp.getActive();
  let s=ss.getSheetByName('KhachHang');
  if(!s&&autoCreate){
    s=ss.insertSheet('KhachHang');
    formatCustomerSheet(s);
  }
  return s;
}

function normalizeCode(v){
  return String(v||'').trim().replace(/\s+/g,'').replace(/[^0-9A-Za-z._-]/g,'').replace(/^[=+\-@]+/,'').toUpperCase();
}

function normalizePhone(v){
  let p=String(v||'').trim().replace(/[\s.-]/g,'');
  if(p.startsWith('+84')) p='0'+p.slice(3);
  else if(p.startsWith('84')&&p.length>=10&&p.length<=11) p='0'+p.slice(2);
  return p.replace(/\D/g,'');
}

function sanitizeText(v,maxLen){
  return String(v||'').trim().replace(/^[=+\-@]+/,'').slice(0,maxLen||300);
}

function parseAmount(v){
  if(typeof v==='number') return Number.isFinite(v)?Math.round(v):NaN;
  const s=String(v??'').trim().replace(/(?:vn[dđ]|[đ₫])/gi,'').replace(/\s+/g,'');
  if(!s) return NaN;
  if(/^\d+$/.test(s)) return Number(s);
  if(/^\d{1,3}([.,]\d{3})+$/.test(s)) return Number(s.replace(/[.,]/g,''));
  if(/^\d+(,\d{3})*\.\d{1,2}$/.test(s)) return Math.round(Number(s.replace(/,/g,'')));
  if(/^\d+(\.\d{3})*,\d{1,2}$/.test(s)) return Math.round(Number(s.replace(/\./g,'').replace(',','.')));
  const digits=s.replace(/[^\d]/g,'');
  return digits?Number(digits):NaN;
}

function fmtDateCell(v){
  if(v instanceof Date&&!isNaN(v.getTime())) return Utilities.formatDate(v,TZ,'yyyy-MM-dd HH:mm:ss');
  return String(v||'').trim();
}

function findInColA(s,val){
  const last=s.getLastRow();
  if(last<=1) return -1;
  const found=s.getRange(2,1,last-1,1).createTextFinder(val).matchEntireCell(true).matchCase(false).findNext();
  return found?found.getRow():-1;
}

function parseGps(q){
  const hasLat=q.lat!==undefined&&q.lat!==null&&String(q.lat).trim()!=='';
  const hasLng=q.lng!==undefined&&q.lng!==null&&String(q.lng).trim()!=='';
  const lat=hasLat?Number(q.lat):NaN, lng=hasLng?Number(q.lng):NaN;
  if(!Number.isFinite(lat)||!Number.isFinite(lng)||lat<-90||lat>90||lng<-180||lng>180||(lat===0&&lng===0)){
    throw new Error('Không có tọa độ GPS hợp lệ. Hãy bật GPS chính xác trên điện thoại.');
  }
  const accRaw=q.acc!==undefined&&q.acc!==null&&String(q.acc).trim()!==''?Number(q.acc):NaN;
  const acc=Number.isFinite(accRaw)&&accRaw>=0?Math.round(accRaw):'';
  return {lat,lng,acc,map:'https://maps.google.com/?q='+lat+','+lng};
}

function validCoord(lat,lng){
  return Number.isFinite(lat)&&Number.isFinite(lng)&&lat>=-90&&lat<=90&&lng>=-180&&lng<=180&&!(lat===0&&lng===0);
}

// Module 2 (Tìm kiếm theo SĐT) & cảnh báo SĐT ở Module 1/4: đọc trực tiếp từ bảng KhachHang
function lookupCustomers(q){
  const rawList=Array.isArray(q.phones)?q.phones:(q.phone?[q.phone]:[]);
  const phones=[];
  const seen={};
  for(let i=0;i<rawList.length;i++){
    const p=normalizePhone(rawList[i]);
    if(p&&!seen[p]){seen[p]=true;phones.push(p);}
  }
  const results={};
  if(!phones.length) return {results};

  const cs=customerSheet(false);
  if(cs&&cs.getLastRow()>1){
    const rows=cs.getRange(2,1,cs.getLastRow()-1,CUST_HEAD.length).getValues();
    for(let i=0;i<rows.length;i++){
      const r=rows[i];
      const p=normalizePhone(r[0]);
      if(!p||!seen[p]) continue;
      const lat=Number(r[4]), lng=Number(r[5]);
      if(!validCoord(lat,lng)) continue;
      results[p]={
        found:true,
        phone:p,
        name:String(r[1]||'').trim(),
        address:String(r[2]||'').trim(),
        note:String(r[3]||'').trim(),
        lat,
        lng,
        acc:r[6]!==''&&r[6]!==null&&r[6]!==undefined?Number(r[6]):'',
        map:String(r[7]||'').trim()||('https://maps.google.com/?q='+lat+','+lng),
        updatedAt:fmtDateCell(r[8]),
        updatedBy:String(r[9]||'').trim(),
        source:'KhachHang'
      };
    }
  }

  phones.forEach(p=>{
    if(!results[p]) results[p]={found:false,phone:p};
  });
  return {results};
}

function upsertCustomer(info,u,allowUpdate){
  const cs=customerSheet(true);
  const phone=info.phone;
  const rowNum=findInColA(cs,phone);
  const ts=now();
  if(rowNum>0){
    const old=cs.getRange(rowNum,1,1,CUST_HEAD.length).getValues()[0];
    if(!allowUpdate){
      return {
        status:'kept',
        customer:{
          phone,name:String(old[1]||'').trim(),address:String(old[2]||'').trim(),note:String(old[3]||'').trim(),
          lat:Number(old[4]),lng:Number(old[5]),
          acc:old[6]!==''&&old[6]!==null&&old[6]!==undefined?Number(old[6]):'',
          map:String(old[7]||'').trim(),updatedAt:fmtDateCell(old[8]),updatedBy:String(old[9]||'').trim()
        }
      };
    }
    const name=info.name||String(old[1]||'').trim();
    const address=info.address||String(old[2]||'').trim();
    const note=info.note!==undefined&&info.note!==''?info.note:String(old[3]||'').trim();
    cs.getRange(rowNum,1,1,4).setNumberFormat('@');
    cs.getRange(rowNum,8,1,3).setNumberFormat('@');
    cs.getRange(rowNum,1,1,CUST_HEAD.length).setValues([[phone,name,address,note,info.gps.lat,info.gps.lng,info.gps.acc,info.gps.map,ts,u.name]]);
    return {
      status:'updated',
      customer:{phone,name,address,note,lat:info.gps.lat,lng:info.gps.lng,acc:info.gps.acc,map:info.gps.map,updatedAt:ts,updatedBy:u.name}
    };
  }
  const n=cs.getLastRow()+1;
  cs.getRange(n,1,1,4).setNumberFormat('@');
  cs.getRange(n,8,1,3).setNumberFormat('@');
  cs.getRange(n,1,1,CUST_HEAD.length).setValues([[phone,info.name||'',info.address||'',info.note||'',info.gps.lat,info.gps.lng,info.gps.acc,info.gps.map,ts,u.name]]);
  return {
    status:'created',
    customer:{phone,name:info.name||'',address:info.address||'',note:info.note||'',lat:info.gps.lat,lng:info.gps.lng,acc:info.gps.acc,map:info.gps.map,updatedAt:ts,updatedBy:u.name}
  };
}

// Module 4: Thêm mới hoặc cập nhật khách hàng vào bảng KhachHang (GPS bắt theo máy)
function saveCustomer(q,u){
  const rawPhone=String(q.phone||'').trim();
  if(rawPhone.includes('*')) throw new Error('SĐT đang bị che dấu *, vui lòng nhập đủ số');
  const phone=normalizePhone(rawPhone);
  if(!phone||phone.length<8||phone.length>15) throw new Error('SĐT khách hàng chưa hợp lệ (8–15 chữ số)');
  const gps=parseGps(q);
  const name=sanitizeText(q.customerName||q.custName||'',120);
  const address=sanitizeText(q.address||'',250);
  const note=sanitizeText(q.note||'',300);
  const res=upsertCustomer({phone,name,address,note,gps},u,q.overwrite!==false);
  return {customer:res.customer,customerStatus:res.status};
}

function validateOrderFields(q){
  const code=normalizeCode(q.code);
  const rawPhone=String(q.phone||'').trim();
  if(rawPhone.includes('*')) throw new Error('SĐT đang bị che dấu *, vui lòng nhập đủ số người nhận');
  const phone=normalizePhone(rawPhone);
  const amountRaw=q.amount;
  const amountStr=amountRaw===null||amountRaw===undefined?'':String(amountRaw).trim();
  const amount=amountStr===''?NaN:parseAmount(amountRaw);
  if(!code) throw new Error('Thiếu hoặc sai mã vận đơn');
  if(!phone||phone.length<8||phone.length>15) throw new Error('SĐT người nhận chưa hợp lệ (8–15 chữ số)');
  if(!Number.isFinite(amount)||amount<0) throw new Error('Tiền phải thu phải là số nguyên không âm');
  return {code,phone,amount};
}

// Module 1: Lưu đơn gọn vào DonHang (mã vận đơn, số tiền, hình thức, shipper, giờ, SĐT, bản đồ) & đồng bộ vị trí vào KhachHang
function save(q,u){
  const {code,phone,amount}=validateOrderFields(q);
  if(!METHODS.includes(q.method)) throw new Error('Chọn hình thức thu hợp lệ (QR, Tiền mặt, Chuyển khoản)');
  const gps=parseGps(q);
  const note=sanitizeText(q.note||'',300);
  const receiverName=sanitizeText(q.receiverName||'',120);
  const address=sanitizeText(q.address||'',250);

  const s=orderSheet();
  if(findInColA(s,code)>0) throw new Error('Mã vận đơn đã có');

  const n=s.getLastRow()+1, ts=now();
  s.getRange(n,1,1,1).setNumberFormat('@');
  s.getRange(n,2,1,1).setNumberFormat('#,##0');
  s.getRange(n,3,1,5).setNumberFormat('@');
  s.getRange(n,1,1,ORDER_HEAD.length).setValues([[code,amount,q.method,u.name,ts,phone,gps.map]]);

  const custRes=upsertCustomer({phone,name:receiverName,address,note,gps},u,q.updateCustomer!==false);

  return {
    order:{
      code,phone,amount,shipper:u.name,status:'Thành công',method:q.method,
      time:ts,acc:gps.acc,map:gps.map,note
    },
    customerStatus:custRes.status
  };
}

// Module 3: Báo cáo đọc trực tiếp từ bảng DonHang gọn 7 cột (admin chọn shipper/ngày, user chỉ thấy đơn mình)
function reportOrders(u,q){
  const s=orderSheet(), last=s.getLastRow();
  const shippers=u.admin?getShipperNames():[u.name];
  if(last<=1) return {orders:[],shippers,name:u.name,admin:u.admin};

  const fromDay=q&&typeof q.fromDay==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(q.fromDay.trim())?q.fromDay.trim():'';
  const toDay=q&&typeof q.toDay==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(q.toDay.trim())?q.toDay.trim():fromDay;
  const filterShipper=u.admin?(String(q&&q.shipper||'').trim()):u.name;
  const search=q&&typeof q.search==='string'?q.search.trim().toLowerCase():'';

  const data=s.getRange(2,1,last-1,ORDER_HEAD.length).getValues();
  const out=[];
  const seenShipper={};
  shippers.forEach(n=>{seenShipper[n]=true;});

  for(let i=0;i<data.length;i++){
    const r=data[i];
    const code=String(r[0]||'').trim();
    if(!code) continue;
    const shipper=String(r[3]||'').trim();
    if(u.admin&&shipper&&!seenShipper[shipper]){seenShipper[shipper]=true;shippers.push(shipper);}
    if(!u.admin&&shipper!==u.name) continue;
    if(filterShipper&&shipper!==filterShipper) continue;
    const time=fmtDateCell(r[4]);
    const dayStr=time.slice(0,10);
    if(fromDay&&dayStr<fromDay) continue;
    if(toDay&&dayStr>toDay) continue;
    const phone=String(r[5]||'').trim();
    const method=String(r[2]||'').trim();
    if(search){
      const hay=(code+' '+phone+' '+shipper+' '+method).toLowerCase();
      if(!hay.includes(search)) continue;
    }
    const amt=parseAmount(r[1]);
    out.push({
      code,
      phone,
      amount:Number.isFinite(amt)?amt:0,
      shipper,
      status:'Thành công',
      method,
      time,
      acc:'',
      map:String(r[6]||'').trim(),
      note:''
    });
  }
  return {orders:out,shippers,name:u.name,admin:u.admin};
}
