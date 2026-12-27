const HEAD=['Mã vận đơn','SĐT nhận','Tiền phải thu','Shipper','Trạng thái','Hình thức thu','Giờ tạo','Giờ giao','Vĩ độ','Kinh độ','Sai số (m)','Bản đồ','Ghi chú vị trí'];
const CUST_HEAD=['SĐT','Tên khách','Địa chỉ','Ghi chú vị trí','Vĩ độ','Kinh độ','Sai số (m)','Bản đồ','Cập nhật lúc','Người cập nhật'];
const METHODS=['QR','Tiền mặt','Chuyển khoản'];
const TZ='Asia/Ho_Chi_Minh';
const DEFAULT_MODEL='gemini-3.5-flash-lite';
const prop=k=>PropertiesService.getScriptProperties().getProperty(k);
const now=()=>Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm:ss');

// Chạy hàm này 1 lần để tạo/cập nhật 3 trang tính: DonHang, Shipper, KhachHang
function setup(){
  const ss=SpreadsheetApp.getActive();
  [
    ['DonHang',HEAD],
    ['Shipper',['Tên','PIN','Quản lý (x)']],
    ['KhachHang',CUST_HEAD]
  ].forEach(([n,h])=>{
    const s=ss.getSheetByName(n)||ss.insertSheet(n);
    s.getRange('A:B').setNumberFormat('@');
    if(n==='DonHang'){
      s.getRange('C:C').setNumberFormat('#,##0');
      s.getRange('G:H').setNumberFormat('@');
      s.getRange('M:M').setNumberFormat('@');
    }else if(n==='KhachHang'){
      s.getRange('A:D').setNumberFormat('@');
      s.getRange('I:J').setNumberFormat('@');
    }else{
      s.getRange('C:C').setNumberFormat('@');
    }
    s.getRange(1,1,1,h.length).setValues([h]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
}

function jsonOut(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(){
  return jsonOut({ok:true,service:'SoGiaoHang',version:'3.0',time:now()});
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
    else if(q.action==='list') out={orders:list(u,q),name:u.name,admin:u.admin,shippers:u.admin?getShipperNames():[u.name]};
    else if(q.action==='save'||q.action==='done'||q.action==='update'||q.action==='saveCustomer'){
      const lock=LockService.getScriptLock();
      try{ lock.waitLock(20000); }
      catch(_){ throw new Error('Hệ thống đang bận vì nhiều người lưu cùng lúc, vui lòng thử lại'); }
      try{
        if(q.action==='save') out=save(q,u);
        else if(q.action==='saveCustomer') out=saveCustomer(q,u);
        else if(q.action==='update') out=update(q,u);
        else out=done(q,u);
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
  const list=[];
  for(let i=0;i<rows.length;i++){
    const name=String(rows[i][0]||'').trim();
    if(name&&!seen[name]){seen[name]=true;list.push(name);}
  }
  return list;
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

function sheet(){
  const s=SpreadsheetApp.getActive().getSheetByName('DonHang');
  if(!s) throw new Error('Chưa tạo trang tính DonHang. Hãy chạy hàm setup() trước.');
  return s;
}

function customerSheet(autoCreate){
  const ss=SpreadsheetApp.getActive();
  let s=ss.getSheetByName('KhachHang');
  if(!s&&autoCreate){
    s=ss.insertSheet('KhachHang');
    s.getRange('A:D').setNumberFormat('@');
    s.getRange('I:J').setNumberFormat('@');
    s.getRange(1,1,1,CUST_HEAD.length).setValues([CUST_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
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

// Tra cứu 1 hoặc nhiều SĐT trong KhachHang (fallback sang đơn có GPS mới nhất trong DonHang)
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

  // Nếu SĐT nào chưa có trong KhachHang thì tìm ngược trong DonHang (lấy bản ghi có GPS mới nhất)
  const missing=phones.filter(p=>!results[p]);
  if(missing.length){
    const missSet={};
    missing.forEach(p=>{missSet[p]=true;});
    const ds=sheet();
    const last=ds.getLastRow();
    if(last>1){
      const cols=Math.min(Math.max(ds.getLastColumn(),12),13);
      const rows=ds.getRange(2,1,last-1,cols).getValues();
      for(let i=rows.length-1;i>=0;i--){
        const r=rows[i];
        const p=normalizePhone(r[1]);
        if(!p||!missSet[p]||results[p]) continue;
        const lat=Number(r[8]), lng=Number(r[9]);
        if(!validCoord(lat,lng)) continue;
        results[p]={
          found:true,
          phone:p,
          name:'',
          address:'',
          note:String(r[12]||'').trim(),
          lat,
          lng,
          acc:r[10]!==''&&r[10]!==null&&r[10]!==undefined?Number(r[10]):'',
          map:String(r[11]||'').trim()||('https://maps.google.com/?q='+lat+','+lng),
          updatedAt:fmtDateCell(r[7]||r[6]),
          updatedBy:String(r[3]||'').trim(),
          source:'DonHang'
        };
      }
    }
  }

  phones.forEach(p=>{
    if(!results[p]) results[p]={found:false,phone:p};
  });
  return {results};
}

function upsertCustomerInternal(info,u,allowUpdateExisting){
  const cs=customerSheet(true);
  const phone=info.phone;
  const rowNum=findInColA(cs,phone);
  const ts=now();
  if(rowNum>0){
    if(!allowUpdateExisting){
      const oldRow=cs.getRange(rowNum,1,1,CUST_HEAD.length).getValues()[0];
      return {
        status:'kept',
        customer:{
          phone,
          name:String(oldRow[1]||'').trim(),
          address:String(oldRow[2]||'').trim(),
          note:String(oldRow[3]||'').trim(),
          lat:Number(oldRow[4]),
          lng:Number(oldRow[5]),
          acc:oldRow[6]!==''&&oldRow[6]!==null&&oldRow[6]!==undefined?Number(oldRow[6]):'',
          map:String(oldRow[7]||'').trim(),
          updatedAt:fmtDateCell(oldRow[8]),
          updatedBy:String(oldRow[9]||'').trim()
        }
      };
    }
    const oldRow=cs.getRange(rowNum,1,1,CUST_HEAD.length).getValues()[0];
    const name=info.name||String(oldRow[1]||'').trim();
    const address=info.address||String(oldRow[2]||'').trim();
    const note=info.note!==undefined&&info.note!==''?info.note:String(oldRow[3]||'').trim();
    cs.getRange(rowNum,1,1,4).setNumberFormat('@');
    cs.getRange(rowNum,9,1,2).setNumberFormat('@');
    cs.getRange(rowNum,1,1,CUST_HEAD.length).setValues([[phone,name,address,note,info.gps.lat,info.gps.lng,info.gps.acc,info.gps.map,ts,u.name]]);
    return {
      status:'updated',
      customer:{phone,name,address,note,lat:info.gps.lat,lng:info.gps.lng,acc:info.gps.acc,map:info.gps.map,updatedAt:ts,updatedBy:u.name}
    };
  }
  const n=cs.getLastRow()+1;
  cs.getRange(n,1,1,4).setNumberFormat('@');
  cs.getRange(n,9,1,2).setNumberFormat('@');
  cs.getRange(n,1,1,CUST_HEAD.length).setValues([[phone,info.name||'',info.address||'',info.note||'',info.gps.lat,info.gps.lng,info.gps.acc,info.gps.map,ts,u.name]]);
  return {
    status:'created',
    customer:{phone,name:info.name||'',address:info.address||'',note:info.note||'',lat:info.gps.lat,lng:info.gps.lng,acc:info.gps.acc,map:info.gps.map,updatedAt:ts,updatedBy:u.name}
  };
}

// Module 4: Thêm mới hoặc cập nhật khách hàng nhập tay (GPS bắt theo máy)
function saveCustomer(q,u){
  const rawPhone=String(q.phone||'').trim();
  if(rawPhone.includes('*')) throw new Error('SĐT đang bị che dấu *, vui lòng nhập đủ số');
  const phone=normalizePhone(rawPhone);
  if(!phone||phone.length<8||phone.length>15) throw new Error('SĐT khách hàng chưa hợp lệ (8–15 chữ số)');
  const gps=parseGps(q);
  const name=sanitizeText(q.customerName||q.custName||'',120);
  const address=sanitizeText(q.address||'',250);
  const note=sanitizeText(q.note||'',300);
  const allowOverwrite=q.overwrite!==false;
  const res=upsertCustomerInternal({phone,name,address,note,gps},u,allowOverwrite);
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

// Module 1: Lưu đơn Thành công (GPS + hình thức thu + ghi chú vị trí) và đồng bộ danh bạ KhachHang
function save(q,u){
  const {code,phone,amount}=validateOrderFields(q);
  if(!METHODS.includes(q.method)) throw new Error('Chọn hình thức thu hợp lệ (QR, Tiền mặt, Chuyển khoản)');
  const gps=parseGps(q);
  const note=sanitizeText(q.note||'',300);
  const receiverName=sanitizeText(q.receiverName||'',120);
  const address=sanitizeText(q.address||'',250);
  const s=sheet();
  if(findInColA(s,code)>0) throw new Error('Mã vận đơn đã có');
  // Đảm bảo tiêu đề cột 13 (Ghi chú vị trí) có mặt nếu Sheet cũ chỉ có 12 cột
  if(s.getLastColumn()<13){
    s.getRange(1,13).setValue(HEAD[12]).setFontWeight('bold');
  }
  const n=s.getLastRow()+1, ts=now();
  s.getRange(n,1,1,2).setNumberFormat('@');
  s.getRange(n,3,1,1).setNumberFormat('#,##0');
  s.getRange(n,7,1,2).setNumberFormat('@');
  s.getRange(n,13,1,1).setNumberFormat('@');
  s.getRange(n,1,1,13).setValues([[code,phone,amount,u.name,'Thành công',q.method,ts,ts,gps.lat,gps.lng,gps.acc,gps.map,note]]);

  const updateCust=q.updateCustomer!==false;
  const custRes=upsertCustomerInternal({phone,name:receiverName,address,note,gps},u,updateCust);

  return {
    order:{
      code,phone,amount,shipper:u.name,status:'Thành công',method:q.method,
      createdAt:ts,time:ts,lat:gps.lat,lng:gps.lng,acc:gps.acc,map:gps.map,note
    },
    customerStatus:custRes.status
  };
}

function update(q,u){
  const origCode=normalizeCode(q.origCode||q.code);
  if(!origCode) throw new Error('Thiếu mã vận đơn cần cập nhật');
  const s=sheet();
  const rowNum=findInColA(s,origCode);
  if(rowNum<0) throw new Error('Không tìm thấy đơn');
  const cols=Math.min(Math.max(s.getLastColumn(),12),13);
  const r=s.getRange(rowNum,1,1,cols).getValues()[0];
  const shipper=String(r[3]||'').trim();
  if(!u.admin&&shipper!==u.name) throw new Error('Đơn của shipper khác');

  const newCode=q.code!==undefined?normalizeCode(q.code):origCode;
  if(!newCode) throw new Error('Mã vận đơn không hợp lệ');
  if(newCode!==origCode&&findInColA(s,newCode)>0) throw new Error('Mã vận đơn mới đã có');

  let phone=String(r[1]||'').trim();
  if(q.phone!==undefined){
    const rawPhone=String(q.phone||'').trim();
    if(rawPhone.includes('*')) throw new Error('SĐT đang bị che dấu *, vui lòng nhập đủ số người nhận');
    phone=normalizePhone(rawPhone);
    if(!phone||phone.length<8||phone.length>15) throw new Error('SĐT người nhận chưa hợp lệ (8–15 chữ số)');
  }

  let amount=parseAmount(r[2]);
  if(q.amount!==undefined){
    const amountStr=q.amount===null?'':String(q.amount).trim();
    amount=amountStr===''?NaN:parseAmount(q.amount);
    if(!Number.isFinite(amount)||amount<0) throw new Error('Tiền phải thu phải là số nguyên không âm');
  }

  const method=q.method!==undefined?String(q.method).trim():String(r[5]||'').trim();
  if(!METHODS.includes(method)) throw new Error('Chọn hình thức thu hợp lệ (QR, Tiền mặt, Chuyển khoản)');

  let status=String(r[4]||'').trim();
  let createdAt=fmtDateCell(r[6]);
  let time=fmtDateCell(r[7]);
  let lat=r[8], lng=r[9], acc=r[10], map=String(r[11]||'').trim();
  const note=q.note!==undefined?sanitizeText(q.note,300):String(r[12]||'').trim();

  if(status!=='Thành công'){
    const gps=parseGps(q);
    status='Thành công';
    time=now();
    lat=gps.lat; lng=gps.lng; acc=gps.acc; map=gps.map;
  }

  s.getRange(rowNum,1,1,2).setNumberFormat('@');
  s.getRange(rowNum,3,1,1).setNumberFormat('#,##0');
  s.getRange(rowNum,7,1,2).setNumberFormat('@');
  s.getRange(rowNum,13,1,1).setNumberFormat('@');
  s.getRange(rowNum,1,1,13).setValues([[newCode,phone,amount,shipper,status,method,createdAt,time,lat,lng,acc,map,note]]);
  return {order:{
    code:newCode,phone,amount,shipper,status,method,createdAt,time,
    acc:acc!==''&&acc!==null&&acc!==undefined?Number(acc):'',map,note
  }};
}

function done(q,u){
  const code=normalizeCode(q.code);
  if(!code) throw new Error('Thiếu mã vận đơn');
  const s=sheet();
  const rowNum=findInColA(s,code);
  if(rowNum<0) throw new Error('Không tìm thấy đơn');
  const r=s.getRange(rowNum,1,1,7).getDisplayValues()[0];
  if(!u.admin&&String(r[3]).trim()!==u.name) throw new Error('Đơn của shipper khác');
  if(String(r[4]).trim()==='Thành công') throw new Error('Đơn đã giao rồi');
  if(!METHODS.includes(q.method)) throw new Error('Chọn hình thức thu hợp lệ');
  const gps=parseGps(q);
  const deliveredAt=now();
  s.getRange(rowNum,7,1,2).setNumberFormat('@');
  s.getRange(rowNum,5,1,8).setValues([['Thành công',q.method,r[6],deliveredAt,gps.lat,gps.lng,gps.acc,gps.map]]);
  return {time:deliveredAt,map:gps.map};
}

// Module 3: Báo cáo theo khoảng ngày (fromDay..toDay) và shipper (admin xem cả nhóm/lọc shipper, user chỉ xem mình)
function reportOrders(u,q){
  const s=sheet(), last=s.getLastRow();
  const shippers=u.admin?getShipperNames():[u.name];
  if(last<=1) return {orders:[],shippers,name:u.name,admin:u.admin};

  const fromDay=q&&typeof q.fromDay==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(q.fromDay.trim())?q.fromDay.trim():'';
  const toDay=q&&typeof q.toDay==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(q.toDay.trim())?q.toDay.trim():fromDay;
  const filterShipper=u.admin?(String(q&&q.shipper||'').trim()):u.name;
  const search=q&&typeof q.search==='string'?q.search.trim().toLowerCase():'';

  const cols=Math.min(Math.max(s.getLastColumn(),12),13);
  const data=s.getRange(2,1,last-1,cols).getValues();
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
    const status=String(r[4]||'').trim();
    if(status!=='Thành công') continue;
    const createdAt=fmtDateCell(r[6]);
    const time=fmtDateCell(r[7]);
    const dayStr=(time||createdAt).slice(0,10);
    if(fromDay&&dayStr<fromDay) continue;
    if(toDay&&dayStr>toDay) continue;
    const phone=String(r[1]||'').trim();
    const note=String(r[12]||'').trim();
    if(search){
      const hay=(code+' '+phone+' '+shipper+' '+note).toLowerCase();
      if(!hay.includes(search)) continue;
    }
    const amt=parseAmount(r[2]);
    out.push({
      code,
      phone,
      amount:Number.isFinite(amt)?amt:0,
      shipper,
      status,
      method:String(r[5]||'').trim(),
      createdAt,
      time,
      acc:r[10]!==''&&r[10]!==null&&r[10]!==undefined?Number(r[10]):'',
      map:String(r[11]||'').trim(),
      note
    });
  }
  return {orders:out,shippers,name:u.name,admin:u.admin};
}

function list(u,q){
  const s=sheet(), last=s.getLastRow();
  if(last<=1) return [];
  const cols=Math.min(Math.max(s.getLastColumn(),12),13);
  const data=s.getRange(2,1,last-1,cols).getValues();
  const day=q&&typeof q.day==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(q.day.trim())?q.day.trim():'';
  const search=q&&typeof q.search==='string'?q.search.trim().toLowerCase():'';
  const out=[];
  for(let i=0;i<data.length;i++){
    const r=data[i];
    const code=String(r[0]||'').trim();
    if(!code) continue;
    const shipper=String(r[3]||'').trim();
    if(!u.admin&&shipper!==u.name) continue;
    const phone=String(r[1]||'').trim();
    const status=String(r[4]||'').trim();
    const createdAt=fmtDateCell(r[6]);
    const time=fmtDateCell(r[7]);
    const dayKey=time||createdAt;
    if(search){
      const hay=(code+' '+phone+' '+shipper).toLowerCase();
      if(!hay.includes(search)) continue;
    }else if(day){
      if(!dayKey.startsWith(day)) continue;
    }
    const amt=parseAmount(r[2]);
    out.push({
      code,
      phone,
      amount:Number.isFinite(amt)?amt:0,
      shipper,
      status,
      method:String(r[5]||'').trim(),
      createdAt,
      time,
      acc:r[10]!==''&&r[10]!==null&&r[10]!==undefined?Number(r[10]):'',
      map:String(r[11]||'').trim(),
      note:String(r[12]||'').trim()
    });
  }
  return out;
}
