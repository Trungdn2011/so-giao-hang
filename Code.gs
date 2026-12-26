const HEAD=['Mã vận đơn','SĐT nhận','Tiền phải thu','Shipper','Trạng thái','Hình thức thu','Giờ tạo','Giờ giao','Vĩ độ','Kinh độ','Sai số (m)','Bản đồ'];
const METHODS=['QR','Tiền mặt','Chuyển khoản'];
const TZ='Asia/Ho_Chi_Minh';
const DEFAULT_MODEL='gemini-3.5-flash-lite';
const prop=k=>PropertiesService.getScriptProperties().getProperty(k);
const now=()=>Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm:ss');

// Chạy hàm này 1 lần để tạo 2 trang tính và định dạng cột
function setup(){
  const ss=SpreadsheetApp.getActive();
  [['DonHang',HEAD],['Shipper',['Tên','PIN','Quản lý (x)']]].forEach(([n,h])=>{
    const s=ss.getSheetByName(n)||ss.insertSheet(n);
    s.getRange('A:B').setNumberFormat('@');
    if(n==='DonHang'){
      s.getRange('C:C').setNumberFormat('#,##0');
      s.getRange('G:H').setNumberFormat('@');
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

// Mở URL Web App trên trình duyệt để kiểm tra triển khai đã hoạt động chưa
function doGet(){
  return jsonOut({ok:true,service:'SoGiaoHang',time:now()});
}

function doPost(e){
  let out;
  try{
    if(!e||!e.postData||!e.postData.contents) throw new Error('Thiếu dữ liệu gửi lên');
    let q;
    try{ q=JSON.parse(e.postData.contents); }
    catch(_){ throw new Error('Dữ liệu JSON không hợp lệ'); }
    const u=auth(q);
    if(q.action==='login') out={name:u.name,admin:u.admin};
    else if(q.action==='read') out=readImage(q);
    else if(q.action==='list') out={orders:list(u,q),name:u.name,admin:u.admin};
    else if(q.action==='save'||q.action==='done'){
      const lock=LockService.getScriptLock();
      try{ lock.waitLock(20000); }
      catch(_){ throw new Error('Hệ thống đang bận vì nhiều người lưu cùng lúc, vui lòng thử lại'); }
      try{
        out=q.action==='save'?save(q,u):done(q,u);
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
    'Đọc ảnh đơn giao hàng tại Việt Nam (có thể là ảnh chụp màn hình app "Thông tin đơn hàng" hoặc ảnh chụp tem/phiếu gửi hàng) và trích xuất đúng 3 trường JSON:',
    '- code: Mã đơn hàng / mã vận đơn. Với ảnh màn hình app, lấy đúng mã ngay sau nhãn "Mã đơn hàng:" (có thể chỉ gồm chữ số hoặc chữ cái + số); bỏ qua thẻ dịch vụ (như VIP-KHHT), ngày tháng, giờ. Với tem giấy, lấy mã vận đơn chính cạnh mã vạch/QR. Xóa khoảng trắng thừa.',
    '- phone: CHỈ lấy số điện thoại NGƯỜI NHẬN trong mục "Thông tin người nhận" (ngay dưới tên người nhận; hoặc mục Đến / To / Người nhận trên tem giấy). TUYỆT ĐỐI KHÔNG lấy số điện thoại trong mục "Thông tin người gửi" (nằm phía trên) hay hotline bưu cục; bỏ qua thời lượng cuộc gọi như (29s) hoặc giờ gọi trong lịch sử cuộc gọi.',
    '- amount: Tổng tiền phải thu của người nhận, lấy đúng số ở dòng "Tổng tiền phải thu" trong mục "Tiền thu hộ" (hoặc COD / Phải thu trên tem giấy), trả về số nguyên VND chính xác từng đồng, bỏ dấu phẩy/chấm và ký hiệu đ (ví dụ "1,250,000 đ" -> 1250000). Nếu không thu tiền hoặc 0 đ thì trả về 0. Không lấy nhầm giá trị khai giá hay trọng lượng.',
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
            amount:{type:'INTEGER',nullable:true}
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
    amount:parsed.amount!==null&&parsed.amount!==undefined&&parsed.amount!==''?parseAmount(parsed.amount):''
  }};
}

function sheet(){
  const s=SpreadsheetApp.getActive().getSheetByName('DonHang');
  if(!s) throw new Error('Chưa tạo trang tính DonHang. Hãy chạy hàm setup() trước.');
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

function findOrderRow(s,code){
  const last=s.getLastRow();
  if(last<=1) return -1;
  const found=s.getRange(2,1,last-1,1).createTextFinder(code).matchEntireCell(true).matchCase(false).findNext();
  return found?found.getRow():-1;
}

function save(q,u){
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
  const s=sheet();
  if(findOrderRow(s,code)>0) throw new Error('Mã vận đơn đã có');
  const n=s.getLastRow()+1, createdAt=now();
  s.getRange(n,1,1,2).setNumberFormat('@');
  s.getRange(n,3,1,1).setNumberFormat('#,##0');
  s.getRange(n,7,1,2).setNumberFormat('@');
  s.getRange(n,1,1,7).setValues([[code,phone,amount,u.name,'Chờ giao','',createdAt]]);
  return {order:{code,phone,amount,shipper:u.name,status:'Chờ giao',method:'',createdAt,time:'',acc:'',map:''}};
}

function done(q,u){
  const code=normalizeCode(q.code);
  if(!code) throw new Error('Thiếu mã vận đơn');
  const s=sheet();
  const rowNum=findOrderRow(s,code);
  if(rowNum<0) throw new Error('Không tìm thấy đơn');
  const r=s.getRange(rowNum,1,1,7).getDisplayValues()[0];
  if(!u.admin&&String(r[3]).trim()!==u.name) throw new Error('Đơn của shipper khác');
  if(String(r[4]).trim()==='Thành công') throw new Error('Đơn đã giao rồi');
  if(!METHODS.includes(q.method)) throw new Error('Chọn hình thức thu hợp lệ');
  const hasLat=q.lat!==undefined&&q.lat!==null&&String(q.lat).trim()!=='';
  const hasLng=q.lng!==undefined&&q.lng!==null&&String(q.lng).trim()!=='';
  const lat=hasLat?Number(q.lat):NaN, lng=hasLng?Number(q.lng):NaN;
  if(!Number.isFinite(lat)||!Number.isFinite(lng)||lat<-90||lat>90||lng<-180||lng>180||(lat===0&&lng===0)){
    throw new Error('Không có tọa độ GPS hợp lệ. Chưa thể đánh dấu giao thành công.');
  }
  const accRaw=q.acc!==undefined&&q.acc!==null&&String(q.acc).trim()!==''?Number(q.acc):NaN;
  const acc=Number.isFinite(accRaw)&&accRaw>=0?Math.round(accRaw):'';
  const deliveredAt=now();
  const mapUrl='https://maps.google.com/?q='+lat+','+lng;
  s.getRange(rowNum,7,1,2).setNumberFormat('@');
  s.getRange(rowNum,5,1,8).setValues([['Thành công',q.method,r[6],deliveredAt,lat,lng,acc,mapUrl]]);
  return {time:deliveredAt,map:mapUrl};
}

function list(u,q){
  const s=sheet(), last=s.getLastRow();
  if(last<=1) return [];
  const data=s.getRange(2,1,last-1,12).getValues();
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
    const time=fmtDateCell(r[7]);
    if(search){
      const hay=(code+' '+phone+' '+shipper).toLowerCase();
      if(!hay.includes(search)) continue;
    }else if(day){
      if(status==='Thành công'&&!time.startsWith(day)) continue;
    }
    const amt=parseAmount(r[2]);
    out.push({
      code,
      phone,
      amount:Number.isFinite(amt)?amt:0,
      shipper,
      status,
      method:String(r[5]||'').trim(),
      createdAt:fmtDateCell(r[6]),
      time,
      acc:r[10]!==''&&r[10]!==null&&r[10]!==undefined?Number(r[10]):'',
      map:String(r[11]||'').trim()
    });
  }
  return out;
}
