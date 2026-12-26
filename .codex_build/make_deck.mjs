import fs from 'node:fs/promises';
import path from 'node:path';

const outDir = path.resolve('demo_giua_ky');
const work = path.resolve('.codex_build/pptx');
const zipPath = path.join(work, 'Cyber_Resilience_Cube_draft.pptx');
const finalPath = path.join(outDir, 'Cyber_Resilience_Cube_tom_luoc.pptx');
const E = n => Math.round(n * 914400);
const esc = s => String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;').replaceAll("'",'&apos;');

const slides = [
  {cover:true, title:'From cybersecurity to cyber resilience', subtitle:'A systemic and scalable approach for improving resilience and adaptive capacity', author:'Ryan P. Hilger  |  Journal of Cybersecurity, 2026', abstract:'Tóm lược và tái lập khung lý thuyết Cyber Resilience Cube', note:'Bài trình bày tập trung tái lập mô hình và cách áp dụng được mô tả trong bài báo.'},
  {title:'Bối cảnh và câu hỏi nghiên cứu', cols:[
    {head:'BỐI CẢNH', body:['Sự cố mạng có thể lan qua nhiều hệ thống và tổ chức phụ thuộc lẫn nhau.','Khả năng chống chịu cần tính đến việc duy trì chức năng thiết yếu khi bị gián đoạn.']},
    {head:'KHOẢNG TRỐNG', body:['Hướng dẫn hiện có thường nhấn mạnh phòng ngừa, kiểm soát kỹ thuật và ứng phó trước mắt.','Thích nghi dài hạn, yếu tố con người và phối hợp giữa các bên ít được thể hiện rõ.']},
    {head:'CÂU HỎI CỦA BÀI', body:['Làm thế nào sắp xếp và đánh giá năng lực chống chịu mạng theo thời gian, quy mô hệ thống và lĩnh vực năng lực?']}
  ], source:'Hilger (2026), phần Introduction và Defining cyber resilience.'},
  {title:'Cơ sở và phương pháp của bài báo', cols:[
    {head:'CƠ SỞ LÝ THUYẾT', body:['Khả năng chống chịu: chuẩn bị, hấp thụ gián đoạn, phục hồi và thích nghi.','Tư duy hệ thống xã hội-kỹ thuật: con người, công nghệ và quản trị cùng ảnh hưởng kết quả.']},
    {head:'CÁCH TIẾP CẬN', body:['Kết hợp lý thuyết liên ngành với phân tích tài liệu chính sách và tiêu chuẩn.','Bài báo đối chiếu hơn 30 tài liệu; đồng thời dựa trên nghiên cứu luận án trước đó phân tích 49 tài liệu.']},
    {head:'ĐẦU RA', body:['Khung Cyber Resilience Cube để lập bản đồ năng lực, nhận diện phần được chú trọng và phần còn thiếu.']}
  ], source:'Hilger (2026), Abstract; phần Defining cyber resilience và Policy alignment.'},
  {title:'Mô hình Cyber Resilience Cube', diagram:true, axes:[
    ['THỜI GIAN','Chuẩn bị','Chịu đựng','Phục hồi','Thích nghi'],
    ['QUY MÔ','Thành phần','Hệ thống','Tổ chức','Hệ sinh thái'],
    ['LĨNH VỰC','Kỹ thuật','Con người','Tổ chức','Xã hội / thể chế']
  ], source:'Hilger (2026), The cyber resilience cube, tr. 4–5.'},
  {title:'Tái lập mô hình: từ 3 chiều đến câu hỏi', formula:'4 giai đoạn  ×  4 quy mô  ×  4 lĩnh vực  =  64 giao điểm', examples:[
    ['PHỤC HỒI · HỆ THỐNG · KỸ THUẬT','Dịch vụ cốt lõi có thể được khôi phục sau gián đoạn không?'],
    ['THÍCH NGHI · TỔ CHỨC · CON NGƯỜI','Nhân viên có cơ chế học từ sự cố và cập nhật quy trình không?'],
    ['CHUẨN BỊ · HỆ SINH THÁI · XÃ HỘI / THỂ CHẾ','Các đối tác có thống nhất trách nhiệm và phương án dự phòng không?']
  ], note:'Tác giả không quy định tiêu chí chấm điểm chuẩn cho cả 64 giao điểm; nên chọn các giao điểm phù hợp với nhiệm vụ và rủi ro.', source:'Hilger (2026), Using the cyber resilience cube, tr. 5.'},
  {title:'Tái lập cách áp dụng: sự cố XZ Utils', case:true, incident:'Một cửa hậu được cài vào thư viện nén mã nguồn mở XZ Utils, được phân phối rộng trong các hệ thống Linux. Bất thường được phát hiện khi một kỹ sư kiểm tra hiệu năng.', rows:[
    ['CHUẨN BỊ · HỆ SINH THÁI · KỸ THUẬT','Thiếu kiểm tra chủ động đối với phần mềm phụ thuộc.'],
    ['CHỊU ĐỰNG · HỆ THỐNG · CON NGƯỜI','Sự cảnh giác của cá nhân góp phần phát hiện bất thường.'],
    ['THÍCH NGHI · TỔ CHỨC · TỔ CHỨC','Sự cố gợi ra nhu cầu xem xét lại quản trị phần mềm nguồn mở giữa các cơ quan.']
  ], source:'Hilger (2026), Applying the cube to recent incidents, tr. 6.'},
  {title:'Phát hiện và đóng góp chính', cols:[
    {head:'PHÁT HIỆN TỪ PHÂN TÍCH', body:['Nhiều khung tập trung vào giai đoạn chuẩn bị và chịu đựng.','Cấp thành phần, hệ thống và lĩnh vực kỹ thuật thường được hướng dẫn rõ hơn.','Thích nghi, quy mô hệ sinh thái và yếu tố con người / thể chế còn ít được chú ý.']},
    {head:'ĐÓNG GÓP CỦA CUBE', body:['Tạo ngôn ngữ chung để đối chiếu kế hoạch, chính sách và đầu tư.','Giúp tổ chức nhìn ra khoảng trống và chọn năng lực cần ưu tiên.','Bổ sung góc nhìn cho các khung hiện có; không thay thế tiêu chuẩn hay hướng dẫn chuyên ngành.']}
  ], source:'Hilger (2026), Observations from the mapping; Implications for policy and governance, tr. 6–8.'},
  {title:'Kết luận, hạn chế và phạm vi tái lập', cols:[
    {head:'KẾT LUẬN', body:['Khả năng chống chịu mạng bao gồm chuẩn bị, duy trì hoạt động, phục hồi và thích nghi ở nhiều cấp độ.','Cube giúp tổ chức sắp xếp các năng lực và nhìn thấy điểm mù.']},
    {head:'HẠN CHẾ', body:['Chưa có thang đo chung cho 64 giao điểm.','Tác giả đề xuất cần kiểm chứng thực tế, phát triển chỉ số và công cụ hỗ trợ.']},
    {head:'NHÓM TÁI LẬP', body:['Tái lập cấu trúc Cube và diễn giải lại một trường hợp trong bài.','Đây là tái lập lý thuyết / cách áp dụng, không phải tái phân tích toàn bộ bộ tài liệu gốc.']}
  ], ref:'Hilger, R. P. (2026). From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity. Journal of Cybersecurity, 12(1), 1–10. doi:10.1093/cybsec/tyag011'}
];

function txShape(id, name, x,y,w,h, text, opt={}) {
  const font = opt.font || 'Cambria'; const size = opt.size || 1800; const color = opt.color || '000000';
  const bold = opt.bold ? '<a:b/>' : '';
  const align = opt.align ? `<a:pPr algn="${opt.align}"/>` : '';
  const paras = String(text).split('\n').map(line => `<a:p>${align}<a:r><a:rPr lang="vi-VN" sz="${size}" dirty="0">${bold}<a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="${font}"/><a:ea typeface="${font}"/><a:cs typeface="${font}"/></a:rPr><a:t xml:space="preserve">${esc(line)}</a:t></a:r><a:endParaRPr lang="vi-VN" sz="${size}"/></a:p>`).join('');
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${E(x)}" y="${E(y)}"/><a:ext cx="${E(w)}" cy="${E(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0" tIns="0" bIns="0" anchor="t"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`;
}
function lineShape(id,x1,y1,x2,y2,width=12700) {
  const x=Math.min(x1,x2), y=Math.min(y1,y2), cx=Math.abs(x2-x1), cy=Math.abs(y2-y1);
  const flipH=x2<x1?' flipH="1"':''; const flipV=y2<y1?' flipV="1"':'';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Rule ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${flipH}${flipV}><a:off x="${E(x)}" y="${E(y)}"/><a:ext cx="${E(cx)}" cy="${E(cy)}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${width}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:sp>`;
}
function rectShape(id,x,y,w,h,fill='FFFFFF',stroke='000000',sw=12700) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${E(x)}" y="${E(y)}"/><a:ext cx="${E(w)}" cy="${E(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill><a:ln w="${sw}"><a:solidFill><a:srgbClr val="${stroke}"/></a:solidFill></a:ln></p:spPr></p:sp>`;
}
function headerFooter(title,index,source='') {
  let s='';
  s+=txShape(2,'Running header',0.65,0.26,8.5,0.24,'JOURNAL OF CYBERSECURITY  ·  2026  ·  VOLUME 12, ISSUE 1',{size:950,font:'Cambria'});
  s+=lineShape(3,0.65,0.61,12.68,0.61,9000);
  s+=txShape(4,'Slide title',0.68,0.83,12.0,0.62,title,{size:2900,bold:true,font:'Cambria'});
  s+=lineShape(900,0.65,7.08,12.68,7.08,7000);
  if(source) s+=txShape(901,'Source',0.68,7.14,10.7,0.18,source,{size:800,font:'Cambria'});
  s+=txShape(902,'Page number',12.0,7.13,0.65,0.2,String(index).padStart(2,'0'),{size:900,font:'Cambria',align:'r'});
  return s;
}
function colContent(col,x,y,w,top=1.78) {
  let s=txShape(10+Math.round(x*10),'Section heading',x,top,w,0.33,col.head,{size:1400,bold:true,font:'Cambria'});
  s+=lineShape(50+Math.round(x*10),x,top+0.39,x+w,top+0.39,6000);
  const body=col.body.map(t=>'•  '+t).join('\n\n');
  s+=txShape(100+Math.round(x*10),'Section body',x,top+0.56,w,4.05,body,{size:1650,font:'Cambria'});
  return s;
}
function slideXml(s,index) {
  let shapes='';
  if (s.cover) {
    shapes += txShape(10,'Journal masthead',0.82,0.7,11.7,0.35,'JOURNAL OF CYBERSECURITY  |  RESEARCH PAPER',{size:1250,bold:true,font:'Cambria'});
    shapes += lineShape(11,0.82,1.18,12.45,1.18,12000);
    shapes += txShape(12,'Article title',0.82,1.65,11.1,1.65,s.title,{size:3400,bold:true,font:'Cambria'});
    shapes += txShape(13,'Article subtitle',0.84,3.48,10.2,0.8,s.subtitle,{size:2200,font:'Cambria'});
    shapes += lineShape(14,0.82,4.6,12.45,4.6,8000);
    shapes += txShape(15,'Author and journal',0.84,4.86,10.8,0.4,s.author,{size:1550,font:'Cambria'});
    shapes += txShape(16,'Presentation scope',0.84,5.7,10.9,0.55,s.abstract,{size:2100,bold:true,font:'Cambria'});
    shapes += txShape(17,'Scope note',0.84,6.35,10.8,0.4,s.note,{size:1250,font:'Cambria'});
    shapes += txShape(18,'Page number',12.0,7.13,0.65,0.2,'01',{size:900,font:'Cambria',align:'r'});
  } else {
    shapes += headerFooter(s.title,index,s.source||'');
    if (s.cols) {
      const n=s.cols.length, gap=0.36, totalW=11.95, w=(totalW-gap*(n-1))/n;
      s.cols.forEach((c,i)=>{ shapes+=colContent(c,0.68+i*(w+gap),1.82,w,1.82); });
    }
    if (s.diagram) {
      const xs=[0.78,4.75,8.72], w=3.62;
      s.axes.forEach((a,i)=>{
        shapes+=txShape(20+i,'Axis heading',xs[i],1.62,w,0.32,a[0],{size:1400,bold:true,font:'Cambria',align:'ctr'});
        shapes+=rectShape(30+i,xs[i],2.05,w,3.55,'FFFFFF','000000',14000);
        for(let j=0;j<4;j++){
          const yy=2.14+j*0.82;
          shapes+=txShape(40+i*10+j,'Axis category',xs[i]+0.16,yy,w-0.32,0.62,`${j+1}.  ${a[j+1]}`,{size:1900,font:'Cambria',align:'ctr'});
          if(j<3) shapes+=lineShape(60+i*10+j,xs[i]+0.2,yy+0.69,xs[i]+w-0.2,yy+0.69,5000);
        }
      });
      shapes+=txShape(80,'Cube explanation',0.8,5.95,11.8,0.55,'Mỗi giao điểm kết hợp một giai đoạn, một quy mô và một lĩnh vực năng lực.',{size:1750,font:'Cambria',align:'ctr'});
    }
    if (s.formula) {
      shapes+=txShape(20,'Cube formula',0.85,1.6,11.6,0.5,s.formula,{size:2450,bold:true,font:'Cambria',align:'ctr'});
      shapes+=lineShape(21,0.85,2.22,12.45,2.22,8000);
      s.examples.forEach((r,i)=>{
        const yy=2.45+i*1.32;
        shapes+=txShape(30+i*2,'Intersection',0.88,yy,3.3,0.7,r[0],{size:1350,bold:true,font:'Cambria'});
        shapes+=lineShape(40+i,4.25,yy,4.25,yy+0.75,9000);
        shapes+=txShape(50+i*2,'Assessment question',4.55,yy,7.85,0.76,r[1],{size:1800,font:'Cambria'});
      });
      shapes+=txShape(70,'Assessment note',0.88,6.45,11.4,0.42,s.note,{size:1200,font:'Cambria'});
    }
    if (s.case) {
      shapes+=txShape(20,'Incident description',0.84,1.57,11.5,0.8,s.incident,{size:1650,font:'Cambria'});
      shapes+=lineShape(21,0.84,2.42,12.4,2.42,8000);
      s.rows.forEach((r,i)=>{
        const yy=2.67+i*1.12;
        shapes+=txShape(30+i*2,'Case intersection',0.88,yy,3.35,0.72,r[0],{size:1350,bold:true,font:'Cambria'});
        shapes+=lineShape(40+i,4.35,yy,4.35,yy+0.68,8000);
        shapes+=txShape(50+i*2,'Case analysis',4.65,yy,7.65,0.78,r[1],{size:1700,font:'Cambria'});
      });
      shapes+=txShape(70,'Case takeaway',0.88,6.25,11.4,0.46,'Điểm nhấn: rủi ro lan qua phần mềm, con người và cách nhiều tổ chức cùng quản lý phụ thuộc.',{size:1450,bold:true,font:'Cambria'});
    }
    if (s.ref) {
      shapes+=txShape(80,'Reference',0.68,6.56,11.1,0.42,'Tài liệu gốc: '+s.ref,{size:850,font:'Cambria'});
    }
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

await fs.rm(work,{recursive:true,force:true});
await fs.mkdir(path.join(work,'ppt','slides','_rels'),{recursive:true});
await fs.mkdir(path.join(work,'ppt','_rels'),{recursive:true});
await fs.mkdir(path.join(work,'ppt','slideLayouts','_rels'),{recursive:true});
await fs.mkdir(path.join(work,'ppt','slideMasters','_rels'),{recursive:true});
await fs.mkdir(path.join(work,'ppt','theme'),{recursive:true});
await fs.mkdir(path.join(work,'_rels'),{recursive:true});
await fs.writeFile(path.join(work,'[Content_Types].xml'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${slides.map((_,i)=>`<Override PartName="/ppt/slides/slide${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`);
await fs.writeFile(path.join(work,'_rels','.rels'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
await fs.writeFile(path.join(work,'ppt','presentation.xml'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slides.map((_,i)=>`<p:sldId id="${256+i}" r:id="rId${i+2}"/>`).join('')}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="wide"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="vi-VN"/></a:defPPr></p:defaultTextStyle></p:presentation>`);
await fs.writeFile(path.join(work,'ppt','_rels','presentation.xml.rels'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>${slides.map((_,i)=>`<Relationship Id="rId${i+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i+1}.xml"/>`).join('')}</Relationships>`);
await fs.writeFile(path.join(work,'ppt','slideMasters','slideMaster1.xml'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap accent1="000000" accent2="333333" accent3="666666" accent4="999999" accent5="CCCCCC" accent6="FFFFFF" bg1="FFFFFF" bg2="FFFFFF" tx1="000000" tx2="333333" hlink="000000" folHlink="333333"/><p:sldLayoutIdLst><p:sldLayoutId id="1" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3000"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:defPPr><a:defRPr sz="1400"/></a:defPPr></p:otherStyle></p:txStyles></p:sldMaster>`);
await fs.writeFile(path.join(work,'ppt','slideMasters','_rels','slideMaster1.xml.rels'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`);
await fs.writeFile(path.join(work,'ppt','slideLayouts','slideLayout1.xml'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
await fs.writeFile(path.join(work,'ppt','slideLayouts','_rels','slideLayout1.xml.rels'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`);
await fs.writeFile(path.join(work,'ppt','theme','theme1.xml'),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Journal"><a:themeElements><a:clrScheme name="Mono"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="222222"/></a:dk2><a:lt2><a:srgbClr val="F5F5F5"/></a:lt2><a:accent1><a:srgbClr val="000000"/></a:accent1><a:accent2><a:srgbClr val="333333"/></a:accent2><a:accent3><a:srgbClr val="666666"/></a:accent3><a:accent4><a:srgbClr val="999999"/></a:accent4><a:accent5><a:srgbClr val="CCCCCC"/></a:accent5><a:accent6><a:srgbClr val="FFFFFF"/></a:accent6><a:hlink><a:srgbClr val="000000"/></a:hlink><a:folHlink><a:srgbClr val="333333"/></a:folHlink></a:clrScheme><a:fontScheme name="Cambria"><a:majorFont><a:latin typeface="Cambria"/><a:ea typeface="Cambria"/><a:cs typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Cambria"/><a:ea typeface="Cambria"/><a:cs typeface="Cambria"/></a:minorFont></a:fontScheme><a:fmtScheme name="Simple"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`);
for (let i=0;i<slides.length;i++) {
  await fs.writeFile(path.join(work,'ppt','slides',`slide${i+1}.xml`),slideXml(slides[i],i+1));
  await fs.writeFile(path.join(work,'ppt','slides','_rels',`slide${i+1}.xml.rels`),`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`);
}
await fs.mkdir(outDir,{recursive:true});
console.log(`Wrote OOXML source with ${slides.length} slides at ${work}`);
