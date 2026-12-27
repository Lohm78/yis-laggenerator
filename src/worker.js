import * as XLSX from 'xlsx';
const DROPBOX_URL = 'https://www.dropbox.com/scl/fi/77fp33sp4qjse2m3isygj/Trupp_position.xlsx?rlkey=z3z0gw4oi4mrnuxb8qngsym4m&dl=1';
const validDate=d=>typeof d==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(d)&&!Number.isNaN(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d;
const FALLBACK_PLAYERS=[{"name":"Adam Friman","pos":"Mittfältare"},{"name":"Adam Qvistgaard","pos":"Mittfältare"},{"name":"Albin Grahn","pos":"Back"},{"name":"Andreas Olsson","pos":"Målvakt"},{"name":"Axel Andreasson","pos":"Back"},{"name":"Charlie Johansson","pos":"Anfallare"},{"name":"Daniel Larsson","pos":"Back"},{"name":"David Korneliusson","pos":"Mittfältare"},{"name":"Denis Taku","pos":"Anfallare"},{"name":"Dilan Raouf","pos":"Mittfältare"},{"name":"Emil Andersson","pos":"Mittfältare"},{"name":"Emil Sjöstedt","pos":"Anfallare"},{"name":"Felix Stengarn","pos":"Back"},{"name":"Filip Andreasson","pos":"Back"},{"name":"Gabbe Nuur Mohamed","pos":"Anfallare"},{"name":"Noah Larsson","pos":"Anfallare"},{"name":"Jonas Berglund","pos":"Back"},{"name":"Kevin Dahlström","pos":"Back"},{"name":"Marco Oinonen","pos":"Back"},{"name":"Martin Sajovic","pos":"Back"},{"name":"Mattias Andrén","pos":"Back"},{"name":"Milo Stenfeldt","pos":"Back"},{"name":"Mohamad \"Mommo\" Salem","pos":"Anfallare"},{"name":"Oscar Olsson","pos":"Mittfältare"},{"name":"Pontus Berkefors","pos":"Målvakt"},{"name":"Pontus Ewen","pos":"Anfallare"},{"name":"Pontus Wallin","pos":"Mittfältare"},{"name":"Samuel Henriksson","pos":"Målvakt"},{"name":"Steffen Hjort Sörensen","pos":"Mittfältare"},{"name":"Tim Boskic","pos":"Mittfältare"},{"name":"Tim Karlsson","pos":"Anfallare"}];
const positions = {B:'Back',M:'Mittfältare',A:'Anfallare',MV:'Målvakt'};
const json = (body,status=200)=>new Response(JSON.stringify(body),{status,headers:{'content-type':'application/json; charset=utf-8','cache-control':'no-store','x-content-type-options':'nosniff'}});
export default {async fetch(request,env){
  const url=new URL(request.url);
  if(url.pathname==='/franvaro')return env.ASSETS.fetch(new Request(new URL('/franvaro.html',url),request));
    if(url.pathname==='/api/franvaro'){
      if(!env.DB)return json({error:'D1-databasen DB saknas'},503);
      if(request.method==='GET'){
        const date=url.searchParams.get('date');if(!validDate(date))return json({error:'Ogiltigt datum'},400);
        const {results}=await env.DB.prepare('SELECT name FROM absence WHERE date = ? AND absent = 1').bind(date).all();
        return json({absent:results.map(x=>x.name)});
      }
      if(request.method==='POST'){
        let body;try{body=await request.json()}catch{return json({error:'Ogiltig JSON'},400)}
        const {name,date,absent,reason=''}=body||{};
        if(!validDate(date)||typeof name!=='string'||name.length>120||typeof absent!=='boolean'||typeof reason!=='string'||reason.length>100)return json({error:'Ogiltiga uppgifter'},400);
        // Validate against the bundled roster. Update this list when the squad changes.
        if(!FALLBACK_PLAYERS.some(p=>p.name===name))return json({error:'Spelaren finns inte i truppen'},400);
        await env.DB.prepare('INSERT INTO absence (date,name,absent,reason,updated_at) VALUES (?,?,?,?,CURRENT_TIMESTAMP) ON CONFLICT(date,name) DO UPDATE SET absent=excluded.absent,reason=excluded.reason,updated_at=CURRENT_TIMESTAMP').bind(date,name,absent?1:0,reason).run();
        return json({ok:true});
      }
      return json({error:'Metoden stöds inte'},405);
    }
    if(url.pathname!=='/api/trupp')return env.ASSETS.fetch(request);
  if(request.method!=='GET')return json({error:'Metoden stöds inte'},405);
  try{
    const response=await fetch(env.DROPBOX_TRUPP_URL||DROPBOX_URL,{redirect:'follow',signal:AbortSignal.timeout(15000)});
    if(!response.ok)throw Error('Dropbox svarade '+response.status);
    const bytes=await response.arrayBuffer();
    if(bytes.byteLength>3000000)throw Error('Excel-filen är för stor');
    const b=new Uint8Array(bytes);if(b[0]!==80||b[1]!==75)throw Error('Dropbox returnerade inte en Excel-fil. Kontrollera delningslänken.');
    const workbook=XLSX.read(bytes,{type:'array'});
    const sheet=workbook.Sheets[workbook.SheetNames[0]];
    if(!sheet)throw Error('Inget kalkylblad hittades');
    const rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:''});
    const players=[];
    for(let i=0;i<rows.length;i++){
      const cells=rows[i].map(x=>String(x??'').trim());
      if(!cells.some(Boolean))continue;
      let name='',code='';
      if(cells.length>=2&&/^(MV|B|M|A)$/i.test(cells[1])){name=cells[0];code=cells[1];}
      else {const m=cells[0].match(/^(.+?)\s*[,;]\s*(MV|B|M|A)$/i);if(m){name=m[1];code=m[2];}}
      if(!name||!code){if(i===0&&/namn|spelare/i.test(cells.join(' ')))continue;throw Error('Fel på rad '+(i+1)+'. Använd Namn, Position (B/M/A/MV).');}
      players.push({name,pos:positions[code.toUpperCase()]});
    }
    if(!players.length)throw Error('Inga spelare hittades');
    if(new Set(players.map(p=>p.name.toLocaleLowerCase('sv-SE'))).size!==players.length)throw Error('Dubbletter i trupplistan');
    return json({players});
  }catch(e){return json({players:FALLBACK_PLAYERS,source:'bundled-fallback',warning:'Dropbox kunde inte hämtas'});}
}};
