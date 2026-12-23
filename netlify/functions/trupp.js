const ExcelJS = require('exceljs');
const DROPBOX_URL = 'https://www.dropbox.com/scl/fi/77fp33sp4qjse2m3isygj/Trupp_position.xlsx?rlkey=z3z0gw4oi4mrnuxb8qngsym4m&st=1l4jfawc&dl=1';
const positions = {B:'Back',M:'Mittfältare',A:'Anfallare',MV:'Målvakt'};
exports.handler = async () => {
  try {
    const url = process.env.DROPBOX_TRUPP_URL || DROPBOX_URL;
    const response = await fetch(url, {headers:{'User-Agent':'YIS-Laggenerator/1.0'},signal:AbortSignal.timeout(15000)});
    if (!response.ok) throw new Error('Dropbox svarade med status '+response.status);
    const buffer = Buffer.from(await response.arrayBuffer());
    if(buffer.length > 3_000_000) throw new Error('Excel-filen är för stor');
    if(buffer.subarray(0,2).toString() !== 'PK') throw new Error('Dropbox skickade inte en Excel-fil. Kontrollera delningslänken.');
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(buffer);
    const sheet = book.worksheets[0];
    if(!sheet) throw new Error('Excel-filen saknar blad');
    const players=[];
    sheet.eachRow(row=>{
      const value=row.getCell(1).text.trim();
      if(!value) return;
      const match=value.match(/^(.+),\s*(MV|B|M|A)\s*$/i);
      if(!match) throw new Error('Fel på rad '+row.number+': förväntar Namn, B/M/A/MV');
      players.push({name:match[1].trim(),pos:positions[match[2].toUpperCase()]});
    });
    if(!players.length) throw new Error('Inga spelare hittades');
    const names=players.map(p=>p.name.toLocaleLowerCase('sv-SE'));
    if(new Set(names).size!==names.length)throw new Error('Dubbletter i trupplistan');
    return {statusCode:200,headers:{'Content-Type':'application/json; charset=utf-8','Cache-Control':'no-store'},body:JSON.stringify({players})};
  }catch(error){
    console.error('Truppsynk misslyckades:',error.message);
    return {statusCode:502,headers:{'Content-Type':'application/json; charset=utf-8','Cache-Control':'no-store'},body:JSON.stringify({error:error.message})};
  }
};
