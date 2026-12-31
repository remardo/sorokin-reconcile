export const MAX_ROWS=10000,MAX_COLS=100,MAX_FILE=5*1024*1024;
export const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
export function cents(value){
 if(typeof value==='number'){const scaled=value*100;if(!Number.isFinite(value)||Math.abs(value)>1e12||Math.abs(scaled-Math.round(scaled))>Math.max(1,Math.abs(scaled))*Number.EPSILON*2)throw Error('Сумма должна иметь не больше двух знаков после запятой.');return BigInt(Math.round(scaled));}
 let s=String(value??'').trim().replace(/[\s\u00a0\u202f]/g,'').replace(/(?:₽|руб\.?|RUB)$/i,'');
 if(/^\(.*\)$/.test(s))s='-'+s.slice(1,-1);
 if(!/^[+-]?\d{1,13}(?:[.,]\d{1,2})?$/.test(s))throw Error('Нужна сумма в рублях, например 1250,50 или -300.');
 const negative=s.startsWith('-');s=s.replace(/^[+-]/,'');const [whole,fraction='']=s.split(/[.,]/);const n=BigInt(whole)*100n+BigInt(fraction.padEnd(2,'0'));if(n>100000000000000n)throw Error('Сумма одной строки больше 1 трлн ₽.');return negative?-n:n;
}
export function money(value){const n=value<0n?-value:value;return (value<0n?'-':'')+new Intl.NumberFormat('ru-RU').format(n/100n)+','+(n%100n).toString().padStart(2,'0');}
export function decimalString(value){const n=value<0n?-value:value;return (value<0n?'-':'')+(n/100n).toString()+','+(n%100n).toString().padStart(2,'0');}
export function keyText(value,options){let s=String(value??'');if(options.trim)s=s.trim();if(options.ignoreCase)s=s.toLocaleLowerCase('ru');return s;}
export function aggregate(matrix,mapping,options={},label='Таблица'){
 if(!Array.isArray(matrix)||matrix.length>MAX_ROWS+100)throw Error('В таблице больше 10 000 строк данных.');
 const header=Number(mapping.header??1),key=Number(mapping.key),amount=Number(mapping.amount),party=Number(mapping.party??-1);
 if(!Number.isInteger(header)||header<1||header>100||header>matrix.length)throw Error('Укажите существующую строку заголовков от 1 до 100.');
 if(!Number.isInteger(key)||!Number.isInteger(amount)||key<0||amount<0||key===amount||key>=MAX_COLS||amount>=MAX_COLS)throw Error('Выберите разные колонки номера документа и суммы.');
 if(party>=0&&(party===key||party===amount||party>=MAX_COLS))throw Error('Контрагент должен находиться в отдельной колонке.');
 const groups=new Map(),errors=[];let total=0n,count=0,blank=0;
 for(let index=header;index<matrix.length;index++){
  const row=matrix[index];if(row.every(v=>v===''||v===null||v===undefined)){blank++;continue;}count++;if(count>MAX_ROWS)throw Error('В таблице больше 10 000 строк данных.');
  const rawKey=String(row[key]??''),rawParty=party>=0?String(row[party]??''):'';
  const normalized=keyText(rawKey,options),normalizedParty=keyText(rawParty,options);
  if(!normalized.trim()||(party>=0&&!normalizedParty.trim())){errors.push({row:index+1,message:'Пустой номер документа или контрагент.'});continue;}
  let value;try{value=cents(row[amount]);}catch(e){errors.push({row:index+1,message:e.message});continue;}
  if(options.invert)value=-value;
  const id=JSON.stringify([normalized,normalizedParty]);
  if(!groups.has(id))groups.set(id,{id,key:rawKey,party:rawParty,sum:0n,rows:[]});const group=groups.get(id);group.sum+=value;group.rows.push({row:index+1,key:rawKey,party:rawParty,original:row[amount],amount:value});total+=value;
 }
 return {groups,errors,total,count,blank,label};
}
export function reconcile(left,right,options={}){
 if(left.errors.length||right.errors.length)throw Error('Исправьте строки с ошибками перед сверкой.');
 const tolerance=cents(options.tolerance??'0');if(tolerance<0n)throw Error('Допуск не может быть отрицательным.');
 const ids=new Set([...left.groups.keys(),...right.groups.keys()]);const rows=[];const counts={match:0,difference:0,left:0,right:0};
 for(const id of ids){const l=left.groups.get(id),r=right.groups.get(id);const difference=(l?.sum??0n)-(r?.sum??0n);const status=!r?'left':!l?'right':(difference<0n?-difference:difference)<=tolerance?'match':'difference';counts[status]++;rows.push({id,key:(l||r).key,party:(l||r).party,left:l?.sum??null,right:r?.sum??null,difference,status,leftRows:l?.rows??[],rightRows:r?.rows??[]});}
 return {rows,counts,leftTotal:left.total,rightTotal:right.total,difference:left.total-right.total,tolerance,leftCount:left.count,rightCount:right.count};
}
export const statusLabel={match:'Совпало',difference:'Расхождение',left:'Только у нас',right:'Только у контрагента'};
export const safeCSV=value=>/^[\s]*[=+@-]/.test(String(value))?"'"+value:String(value);
export function reportRows(result){return [['Документ','Контрагент','Наша сумма, ₽','Сумма контрагента, ₽','Разница, ₽','Статус','Наши строки','Строки контрагента'],...result.rows.map(r=>[r.key,r.party,r.left===null?'':decimalString(r.left),r.right===null?'':decimalString(r.right),decimalString(r.difference),statusLabel[r.status],r.leftRows.map(x=>x.row).join(', '),r.rightRows.map(x=>x.row).join(', ')])];}
export function inspectZip(buffer){const v=new DataView(buffer);let end=-1;for(let i=buffer.byteLength-22;i>=Math.max(0,buffer.byteLength-65557);i--)if(v.getUint32(i,true)===0x06054b50&&i+22+v.getUint16(i+20,true)===buffer.byteLength){end=i;break;}if(end<0)throw Error('Повреждённый XLSX. Сохраните таблицу заново.');const count=v.getUint16(end+10,true),offset=v.getUint32(end+16,true),size=v.getUint32(end+12,true);if(count>1000||offset+size>end)throw Error('Слишком сложный XLSX. Сохраните нужный лист в CSV.');let pos=offset,total=0;for(let i=0;i<count;i++){if(pos+46>end||v.getUint32(pos,true)!==0x02014b50)throw Error('Повреждённый XLSX.');const compressed=v.getUint32(pos+20,true),uncompressed=v.getUint32(pos+24,true);total+=uncompressed;if(uncompressed>30e6||total>60e6||uncompressed>Math.max(1,compressed)*300||v.getUint16(pos+8,true)&1)throw Error('XLSX защищён или слишком велик после распаковки. Используйте CSV.');pos+=46+v.getUint16(pos+28,true)+v.getUint16(pos+30,true)+v.getUint16(pos+32,true);if(pos>offset+size)throw Error('Повреждённый XLSX.');}if(pos!==offset+size)throw Error('Повреждённый XLSX.');}
