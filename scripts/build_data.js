/* Builds the dashboard's built-in data from the master Excel in Azure.
   Runs inside GitHub Actions. The Azure link comes from the secret MASTER_SAS_URL and is never written to the page.
   The reading code below is the same code the dashboard uses (readTable, buildData). */
'use strict';
const XLSX=require('xlsx');
function readTable(buf,url,sheet){const isCsv=/\.csv(\?|$)/i.test(url);
 const wb=isCsv?XLSX.read(new TextDecoder().decode(buf),{type:'string',dense:true,raw:false}):XLSX.read(buf,{type:'array',dense:true,sheets:sheet?[sheet]:undefined});
 let name=sheet&&wb.Sheets[sheet]?sheet:wb.SheetNames[0];if(sheet&&!wb.Sheets[sheet]&&!isCsv){const wb2=XLSX.read(buf,{type:'array',dense:true,sheets:0});return XLSX.utils.sheet_to_json(wb2.Sheets[wb2.SheetNames[0]],{header:1,defval:null,raw:true})}
 return XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:null,raw:true})}

const NORM=s=>String(s==null?'':s).toLowerCase().replace(/[^a-z0-9%]/g,'');
const MAIN_FIELDS={company:['Company Name'],year:['Fiscal Year','Year'],sector:['Industry_Final','Revised Industry'],l2:['Revised_Industry_L2'],l3:['Revised_Industry_L3'],csize:['Company-size'],turnover:['Total_Turnover'],
 n50:['Nifty-50'],nn50:['Nifty-next 50'],n100:['Nifty-100'],n200:['Nifty-200'],n500:['Nifty-500'],
 fr:['Female rep'],tw:['Total Workforce','Total_Workforce_'],ww:['Women workforce'],
 fep:['Female Employees - Permanent _Nos'],fen:['Female Employees - Other than Permanent _Nos'],mep:['Male Employees - Permanent _Nos'],men:['Male Employees - Other than Permanent _Nos'],
 fwp:['Female Workers - Permanent _Nos'],fwn:['Female Workers - Other than Permanent _Nos'],mwp:['Male Workers - Permanent _Nos'],mwn:['Male Workers - Other than Permanent _Nos'],
 fepP:['Female Employees - Permanent _%'],fenP:['Female Employees - Other than Permanent _%'],fwpP:['Female Workers - Permanent _%'],fwnP:['Female Workers - Other than Permanent _%'],
 fte:['Female - Total employees_Nos'],ete:['Employees - Total employees _Nos'],tws:['Total Workers _Nos'],bt:['BoD_Total'],bf:['Female BoD_Nos'],kt:['KMP _Total'],kf:['Female KMP _Nos','Female KMP_Nos'],
 rkf:['KMP_Female_MR/S-W'],rkm:['KMP_Male_MR/S-W'],ref:['Employees other than BoD & KMP __Female_MR/S-W'],rem:['Employees other than BoD & KMP __Male_MR/S-W'],rwf:['Workers_Female_MR/S-W'],rwm:['Workers_Male_MR/S-W'],
 tref:['TR Employees - Female _ Permanent _%'],trem:['TR Employees - Male _Permanent _%'],trwf:['TR Workers - Female _ Permanent _%'],trwm:['TR Workers - Male _Permanent _%'],
 rwrf:['ReturnToWorkRate Female - Employees_Permanent_%'],rwrm:['RWR Male - Employees_Permanent_%'],rrf:['RetentionRate Female - Employees_Permanent_%','Retention Rate Female - Employees_Permanent_%'],rrm:['RR Male - Employees_Permanent_%'],
 mbe:['MB Female - Employees_Permanent _%'],mbw:['MB Female - Workers_Permanent _%'],pbe:['PB Male - Employees_Permanent _%'],pbw:['PB Male - Workers_Permanent _%'],dce:['DCF TOTAL - Employees_Permanent _%'],dcw:['DCF TOTAL - Workers_Permanent _%'],
 mbeN:['MaternityB Female - Employees_Permanent _Nos'],mbwN:['MB Female - Workers_Permanent _Nos'],pbeN:['PB Male - Employees_Permanent _Nos'],pbwN:['PB Male - Workers_Permanent _Nos'],dceN:['DCF TOTAL - Employees_Permanent _Nos'],dcwN:['DCF TOTAL - Workers_Permanent _Nos'],
  /* complaints & POSH, read from the main database. Current year of each row: _2024-25 for FY2024-25 onwards; complaints for FY2023-24 rows sit in _2023-24 */
  shfA:['Total Complaint_Sexual_Harassment_Filed_2024-25'],shfB:['Total Complaint_Sexual_Harassment_Filed_2023-24'],shpA:['Pending Resolution_Sexual_Harassment_Filed_2024-25'],shpB:['Pending Resolution_Sexual_Harassment_Filed_2023-24'],
  difA:['Total Complaint_Discrimination_at_workplace_Filed_2024-25'],difB:['Total Complaint_Discrimination_at_workplace_Filed_2023-24'],dipA:['Pending Resolution_Discrimination_at_workplace_Filed_2024-25'],dipB:['Pending Resolution_Discrimination_at_workplace_Filed_2023-24'],
  phfA:['Total Complaint_Reported under POSH_2024-25'],phuA:['POSH Complaints Upheld_2024-25']};
const POSH_FIELDS={company:['Company_Name','Company Name'],year:['Year','Fiscal Year'],sector:['Revised Industry','Industry_Final'],shf:['Total Complaint_Sexual_Harassment_Filed'],shp:['Pending Resolution_Sexual_Harassment_Filed'],dif:['Total Complaint_Discrimination_at_workplace_Filed'],dip:['Pending Resolution_Discrimination_at_workplace_Filed'],phf:['Total Complaint_Reported under POSH'],phu:['POSH Complaints Upheld']};
function mapHeader(hdr,fields,label){const nh=hdr.map(NORM);const ix={},miss=[];for(const k in fields){let j=-1;for(const a of fields[k]){j=nh.indexOf(NORM(a));if(j>=0)break}if(j<0)miss.push(fields[k][0]);ix[k]=j}
 if(miss.length)throw new Error(label+' is missing column(s): '+miss.join('; '));return ix}
const toNum=v=>{if(v==null||v==='')return null;if(typeof v==='number')return isFinite(v)?v:null;const n=parseFloat(String(v).replace(/,/g,''));return isFinite(n)?n:null};
const toStr=v=>v==null?'':String(v).trim();
function buildData(mainA,poshA,snap){
 let h=0;while(h<Math.min(10,mainA.length)&&!mainA[h].some(c=>NORM(c)==='companyname'))h++;if(h>=Math.min(10,mainA.length))throw new Error('main data: header row with "Company Name" not found');
 const ix=mapHeader(mainA[h],MAIN_FIELDS,'Main data');const rows=mainA.slice(h+1).filter(r=>r&&toStr(r[ix.company])!==''&&toStr(r[ix.year])!=='');
 if(rows.length<100)throw new Error('main data has only '+rows.length+' rows');
 const uniq=(f)=>[...new Set(rows.map(f).filter(s=>s!==''))].sort();
 const years=uniq(r=>toStr(r[ix.year]));const sectors=uniq(r=>toStr(r[ix.sector]).toUpperCase());const l2=uniq(r=>toStr(r[ix.l2])),l3=uniq(r=>toStr(r[ix.l3])),companies=uniq(r=>toStr(r[ix.company]));
 const mk=a=>{const m=new Map();a.forEach((v,i)=>m.set(v,i));return v=>m.has(v)?m.get(v):-1};
 const fy=mk(years),fs=mk(sectors),f2=mk(l2),f3=mk(l3),fc=mk(companies);
 const SIZES=['Less than 500','500-2000','2000-5000','5000-20000','More than 20000'],TO=['Less than 1 billion','1-50 billion','50-500 billion','500-1,000 billion','Greater than 1,000 billion'];
 const sz=n=>n==null?-1:n<500?0:n<=2000?1:n<=5000?2:n<=20000?3:4;const to=n=>n==null?-1:n>=1e12?4:n>=5e11?3:n>=5e10?2:n>=1e9?1:0;
 const yes=v=>toStr(v).toLowerCase()==='yes';
 const cols={c:[],y:[],s:[],l2:[],l3:[],sz:[],to:[],nx:[]};const NUMK=Object.keys(MAIN_FIELDS).filter(k=>!['company','year','sector','l2','l3','csize','turnover','n50','nn50','n100','n200','n500'].includes(k));NUMK.forEach(k=>cols[k]=[]);
 for(const r of rows){cols.c.push(fc(toStr(r[ix.company])));cols.y.push(fy(toStr(r[ix.year])));cols.s.push(fs(toStr(r[ix.sector]).toUpperCase()));cols.l2.push(f2(toStr(r[ix.l2])));cols.l3.push(f3(toStr(r[ix.l3])));
  cols.sz.push(sz(toNum(r[ix.csize])));cols.to.push(to(toNum(r[ix.turnover])));cols.nx.push((yes(r[ix.n50])?1:0)|(yes(r[ix.nn50])?2:0)|(yes(r[ix.n100])?4:0)|(yes(r[ix.n200])?8:0)|(yes(r[ix.n500])?16:0));
  for(const k of NUMK)cols[k].push(toNum(r[ix[k]]))}
 const P=['shf','shp','dif','dip','phf','phu'];let unmatched=[];
  /* pick each row's own-year column: FY2024-25 onwards -> _2024-25; FY2023-24 -> _2023-24 for complaints, _2024-25 for POSH; earlier years -> none */
  rows.forEach((r,i)=>{const y=toStr(r[ix.year]);P.forEach(k=>{if(i===0)cols[k]=[];const A=cols[k+'A'],B=cols[k+'B'];let v=null;
   if(y>='2024-25')v=A[i];else if(y==='2023-24')v=B?B[i]:A[i];cols[k].push(v)})});
  P.forEach(k=>{delete cols[k+'A'];delete cols[k+'B']});
 return {years,sectors,l2,l3,companies,sizes:SIZES,turnover:TO,indices:['Nifty-50','Nifty-next 50','Nifty-100','Nifty-200','Nifty-500'],n:rows.length,cols,posh_unmatched:unmatched,reporting:snap.reporting}}

const fs=require('fs'),zlib=require('zlib');
const warn=m=>console.log('::warning::'+m);
(async()=>{
  const page=fs.readFileSync('index.html','utf8');
  const m=page.match(/const PACK="([A-Za-z0-9+/=]+)"/);
  if(!m)throw new Error('index.html: built-in data (PACK) not found');
  const old=JSON.parse(zlib.gunzipSync(Buffer.from(m[1],'base64')));
  let out=page;
  const url=process.env.MASTER_SAS_URL;
  if(!url){warn('Secret MASTER_SAS_URL is not set: publishing with the data already in index.html');}
  else{
    try{
      const r=await fetch(url);
      if(!r.ok)throw new Error('Azure returned HTTP '+r.status+' (check that the link in the secret is valid and not expired)');
      const buf=new Uint8Array(await r.arrayBuffer());
      const D=buildData(readTable(buf,new URL(url).pathname,'Data'),null,{reporting:old.reporting});
      for(const k of ['ete','tws'])delete D.cols[k];           /* not shown on the dashboard */
      /* safety checks: never replace good data with a broken upload */
      if(D.n<0.8*old.n)throw new Error(`new data has ${D.n} rows, far fewer than the ${old.n} already published`);
      if(D.years.length<old.years.length)throw new Error('new data has fewer years than the published data');
      const pack=zlib.gzipSync(Buffer.from(JSON.stringify(D)),{level:9}).toString('base64');
      if(pack===m[1])console.log('Data unchanged.');
      else{
        const ver='data-'+require('crypto').createHash('sha256').update(pack).digest('hex').slice(0,12);
        out=page.replace(m[1],()=>pack).replace(/VERSION:"[^"]*"/,`VERSION:"${ver}"`);
        console.log(`Data updated: ${D.n} rows, ${D.companies.length} companies, years ${D.years[0]} to ${D.years[D.years.length-1]}.`);
      }
    }catch(e){warn('Could not refresh data, publishing the data already in index.html. Reason: '+e.message);}
  }
  fs.mkdirSync('_site',{recursive:true});
  fs.writeFileSync('_site/index.html',out);
  for(const f of fs.readdirSync('.'))
    if(!f.startsWith('.')&&!['_site','scripts','node_modules','index.html','README.md','package.json','package-lock.json'].includes(f)&&fs.statSync(f).isFile())fs.copyFileSync(f,'_site/'+f);
})().catch(e=>{console.error(e);process.exit(1)});
