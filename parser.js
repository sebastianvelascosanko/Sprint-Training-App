function parsePlan(wb,XLSX,fileName){
  const DAYS={mandag:1,tirsdag:2,onsdag:3,torsdag:4,fredag:5,"lørdag":6,"søndag":0,
    monday:1,tuesday:2,wednesday:3,thursday:4,friday:5,saturday:6,sunday:0};
  const KNOWN={langsprint:["long","Long sprint"],kortsprint:["short","Short sprint"],"hæk":["hurdles","Hurdles"]};
  const s=v=>v==null?"":String(v).replace(/\s+/g," ").trim();
  const pad=n=>String(n).padStart(2,"0");
  const isoD=(y,m,d)=>`${y}-${pad(m)}-${pad(d)}`;
  function grid(ws,fill){
    const R=XLSX.utils.decode_range(ws["!ref"]||"A1:A1"),rows=[];
    for(let r=0;r<=R.e.r;r++){const row=[];for(let c=0;c<=R.e.c;c++){const x=ws[XLSX.utils.encode_cell({r,c})];row.push(x?{v:x.v,t:x.t,w:s(x.w!=null?x.w:x.v)}:null)}rows.push(row)}
    if(fill)for(const m of ws["!merges"]||[]){const v=rows[m.s.r]&&rows[m.s.r][m.s.c];for(let r=m.s.r;r<=m.e.r;r++)for(let c=m.s.c;c<=m.e.c;c++)if(rows[r]&&!rows[r][c])rows[r][c]=v}
    return rows;
  }
  const T=x=>x?x.w:"";
  let lastDate=null;
  function toIso(cell,dow){
    if(!cell)return "";
    if(cell.t==="n"&&cell.v>20000&&cell.v<80000){const p=XLSX.SSF.parse_date_code(cell.v);return isoD(p.y,p.m,p.d)}
    if(cell.t==="d"&&cell.v instanceof Date)return isoD(cell.v.getFullYear(),cell.v.getMonth()+1,cell.v.getDate());
    const m=T(cell).match(/^(\d{1,2})[\/.\-](\d{1,2})(?:[\/.\-](\d{2,4}))?$/);
    if(!m)return "";
    const d=+m[1],mo=+m[2];
    if(m[3]){let y=+m[3];if(y<100)y+=2000;return isoD(y,mo,d)}
    const ref=lastDate?+lastDate.slice(0,4):new Date().getFullYear();
    for(const y of [ref,ref+1,ref-1]){const dt=new Date(y,mo-1,d);if(dt.getDay()===dow&&(!lastDate||isoD(y,mo,d)>=lastDate))return isoD(y,mo,d)}
    return "";
  }
  const groups=[],days={},w={},ph={};
  for(const name of wb.SheetNames){
    const ws=wb.Sheets[name],low=name.trim().toLowerCase();
    if(!ws||!ws["!ref"])continue;
    if(DAYS[low]!==undefined){
      const rows=grid(ws,false),W={};let cur=null,col=null,mobc=-1;
      for(const r of rows){
        const a=T(r[0]),f=re=>r.findIndex(c=>re.test(T(c)));
        const hm=a.match(/\b([ABC])$/);
        if(hm&&f(/exc?er|øvelse/i)>=0){
          cur=hm[1];W[cur]={ex:[],mob:[]};
          col={ex:f(/exc?er|øvelse/i),sets:f(/sets|reps/i),load:f(/load|belast/i),focus:f(/focus|fokus/i),desc:f(/descr|beskriv/i)};
          const mc=f(/mobility|mobilitet/i);if(mc>=0)mobc=mc;
          continue;
        }
        if(!cur)continue;
        const g=i=>i>=0?T(r[i]):"";
        const id=g(col.ex-1);
        if(/^\d+[A-Z]?$/.test(id)&&g(col.ex))W[cur].ex.push([id,g(col.ex),g(col.sets),g(col.load),g(col.focus),g(col.desc)]);
        if(mobc>=0&&g(mobc)&&!/^mobility|mobilitet/i.test(g(mobc)))W[cur].mob.push([g(mobc),g(mobc+1)]);
      }
      if(Object.keys(W).length)w[String(DAYS[low])]=W;
      continue;
    }
    const rows=grid(ws,false);
    const dayRows=rows.filter(r=>DAYS[T(r[0]).toLowerCase()]!==undefined&&r[1]);
    if(dayRows.length>=7){
      const hdr=rows.slice(0,5).find(r=>r.some(c=>/program/i.test(T(c))))||[];
      let pc=hdr.findIndex(c=>/program/i.test(T(c)));if(pc<0)pc=2;
      let nc=hdr.findIndex(c=>/focus|fokus|note/i.test(T(c)));if(nc<0)nc=pc+1;
      const [key,label]=KNOWN[low]||[low.normalize("NFKD").replace(/[^a-z0-9]+/g,"-").replace(/^-|-$/g,"")||("g"+groups.length),name.trim()];
      groups.push([key,label]);
      let wk=null,cyc="";lastDate=null;
      for(const r of rows){
        const a=T(r[0]),m=a.match(/^uge\s*(\d+)/i)||a.match(/^week\s*(\d+)/i);
        if(m){wk=+m[1];cyc="";for(const c of r.slice(1)){if(/^[ABC]$/.test(T(c))){cyc=T(c);break}}continue}
        const dow=DAYS[a.toLowerCase()];if(dow===undefined)continue;
        const date=toIso(r[1],dow);if(!date)continue;lastDate=date;
        const e=days[date]=days[date]||{d:date,w:wk,c:cyc,p:{},n:{}};
        if(e.w==null)e.w=wk;if(cyc&&!e.c)e.c=cyc;
        const p=T(r[pc]),n=T(r[nc]);if(p)e.p[key]=p;if(n)e.n[key]=n;
      }
      continue;
    }
    const full=grid(ws,true);
    const wr=full.find(r=>/^uge\s*nr|^week/i.test(T(r[0]))),pr=full.find(r=>/phase|fase/i.test(T(r[0])));
    if(wr&&pr)for(let c=1;c<wr.length;c++){
      const k=parseInt(T(wr[c]),10),v=T(pr[c]);
      if(k&&v&&!/^fri$/i.test(v)&&!(k in ph))ph[k]=v.charAt(0).toUpperCase()+v.slice(1).toLowerCase();
    }
  }
  const list=Object.values(days).sort((a,b)=>a.d<b.d?-1:1);
  if(!groups.length||list.length<7)throw new Error("Couldn't find the training calendar tabs (a Week / Date / Program layout with Mandag, Tirsdag… rows).");
  const t=new Date();
  return {v:2,title:(fileName||"Training plan").replace(/\.(xlsx|xlsm|xls|ods)$/i,"").trim(),source:fileName||"",
    updated:isoD(t.getFullYear(),t.getMonth()+1,t.getDate()),groups,days:list,w,ph};
}
