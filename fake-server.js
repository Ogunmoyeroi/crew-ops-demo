window.__calls=[];
const _f=window.fetch;
window.fetch=async function(url,opt){
  if(opt&&opt.method==='POST'){ const b=JSON.parse(opt.body); window.__calls.push(b.fn); 
    const h=(window.MOCK||{})[b.fn]; const v=h?h(...b.args):null;
    return new Response(JSON.stringify(h?{ok:true,v}:{ok:false,error:'mock: '+b.fn}),{status:200,headers:{'Content-Type':'application/json'}});}
  return _f(url,opt);
};
(function(){
const today=new Date(); const dk=today.toISOString().slice(0,10);
const label=today.toLocaleDateString('en-US',{weekday:'long',month:'numeric',day:'numeric'});
const job=(n,contract,name,delPu,addr,time,size,groups,status,extra)=>Object.assign({key:dk+'|'+contract+'|'+n,contract:String(contract),jobName:name,delPu,address:addr,status,empTime:time,custArrival:'',timing:'',flags:[],contacts:[{name:'Event planner',phone:'(555) 555-0142'}],notes:'Gate code at front desk. Park on the service drive.',dayOf:'',load:{size,groups:groups.map(g=>({name:g}))},movedFrom:'',shareKey:'',shareVehicle:'',sharedWith:null,handoff:null},extra||{});
const V=(vehicle,crew,jobs,truck,team)=>({vehicle,crewText:crew,trailer:'',crewNames:crew.split(' '),starts:null,team:team||'Truck',truck,pits:[],checkout:null,load:{points:30,size:'Mid'},jobs,stops:[]});
window.MOCK_JOBS={dateKey:dk,label,found:true,canReport:true,past:false,pitLong:30,version:'v1',names:['Alex','Jordan','Casey','Riley','Morgan','Taylor','Robin','Parker'],truckColors:{'BT1':'#1f6feb','BT2':'#2b8a3e','PT1':'#d9480f'},truckFormer:{},loadChecks:true,tasksOpen:3,shopDue:1,loadCheckBlock:false,runbacksOpen:[],me:'Alex',meSigned:true,psMode:'delivery',signMode:false,gsLinks:false,
 vehicles:[
  V('BT1','Alex Jordan Casey',[job(1,100000042,'Riverside Wedding','DEL','12 Lakeview Dr, Springfield','8 AM','Large',['Tents','Tables','Chairs','Lighting & power'],'Completed',{site:{arrive:'08:52',leave:'11:40'},lc:{loaded:{by:'Jordan',at:'6:40 AM'},verified:{by:'Morgan',at:'6:55 AM'}}}),
     job(2,100000017,'Oakview School Gala','DEL','400 Campus Rd, Springfield','1 PM','Mid',['Tables','Linens','Bars & lounge'],'Pending',{site:{arrive:'13:05'}}),
     job(3,100000088,'Hartwell Birthday','PU','9 Example Ln, Springfield','5 PM','Light',['Chairs','Tables'],'Pending')],
     {driver:'Alex',timeOut:'7:10 AM',timeOut24:'07:10',mileageOut:'48211',timeIn:'',mileageIn:'',miles:'',hours:'',notes:'',pauses:[],paused:false,pausedMin:0,fueled:'Yes',hasFuelPhoto:true,hasBackPhoto:true,uniform:'Yes'}),
  V('BT2','Riley Morgan',[job(4,100000051,'Maple Street Block Party','DEL','220 Maple St, Springfield','9 AM','Mid',['Tents','Chairs'],'Completed'),job(5,100000063,'Corporate Picnic','PU','1 Industrial Pkwy, Springfield','3 PM','Large',['Tents','Floor & stage','Tables'],'Pending')],null),
  V('PT1','Robin Parker',[job(6,100000071,'Garden Rehearsal Dinner','DEL','77 Rose Ct, Springfield','10 AM','Light',['Decor & florals','Linens'],'Pending')],null,'Decor')]};
window.MOCK={
 signInMode:()=>({personal:false,accounts:false}),
 signIn:()=>({ok:true,token:'1111',name:''}),
 getJobs:()=>JSON.parse(JSON.stringify(window.MOCK_JOBS)),
 getVersion:()=>'v1', getAppBuild:()=>null, logClientError:()=>null, renewSignIn:()=>null,
 whoAmI:()=>({ok:true,name:'Alex',role:'Lead'}),
};
})();
(function(){
const J=window.MOCK_JOBS;
const all=[];J.vehicles.forEach(v=>v.jobs.forEach(j=>all.push([v,j])));
window.MOCK.getJobDetail=(pin,key)=>{const [v,j]=all.find(x=>x[1].key===key);return {key:j.key,job:{dateKey:J.dateKey,contract:j.contract,jobName:j.jobName,vehicle:v.vehicle,crewText:v.crewText,team:v.team,delPu:j.delPu,address:j.address,notes:j.notes,flags:[],timing:'',empTime:j.empTime,custArrival:'',dayOf:''},dayLabel:J.label,crewNames:v.crewNames,otherNames:['Taylor','Jamie','Quinn'],crewCount:v.crewNames.length,stamps:j.site?{siteArrive:j.site.arrive}:{},status:j.status,hasTent:j.load.groups.some(g=>g.name==='Tents'),handoff:null,shared:null,team:null};};
const M=[['Runbacks',20,'Load right so nothing has to be run out'],['Attendance',15,'Show up for every scheduled day'],['Equipment care',10,'Wrap, strap and handle gear so nothing gets damaged'],['Truck checklist',10,'Time sheet, fuel photo, truck bed photo, loaded and verified before leaving'],['Winning the day',10,'Finish every job, hit every set time, no delays on us'],['Fulfillment',10,'Complete each job with delivery and pickup photos'],['Paperwork',10,'Send a report for every job'],['Punctuality',5,'Clock in on time every day'],['Uniform and appearance',5,'In uniform at Start day, every day'],['End-of-day checkout',5,'Check the truck out in the app after unloading']];
const ppl=[['Riley','Truck',97],['Alex','Truck',95],['Robin','Decor',94],['Morgan','Truck',92],['Jordan','Truck',90],['Parker','Decor',88],['Casey','Truck',86],['Taylor','Truck',83],['Skyler','Decor',0]];
window.MOCK.getScoreboard=()=>({rules:'x',month:'December 2026',builtDay:J.dateKey,through:'Mon 12/21 9:40 AM',minDays:3,full:false,metrics:M.map(m=>({label:m[0],points:m[1],hint:m[2]})),
 people:ppl.map((p,i)=>p[0]==='Alex'?{name:'Alex',team:'Truck',days:14,score:95,exact:95.2,ranked:true,rank:2,week:null,self:true,attention:['Punctuality'],detail:{metrics:M.map((m,i)=>{const of=[14,14,9,9,9,25,25,3,14,9][i],done=of-[0,0,0,1,0,1,0,1,0,0][i];const max=m[1];return {label:m[0],done,of,max,earned:Math.round(max*done/of*10)/10,perItem:Math.round(max/of*10)/10};}),miss:[{d:'2026-12-14',v:'BT1',k:'truck',w:'No truck bed photo at Start day'},{d:'2026-12-09',v:'BT1',k:'fulfillment',w:'Riverside Wedding: no pickup photos'},{d:'2026-12-07',k:'onTime',w:'Clocked in 4 min late (warning)'}],notes:[]}}:{name:p[0],team:p[1],ranked:p[2]>0,rank:p[2]>0?i+1:null,days:p[2]>0?null:2}),today:[]});
window.MOCK.getRunbackJobs=()=>({todayKey:J.dateKey,days:[{dateKey:J.dateKey,label:J.label,jobs:all.map(([v,j])=>({key:j.key,jobName:j.jobName,contract:j.contract,vehicle:v.vehicle,delPu:j.delPu}))}],open:[],recent:[]});
})();
(function(){
const J=window.MOCK_JOBS, M=window.MOCK;
const key=(d)=>{const z=new Date(d.getTime()-d.getTimezoneOffset()*6e4);return z.toISOString().slice(0,10);};
const jobsPool=[['Riverside Wedding','Delivery','8 AM','Springfield','Large',['Tents','Tables','Chairs']],['Oakview School Gala','Delivery','1 PM','Springfield','Mid',['Tables','Linens']],['Hartwell Birthday','Pickup','5 PM','Lakeside','Light',['Chairs']],['Corporate Picnic','Pickup','3 PM','Fairview','Large',['Tents','Floor & stage']],['Garden Rehearsal Dinner','Delivery','10 AM','Lakeside','Light',['Decor & florals','Linens']],['Church Fall Festival','Delivery','9 AM','Fairview','Mid',['Tents','Tables']],['Graduation Open House','Delivery','11 AM','Springfield','Mid',['Tents','Chairs','Tables']],['Charity 5K Finish Line','Pickup','2 PM','Riverton','Light',['Tents']]];
M.getCalendarRange=(pin,from,to)=>{const t=new Date();const tk=key(t);const days=[];let d=new Date(from+'T12:00:00');const end=new Date(to+'T12:00:00');let i=0;
 while(d<=end&&days.length<62){const k=key(d);const off=Math.round((new Date(k+'T12:00:00')-new Date(tk+'T12:00:00'))/864e5);const n=(d.getDay()+i)%3;const veh=[['BT1','Alex Jordan Casey'],['BT2','Riley Morgan'],['PT1','Robin Parker']].slice(0,d.getDay()===0?1:2+(n>0?1:0));
  days.push({dateKey:k,offset:off,weekday:d.toLocaleDateString('en-US',{weekday:'short'}),dayNum:String(d.getDate()),month:d.toLocaleDateString('en-US',{month:'short'}),found:true,
   vehicles:veh.map(([v,c],vi)=>{const L=[0,1,2].slice(0,1+((vi+d.getDate())%3)).map(x=>jobsPool[(d.getDate()+vi*3+x)%jobsPool.length]);return {vehicle:v,crewText:c,team:v==='PT1'?'Decor':'Truck',crewNames:c.split(' '),starts:null,jobs:L.length,load:L.length>2?'Large':L.length>1?'Mid':'Light',pickups:L.filter(x=>x[1]==='Pickup').length,list:L.map(x=>({name:x[0],kind:x[1],time:x[2],city:x[3],size:x[4],items:x[5]}))};})});
  d=new Date(d.getTime()+864e5);i++;}
 return {version:'v1',truckColors:J.truckColors,todayKey:tk,maxKey:key(new Date(t.getTime()+28*864e5)),minKey:key(new Date(t.getTime()-40*864e5)),full:false,defStart:'9:00 AM',names:J.names,from,to,days,me:'Alex',meSigned:true};};
const now='Mon 12/21 9:02 AM';
M.getTasks=()=>({canAdd:false,areas:['Warehouse','Tent','Decor','Linens','Trucks','Cleaning','Other'],me:'',
 tasks:[{id:'T1',task:'Wash 40 white folding chairs',details:'Back of rack C',area:'Cleaning',assigned:'',due:J.dateKey,dueLabel:'Today',urgent:true,status:'Open',by:'Morgan',takenBy:'',takenAt:'',doneBy:'',doneAt:'',doneDay:'',note:'',created:now},
  {id:'T2',task:'Re-bag 20x40 frame tent sidewalls',details:'',area:'Tent',assigned:'',due:'',dueLabel:'',urgent:false,status:'Doing',by:'Morgan',takenBy:'Casey',takenAt:now,doneBy:'',doneAt:'',doneDay:'',note:'',created:now},
  {id:'T3',task:'Pull Saturday\u2019s ivory linens',details:'Count against the pull sheet',area:'Linens',assigned:'',due:'',dueLabel:'',urgent:false,status:'Open',by:'Robin',takenBy:'',takenAt:'',doneBy:'',doneAt:'',doneDay:'',note:'',created:now}],
 prep:[],prepErr:'',today:J.dateKey,at:now,orders:[]});
})();
