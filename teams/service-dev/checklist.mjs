export const CHECKLIST_IDS=Object.freeze(Array.from({length:44},(_,i)=>`SYN-CHK-${String(i+1).padStart(2,'0')}`));
export function validateChecklist(items){
  if(!Array.isArray(items)||items.length!==44)return {ok:false,reason:'Exactly 44 checklist answers are required.'};
  const seen=new Set();
  for(const x of items){if(!CHECKLIST_IDS.includes(x?.itemID)||seen.has(x.itemID)||!['Pass','Fail','NA'].includes(x.answer))return {ok:false,reason:'Checklist IDs/answers must be unique and valid.'};seen.add(x.itemID);}
  if(seen.size!==44)return {ok:false,reason:'Checklist is incomplete.'};
  return {ok:true,safetyFail:items.some(x=>x.answer==='Fail')};
}
export function canClose(items,{correctiveApproval=false,reviewEvidence=false}={}){const v=validateChecklist(items);if(!v.ok)return {...v,canClose:false};if(v.safetyFail&&!(correctiveApproval&&reviewEvidence))return {ok:true,safetyFail:true,canClose:false,reason:'Safety Fail requires corrective approval and signed review evidence.'};return {ok:true,safetyFail:v.safetyFail,canClose:true};}
