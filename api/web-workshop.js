module.exports=async(req,res)=>{
  res.setHeader('Cache-Control','no-store');
  if(req.method!=='POST')return res.status(405).json({ok:false});
  const p=req.body||{};
  if(!['visit','lead'].includes(p.kind)||!['K12','K13','K14','Direct'].includes(p.ad)||!(/^[a-f0-9-]{36}$/.test(p.sid))||p.trap||JSON.stringify(p).length>4096)return res.status(400).json({ok:false});
  const body=new URLSearchParams({vid:p.sid});
  for(const k of ['kind','ad','name','phone','role','business','exp','agree','source','campaign'])body.set(k,String(p[k]||''));
  try{
    const r=await fetch('https://script.google.com/macros/s/AKfycbwZATrG_TBUCSG0fX-mQPhN7vDmfcN6sXWjmpiuT2qFtWh3XlNJW2Q8ijcXn-sLgktMSA/exec',{method:'POST',body,signal:AbortSignal.timeout(24000)});
    if(r.ok&&(await r.json()).ok===true)return res.status(200).json({ok:true});
  }catch{}
  return res.status(502).json({ok:false});
};
