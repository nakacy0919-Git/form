export default async function handler(req,res){
  res.setHeader('Cache-Control','no-store');
  if(!['GET','POST'].includes(req.method)){res.setHeader('Allow','GET, POST');return res.status(405).json({ok:false,error:'Method not allowed'});}
  const endpoint=process.env.FORMS_BRIDGE_URL,secret=process.env.FORMS_BRIDGE_SECRET;
  if(!endpoint||!secret)return res.status(503).json({ok:false,error:'Google Forms not configured'});
  if(!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(endpoint))return res.status(503).json({ok:false,error:'Invalid bridge configuration'});
  let answers;
  if(req.method==='POST'){
    if(!String(req.headers['content-type']||'').startsWith('application/json'))return res.status(415).json({ok:false,error:'JSON required'});
    try{const b=typeof req.body==='string'?JSON.parse(req.body):req.body;answers=b?.answers;if(!answers||typeof answers!=='object'||Array.isArray(answers)||JSON.stringify(answers).length>32000||Object.keys(answers).length>100)throw Error();}catch{return res.status(400).json({ok:false,error:'Invalid response'});}
  }
  try{
    const upstream=await fetch(endpoint,{method:'POST',redirect:'follow',headers:{'Content-Type':'application/json'},body:JSON.stringify({secret,action:req.method==='GET'?'schema':'submit',...(answers?{answers}:{})}),signal:AbortSignal.timeout(20000)});
    const data=await upstream.json();
    if(!upstream.ok||!data.ok)return res.status(502).json({ok:false,error:'Google Forms unavailable or invalid response'});
    return res.status(200).json(req.method==='GET'?{ok:true,form:data.form}:{ok:true});
  }catch{return res.status(502).json({ok:false,error:'Google Forms unavailable'});}
}
