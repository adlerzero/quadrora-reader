// Edge voting for full-bleed pages. Coordinates use the long axis of each candidate rule.
export function ruled(gray,W,H,rtl=false){
 let detail=0;
 for(let y=0;y<H;y++)for(let x=1;x<W;x++){
  const i=y*W+x;
  if(Math.abs(gray[i]-gray[i-1])>32)detail++;
 }
 if(detail<.008*(W-1)*H)return [];
 const lines=[];
 for(const axis of [1,0]){
  const h=axis?H:W,w=axis?W:H;
  const sample=(x,y)=>gray[axis?y*W+x:x*W+y];
  const points=[];
  for(let x=0;x<w;x+=9)for(let y=3;y<h-3;y++){
   const g=sample(x,y);
   if((g<55||g>211)&&Math.max(Math.abs(g-sample(x,y-3)),Math.abs(g-sample(x,y+3)))>42)points.push(x-w/2,y);
  }
  const peaks=[],hist=new Int32Array(Math.ceil((h+2*w)/5)+1);
  for(let n=-70;n<=70;n++){
   const slope=n/200;
   hist.fill(0);
   for(let i=0;i<points.length;i+=2)hist[Math.floor((points[i+1]-slope*points[i]+w)*.2)]++;
   const found=[];
   for(let j=1;j<hist.length-1;j++){
    if(hist[j]<.17*w/9||hist[j]<hist[j-1]||hist[j]<=hist[j+1])continue;
    found.push([hist[j],slope,j*5+2-w]);
   }
   for(const v of found.sort((a,b)=>b[0]-a[0]).slice(0,4))if(v[2]>.085*h&&v[2]<.915*h)peaks.push(v);
  }
  const used=[];
  for(const [,s,c] of peaks.sort((a,b)=>b[0]-a[0]||b[1]-a[1]||b[2]-a[2])){
   if(used.some(([r,z])=>Math.abs(c-z)<10&&Math.abs(s-r)*w<16))continue;
   used.push([s,c]);
   const stats=[];
   for(let x=0;x<w;x+=4){
    const y=Math.round(c+s*(x-w/2)),g=k=>sample(x,Math.min(h-1,Math.max(0,y+k)));
    let dark=255,light=0,a=0,b=255;
    for(let k=-3;k<=3;k++){dark=Math.min(dark,g(k));light=Math.max(light,g(k));}
    for(let k=5;k<=7;k++){a=Math.max(a,g(k),g(-k));b=Math.min(b,g(k),g(-k));}
    stats.push([dark<60,light>207,a-dark>48,light-b>48,g(-17)>224&&g(17)>224]);
   }
   lines.push({axis,w,m:s*w/h,d:(c-s*w/2)/h,stats});
   if(used.length===50)break;
  }
 }
 const twice=ps=>Math.abs(ps.reduce((a,p,i)=>{const q=ps[(i+ps.length-1)%ps.length];return a+p[0]*q[1]-p[1]*q[0]},0));
 function split(ps,depth){
  if(depth>=5)return [ps];
  let best=0,chosen;
  for(const {axis,w,m,d,stats} of lines){
   const distance=p=>p[axis]-m*p[1-axis]-d;
   const sides=ps.map(distance);
   if(Math.min(...sides)>-.115||Math.max(...sides)<.115)continue;
   const left=[],right=[],cross=[];
   ps.forEach((p,i)=>{
    const j=(i+ps.length-1)%ps.length,q=ps[j],a=sides[i],b=sides[j];
    if((a<0)!==(b<0)){
     const mid=q.map((x,k)=>x+(p[k]-x)*b/(b-a));
     cross.push(mid[1-axis]);left.push(mid);right.push(mid);
    }
    (a<0?left:right).push(p);
   });
   if(cross.length!==2)continue;
   const l=Math.min(...cross),r=Math.max(...cross),span=r-l;
   if(span<(axis ? .39 : .24))continue;
   const lo=Math.ceil((l+.025*span)*w/4),hi=Math.ceil((r-.025*span)*w/4);
   const sums=[0,0,0,0,0];
   for(let j=lo;j<hi;j++)for(let k=0;k<5;k++)sums[k]+=stats[j][k];
   if(sums[4]>.23*(hi-lo))continue;
   for(let k=0;k<2;k++){
    const hit=sums[k]/(hi-lo),hard=sums[k+2]/(hi-lo);
    if(hit<.88||hard<.68)continue;
    const score=hit+hard+.25*span+.09*axis-.15*Math.abs(m);
    if(score<=best||[left,right].some(a=>a.length>7||twice(a)<.062))continue;
    best=score;chosen=rtl&&!axis?[right,left]:[left,right];
   }
  }
  return chosen?chosen.flatMap(p=>split(p,depth+1)):[ps];
 }
 const result=split([[0,0],[1,0],[1,1],[0,1]],0);
 if(result.length<2||result.length>14)return [];
 return result.map(ps=>{
  const xs=ps.map(p=>p[0]),ys=ps.map(p=>p[1]),x=Math.min(...xs),y=Math.min(...ys);
  const b=[x,y,Math.max(...xs)-x,Math.max(...ys)-y];
  b.poly=ps;
  return b;
 });
}
