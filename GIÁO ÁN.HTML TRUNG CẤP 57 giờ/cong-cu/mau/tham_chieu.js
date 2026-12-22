
const SL=[...document.querySelectorAll('.sl')],st=document.getElementById('st'),sel=document.getElementById('sel');
let i=0;
SL.forEach((s,k)=>{const o=document.createElement('option');o.value=k;const sec=s.dataset.sec;o.textContent=(k+1)+'. '+(sec&&/^\d+\.\d/.test(sec)?sec+' · ':'')+s.dataset.t;sel.appendChild(o);
 if(sec&&!s.querySelector('.badge')){const b=document.createElement('span');b.className='badge';b.textContent=/^\d+\.\d/.test(sec)?'§ '+sec:sec;s.prepend(b)}});
function r(){SL.forEach((s,k)=>s.hidden=k!==i);const sc=SL[i].dataset.s;document.body.dataset.s=sc;document.documentElement.dataset.s=sc;
 sel.value=i;document.getElementById('n').textContent=(i+1)+' / '+SL.length;document.querySelector('#bar i').style.width=((i+1)/SL.length*100)+'%';st.scrollTop=0;history.replaceState(null,'','#'+(i+1))}
function go(k){i=Math.max(0,Math.min(SL.length-1,k));r()}
function g(d){go(i+d)}
function fs(){try{document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen()}catch(e){}}
addEventListener('keydown',e=>{if(e.target.closest('a,button,select,input,textarea,[contenteditable]'))return;
 if(['ArrowRight','ArrowDown',' ','PageDown'].includes(e.key)){g(1);e.preventDefault()}
 if(['ArrowLeft','ArrowUp','PageUp'].includes(e.key)){g(-1);e.preventDefault()}
 if(e.key=='Home')go(0);if(e.key=='End')go(SL.length-1);if(e.key=='f'||e.key=='F')fs()});
let x0=null;addEventListener('touchstart',e=>x0=e.touches[0].clientX,{passive:true});
addEventListener('touchend',e=>{if(x0===null)return;const d=e.changedTouches[0].clientX-x0;if(Math.abs(d)>70)g(d<0?1:-1);x0=null});
const h0=parseInt(location.hash.slice(1));if(h0)i=Math.max(0,Math.min(SL.length-1,h0-1));
r();

document.documentElement.classList.add('js');
function countUp(s){s.querySelectorAll('[data-count]').forEach(el=>{const v=el.dataset.count,end=parseFloat(v),dec=(v.split('.')[1]||'').length,t0=performance.now();
 const fmt=x=>x.toLocaleString('vi-VN',{minimumFractionDigits:dec,maximumFractionDigits:dec});
 if(matchMedia('(prefers-reduced-motion: reduce)').matches){el.textContent=fmt(end);return}
 (function step(t){const p=Math.min(1,(t-t0)/1300);el.textContent=fmt(end*(1-Math.pow(1-p,3)));if(p<1)requestAnimationFrame(step)})(t0)})}
const _r=r;r=function(){_r();countUp(SL[i])};countUp(SL[i]);
document.querySelectorAll('.quiz .opts li').forEach(li=>li.addEventListener('click',()=>{const q=li.closest('.quiz');
 q.querySelectorAll('li').forEach(x=>x.classList.remove('right','wrong'));li.classList.add(li.dataset.ok==='1'?'right':'wrong');
 if(li.dataset.ok!=='1')q.querySelector('li[data-ok="1"]').classList.add('right');q.classList.add('done')}));
const lb=document.createElement('div');lb.id='lb';lb.hidden=true;lb.innerHTML='<img alt="">';document.body.append(lb);
document.querySelectorAll('.photo img').forEach(im=>im.addEventListener('click',()=>{lb.firstChild.src=im.src;lb.firstChild.alt=im.alt;lb.hidden=false}));
lb.addEventListener('click',()=>lb.hidden=true);
addEventListener('keydown',e=>{if(!lb.hidden){lb.hidden=true;e.stopImmediatePropagation();e.preventDefault()}},true);
document.querySelectorAll('.calc-box').forEach(c=>{const f=()=>{const v=k=>+c.querySelector('[name='+k+']').value||0,tp=v('tp'),fp=v('fp'),fn=v('fn'),tn=v('tn');
 const P=tp+fp?tp/(tp+fp):0,R=tp+fn?tp/(tp+fn):0,F=P+R?2*P*R/(P+R):0,A=tp+fp+fn+tn?(tp+tn)/(tp+fp+fn+tn):0,pc=x=>(x*100).toLocaleString('vi-VN',{maximumFractionDigits:1})+' %';
 c.querySelector('[data-o=p]').textContent=pc(P);c.querySelector('[data-o=r]').textContent=pc(R);c.querySelector('[data-o=f]').textContent=pc(F);c.querySelector('[data-o=a]').textContent=pc(A)};
 c.addEventListener('input',f);f()});
