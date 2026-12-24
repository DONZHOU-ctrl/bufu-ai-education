# -*- coding: utf-8 -*-
from pathlib import Path
import re
p=Path(r'D:\工作区\不服_AI教育第三方案\制作过程\promo\topology.html')
s=p.read_text(encoding='utf-8')
svg_block='''<svg class="wires" id="wires" aria-hidden="true">
      <defs>
        <marker id="arr" markerWidth="11" markerHeight="11" refX="8" refY="4" orient="auto"><path d="M0,0 L8,4 L0,8 Z" fill="#121210"/></marker>
        <marker id="redarr" markerWidth="11" markerHeight="11" refX="8" refY="4" orient="auto"><path d="M0,0 L8,4 L0,8 Z" fill="#d63223"/></marker>
      </defs>
    </svg>
    <div style="position:absolute;left:0;right:0;bottom:0;z-index:2;border-top:2px dotted #d63223;padding-top:4px;font-size:12px;color:#a6261b;font-weight:900;text-align:center;letter-spacing:.01em">× 没有这条线：学生端不直连模型；AI 只是候选，不是判决。</div>'''
s,n=re.subn(r'<svg class="wires".*?</svg>',svg_block,s,count=1,flags=re.S)
assert n==1
script='''<script>
(function(){
  const zone=document.querySelector('.zones'), svg=document.getElementById('wires');
  if(!zone||!svg) return;
  const W=zone.clientWidth,H=zone.clientHeight;
  svg.setAttribute('viewBox','0 0 '+W+' '+H);
  svg.style.height=H+'px'; svg.style.width=W+'px';
  const z=zone.getBoundingClientRect();
  function B(sel){const r=document.querySelector(sel).getBoundingClientRect();return {l:r.left-z.left,t:r.top-z.top,r:r.right-z.left,b:r.bottom-z.top,w:r.width,h:r.height,cx:r.left-z.left+r.width/2,cy:r.top-z.top+r.height/2};}
  function path(d,opt={}){
    const p=document.createElementNS('http://www.w3.org/2000/svg','path');
    p.setAttribute('d',d); p.setAttribute('fill','none');
    p.setAttribute('stroke',opt.color||'#121210'); p.setAttribute('stroke-width',opt.sw||2.6);
    if(opt.dash) p.setAttribute('stroke-dasharray',opt.dash);
    p.setAttribute('marker-end',opt.red?'url(#redarr)':'url(#arr)');
    svg.appendChild(p); return p;
  }
  function label(x,y,text,opt={}){
    const t=document.createElementNS('http://www.w3.org/2000/svg','text');
    t.setAttribute('x',x); t.setAttribute('y',y); t.setAttribute('font-size',opt.size||10.5);
    t.setAttribute('font-weight','800'); t.setAttribute('fill',opt.color||'#5c5042');
    t.setAttribute('paint-order','stroke'); t.setAttribute('stroke','#f3eee3'); t.setAttribute('stroke-width',4);
    t.setAttribute('text-anchor',opt.anchor||'start'); t.textContent=text; svg.appendChild(t);
  }
  const stu=B('.stu'),tch=B('.tch'),b1=B('.b-1'),b2=B('.b-2'),b3=B('.b-3'),b4=B('.b-4'),b5=B('.b-5'),b6=B('.b-6'),b7=B('.b-7'),c1=B('.c-1'),c2=B('.c-2');
  // 01 提交: student -> gateway
  path(`M ${stu.r} ${stu.cy} L ${b1.l-4} ${b1.cy}`);
  label(stu.r+8,stu.cy-8,'① 提交 / 回应');
  // gateway -> student service
  path(`M ${b1.cx} ${b1.b} L ${b1.cx} ${b2.t-4}`);
  // student service -> orchestrator
  const gx=b2.r+20;
  path(`M ${b2.r} ${b2.cy-8} L ${gx} ${b2.cy-8} L ${gx} ${b4.cy+28} L ${b4.l-4} ${b4.cy+28}`);
  label(b2.r+8,b2.cy-15,'原文');
  // orchestrator -> model (red)
  path(`M ${b4.r} ${b4.cy-10} L ${c1.l-4} ${c1.cy-10}`,{color:'#d63223',sw:3.5,red:true});
  label(b4.r+7,b4.cy-19,'② 候选请求',{color:'#a6261b'});
  // model -> validator
  path(`M ${c1.cx} ${c1.b} L ${c1.cx} ${c2.t-4}`);
  label(c1.cx+8,c1.b+15,'候选 JSON');
  // validator -> approval gate (back across boundary)
  path(`M ${c2.l} ${c2.cy} L ${b5.r+4} ${b5.cy}`,{color:'#d63223',red:true});
  label(c2.l-8,c2.cy-8,'③ 校验通过',{color:'#a6261b',anchor:'end'});
  // orchestrator -> teacher review
  path(`M ${b4.cx} ${b4.b} L ${b4.cx} ${b5.t-4}`);
  label(b4.cx+8,b4.b+17,'候选');
  // teacher service -> approval gate (审阅)
  path(`M ${b3.r} ${b3.cy-14} L ${b5.l-4} ${b5.cy+10}`,{dash:'7 5'});
  label(b3.r-2,b3.cy-21,'审阅 / 退回',{anchor:'end'});
  // approval -> versioned store via the corridor
  const x1=b5.l-28;
  path(`M ${b5.l} ${b5.cy} L ${x1} ${b5.cy} L ${x1} ${b6.cy} L ${b6.r+4} ${b6.cy}`);
  label(x1+5,b5.cy+25,'④ 批准',{color:'#a6261b'});
  // version store -> aggregation
  path(`M ${b6.r} ${b6.cy+25} L ${b7.l-4} ${b7.cy+25}`,{dash:'7 5'});
  label(b6.r-4,b6.cy+38,'聚合',{anchor:'end'});
  // aggregation -> teacher service via corridor
  const x2=b3.r+20;
  path(`M ${b7.l} ${b7.cy-18} L ${x2} ${b7.cy-18} L ${x2} ${b3.cy+20} L ${b3.r+4} ${b3.cy+20}`,{dash:'7 5'});
  label(x2+5,b7.cy-27,'教师视图');
  // teacher browser -> teacher service
  path(`M ${tch.r} ${tch.cy} L ${tch.r+20} ${tch.cy} L ${tch.r+20} ${b3.cy} L ${b3.l-4} ${b3.cy}`);
  label(tch.r+7,tch.cy-8,'教师端');
})();
</script>
'''
s=s.replace('</body>',script+'</body>')
p.write_text(s,encoding='utf-8')
print('patched',len(s))
