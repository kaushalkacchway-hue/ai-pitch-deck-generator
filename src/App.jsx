import React, { useMemo, useState } from 'react';
import pptxgen from 'pptxgenjs';
import { ArrowDown, ArrowLeft, ArrowRight, ArrowUp, BarChart3, Check, ChevronDown, CircleHelp, Download, FileText, LayoutTemplate, Lightbulb, Loader2, Menu, MessageSquare, MoreHorizontal, Plus, Presentation, Sparkles, Trash2, WandSparkles, X } from 'lucide-react';

const initialSlides = [
  { type:'Cover', title:'Building the future of\nwork, together.', kicker:'INVESTOR PRESENTATION · 2026', body:'A smarter way for ambitious teams to do their best work.', note:'Open with the mission and one-sentence value proposition.', accent:'cover' },
  { type:'Problem', title:'Great teams are slowed down by fragmented tools.', kicker:'THE PROBLEM', bullets:['Work is scattered across disconnected systems','Teams lose hours switching context and chasing updates','Leaders lack a clear, real-time view of progress'], note:'Use a customer story or measured workflow study to substantiate the pain.' },
  { type:'Solution', title:'One connected workspace. More meaningful work.', kicker:'OUR SOLUTION', bullets:['Bring projects, conversations and knowledge together','Automate repetitive coordination with AI','Give every team clarity on what matters next'], note:'Explain the product simply, then show a short demo.' },
  { type:'Product', title:'A simple workflow with powerful outcomes.', kicker:'THE PRODUCT', bullets:['Capture work in one shared space','Let AI turn context into useful next steps','Measure progress with live team insights'], note:'Replace these bullets with screenshots and specific product capabilities.' },
  { type:'Market', title:'A large market ready for a better approach.', kicker:'MARKET OPPORTUNITY', metric:'$XXB', metricLabel:'Illustrative serviceable market', bullets:['Define the initial ideal customer profile','Size the market with a bottom-up model','Expand into adjacent segments over time'], note:'Replace placeholder market sizing with sourced TAM, SAM and SOM calculations.' },
  { type:'Business model', title:'A recurring model that scales with customer value.', kicker:'BUSINESS MODEL', bullets:['Tiered subscription plans by team size','Annual contracts for larger organizations','Expansion through seats and premium capabilities'], note:'Add actual pricing, gross margin and retention assumptions.' },
  { type:'Traction', title:'Early signals point toward a compelling opportunity.', kicker:'TRACTION & VALIDATION', metric:'0 → 1', metricLabel:'Your proof point goes here', bullets:['Customer interviews and design partners','Pilot usage and retention signals','Pipeline, revenue or waitlist growth'], note:'Only include verified traction. Label pilots and pipeline accurately.' },
  { type:'Competition', title:'Built to win where existing tools fall short.', kicker:'COMPETITIVE LANDSCAPE', bullets:['Focused workflow versus disconnected point solutions','AI-native assistance grounded in team context','Fast onboarding and measurable time-to-value'], note:'Add a sourced competitor matrix and explain defensible differentiation.' },
  { type:'Go to market', title:'A focused wedge creates a path to efficient growth.', kicker:'GO-TO-MARKET', bullets:['Start with a narrow, high-intent customer segment','Build repeatable founder-led sales and onboarding','Scale acquisition through partners and customer advocacy'], note:'Include channel economics, sales cycle and conversion assumptions.' },
  { type:'The ask', title:'Let’s build a better way to work.', kicker:'THE ASK', metric:'$X M', metricLabel:'Fundraising target · illustrative', bullets:['Product and engineering','Go-to-market expansion','Customer success and operations'], note:'State the exact round, runway, milestones and use of funds.' }
];

const palette = ['#8b7cff','#5bd6c2','#ffb86b','#ff7e9e','#75a7ff','#c29cff'];
function App(){
  const [brief,setBrief] = useState('An AI-powered workspace that helps growing teams plan projects, share knowledge, and automate repetitive coordination.');
  const [company,setCompany] = useState('Northstar');
  const [audience,setAudience] = useState('Seed investors');
  const [slides,setSlides] = useState(initialSlides);
  const [active,setActive] = useState(0);
  const [theme,setTheme] = useState('Midnight');
  const [generating,setGenerating] = useState(false);
  const [toast,setToast] = useState('');
  const [showBrief,setShowBrief] = useState(false);
  const [showNotes,setShowNotes] = useState(false);
  const [mobileNav,setMobileNav] = useState(false);
  const current = slides[active] || slides[0];
  const notify = (message) => { setToast(message); window.setTimeout(()=>setToast(''),2600); };
  const update = (key,value) => setSlides(old=>old.map((s,i)=>i===active?{...s,[key]:value}:s));
  const generate = async () => {
    setGenerating(true);
    // Local demo generator: creates a coherent editable deck without requiring credentials.
    await new Promise(resolve=>setTimeout(resolve,900));
    const name = company.trim() || 'Your startup';
    const topic = brief.trim() || 'A new solution for a meaningful customer problem';
    const next = initialSlides.map((s,i)=>({...s,
      title: i===0 ? `${name}:\nA better way forward.` : s.title,
      body: i===0 ? topic : s.body,
      note: s.note
    }));
    next[1].bullets = ['Customers struggle with the status quo','Current options create friction, cost or lost opportunity','The problem is frequent, urgent and worth solving'];
    next[2].bullets = [`A focused solution for: ${topic.slice(0,92)}`,'A delightful experience built around customer needs','A clear path from first value to long-term adoption'];
    next[9].metricLabel = `Fundraising target for ${name} · add your amount`;
    setSlides(next); setActive(0); setGenerating(false); setShowBrief(false);
    notify('Your editable pitch deck is ready.');
  };
  const addSlide = () => { setSlides(old=>[...old,{type:'New slide',title:'Add your big idea here.',kicker:'NEW SECTION',bullets:['First supporting point','Second supporting point','Evidence or next step'],note:'Add speaker notes for your presentation.'}]); setActive(slides.length); };
  const removeSlide = () => { if(slides.length<=1) return; setSlides(old=>old.filter((_,i)=>i!==active)); setActive(Math.max(0,active-1)); };
  const move = (direction) => { const target=active+direction; if(target<0||target>=slides.length)return; const copy=[...slides]; [copy[active],copy[target]]=[copy[target],copy[active]]; setSlides(copy); setActive(target); };
  const exportPptx = async () => {
    const pptx = new pptxgen(); pptx.layout='LAYOUT_WIDE'; pptx.author='Pitchcraft'; pptx.subject='Investor pitch deck'; pptx.title=company+' — Investor Presentation'; pptx.company=company;
    pptx.theme={headFontFace:'Aptos Display',bodyFontFace:'Aptos',lang:'en-US'};
    slides.forEach((s,i)=>{
      const slide=pptx.addSlide(); slide.background={color:'10111A'};
      slide.addText(s.kicker||s.type.toUpperCase(),{x:.65,y:.48,w:11.9,h:.3,fontFace:'Aptos',fontSize:9,bold:true,charSpacing:2,color:'8B7CFF',margin:0});
      slide.addText(s.title.replace(/\n/g,'\n'),{x:.65,y:1.05,w:11.7,h:1.35,fontFace:'Aptos Display',fontSize:i===0?34:27,bold:true,color:'F5F4FA',breakLine:false,margin:0,fit:'shrink'});
      if(s.metric){slide.addText(s.metric,{x:.75,y:2.85,w:4,h:1,fontSize:38,bold:true,color:'5BD6C2',margin:0});slide.addText(s.metricLabel||'',{x:.78,y:3.8,w:4.8,h:.4,fontSize:12,color:'A7A6B5',margin:0});}
      if(s.body) slide.addText(s.body,{x:.75,y:3.1,w:10.8,h:1.2,fontSize:19,color:'C9C7D4',margin:0,breakLine:false,fit:'shrink'});
      (s.bullets||[]).forEach((b,j)=>slide.addText([{text:'• ',options:{color:'8B7CFF',bold:true}},{text:b,options:{color:'D9D7E3'}}],{x:.85,y:(s.metric?4.55:3.0)+j*.62,w:10.9,h:.48,fontSize:16,margin:0,breakLine:false,fit:'shrink'}));
      slide.addText(String(i+1).padStart(2,'0')+'  /  '+String(slides.length).padStart(2,'0'),{x:11.15,y:7.05,w:1.4,h:.2,fontSize:8,color:'777587',align:'right',margin:0});
      slide.addNotes(s.note||'');
    });
    await pptx.writeFile({fileName:(company||'pitch-deck').toLowerCase().replace(/[^a-z0-9]+/g,'-')+'-pitch-deck.pptx'});
    notify('PowerPoint exported successfully.');
  };
  const progress = Math.round(((active+1)/slides.length)*100);
  return <div className="app-shell">
    <header className="topbar">
      <div className="brand"><div className="brand-mark"><Sparkles size={17}/></div><span>pitchcraft</span><span className="brand-tag">STUDIO</span></div>
      <div className="top-center"><span className="save-dot"></span><span>All changes saved</span><span className="top-divider">/</span><span className="deck-name">{company || 'Untitled deck'}</span><ChevronDown size={14}/></div>
      <div className="top-actions"><button className="icon-btn help-btn" title="Help"><CircleHelp size={17}/></button><button className="share-btn" onClick={()=>notify('Sharing link workflow coming soon.')}>Share</button><button className="export-btn" onClick={exportPptx}><Download size={15}/> Export deck</button><button className="mobile-menu icon-btn" onClick={()=>setMobileNav(!mobileNav)}><Menu size={18}/></button></div>
    </header>
    <main className="workspace">
      <aside className={`sidebar ${mobileNav?'open':''}`}>
        <div className="side-head"><div><div className="eyebrow">YOUR PRESENTATION</div><div className="side-title">Pitch deck <span className="count">{slides.length}</span></div></div><button className="icon-btn small" onClick={addSlide} title="Add slide"><Plus size={17}/></button></div>
        <div className="slide-list">{slides.map((s,i)=><button key={i} className={`slide-row ${active===i?'selected':''}`} onClick={()=>{setActive(i);setMobileNav(false);}}>
          <div className="thumb"><span className="thumb-kicker"></span><span className="thumb-title">{s.title.split('\n')[0].slice(0,38)}</span><span className="thumb-lines"></span><span className="thumb-lines short"></span><span className="thumb-num">{String(i+1).padStart(2,'0')}</span></div>
          <div className="slide-meta"><span className="slide-index">{String(i+1).padStart(2,'0')}</span><span className="slide-label">{s.type}</span></div>
          {active===i&&<span className="active-indicator"></span>}
        </button>)}</div>
        <button className="add-slide" onClick={addSlide}><Plus size={15}/> Add a slide</button>
        <div className="sidebar-bottom"><div className="progress-label"><span>DECK PROGRESS</span><b>{progress}%</b></div><div className="progress-track"><span style={{width:progress+'%'}}></span></div><div className="bottom-links"><span><FileText size={14}/> Outline</span><span><MessageSquare size={14}/> Notes</span></div></div>
      </aside>
      <section className="editor">
        <div className="editor-toolbar"><div className="crumb"><span>My decks</span><span className="slash">/</span><b>{company || 'Untitled deck'}</b></div><div className="toolbar-actions"><button className="tool-btn" onClick={()=>setShowBrief(true)}><WandSparkles size={15}/> AI brief</button><button className="tool-btn" onClick={()=>setShowNotes(!showNotes)}><MessageSquare size={15}/> Speaker notes</button><button className="icon-btn" onClick={()=>move(-1)} title="Move slide up"><ArrowUp size={15}/></button><button className="icon-btn" onClick={()=>move(1)} title="Move slide down"><ArrowDown size={15}/></button><button className="icon-btn" onClick={removeSlide} title="Delete slide"><Trash2 size={15}/></button></div></div>
        <div className="canvas-wrap"><div className="canvas-label"><span>SLIDE {String(active+1).padStart(2,'0')}</span><span className="canvas-dot"></span><span>16:9 PRESENTATION</span></div>
          <div className="slide-canvas">
            <div className="canvas-glow"></div><div className="canvas-topline"><div className="mini-logo"><Sparkles size={12}/></div><span>{company.toUpperCase() || 'YOUR COMPANY'}</span><span className="canvas-kicker">{current.kicker||current.type.toUpperCase()}</span></div>
            <div className="canvas-content">
              <div className="slide-copy"><div className="accent-line"></div><div className="slide-kicker">{current.kicker||current.type.toUpperCase()}</div><textarea className="slide-heading" value={current.title} onChange={e=>update('title',e.target.value)} rows={Math.max(2,Math.min(4,current.title.split('\n').length+1))} aria-label="Slide title"/>{current.body&&<textarea className="slide-body" value={current.body} onChange={e=>update('body',e.target.value)} rows={3} aria-label="Slide description"/>}</div>
              {current.metric&&<div className="metric-block"><div className="metric-value">{current.metric}</div><input value={current.metricLabel||''} onChange={e=>update('metricLabel',e.target.value)} aria-label="Metric label"/></div>}
              {current.bullets&&<div className="bullet-list">{current.bullets.map((b,j)=><div className="bullet-item" key={j}><span className="bullet-number">0{j+1}</span><input value={b} onChange={e=>update('bullets',current.bullets.map((v,k)=>k===j?e.target.value:v))} aria-label={`Bullet ${j+1}`}/></div>)}</div>}
            </div>
            <div className="canvas-footer"><span>CONFIDENTIAL · FOR DISCUSSION PURPOSES</span><span>{String(active+1).padStart(2,'0')} — {String(slides.length).padStart(2,'0')}</span></div>
          </div>
          <div className="canvas-controls"><button className="nav-slide" disabled={active===0} onClick={()=>setActive(active-1)}><ArrowLeft size={15}/> Previous</button><span>{active+1} of {slides.length} slides</span><button className="nav-slide" disabled={active===slides.length-1} onClick={()=>setActive(active+1)}>Next <ArrowRight size={15}/></button></div>
        </div>
        {showNotes&&<div className="notes-panel"><div className="notes-title"><MessageSquare size={15}/> Presenter notes <button className="icon-btn" onClick={()=>setShowNotes(false)}><X size={15}/></button></div><textarea value={current.note||''} onChange={e=>update('note',e.target.value)} placeholder="Add your talking points for this slide..."/></div>}
        <div className="bottom-hint"><Lightbulb size={15}/><span>Tip: click any text on the slide to edit it. Your changes are reflected in the exported deck.</span></div>
      </section>
      <aside className="inspector"><div className="inspector-head"><span>DESIGN & CONTENT</span><MoreHorizontal size={18}/></div><div className="inspector-section"><div className="section-title">Slide details</div><label className="field-label">SECTION NAME</label><input className="field" value={current.type} onChange={e=>update('type',e.target.value)}/><label className="field-label">EYEBROW TEXT</label><input className="field" value={current.kicker||''} onChange={e=>update('kicker',e.target.value)}/></div>
        <div className="inspector-section"><div className="section-title">Theme</div><div className="theme-options">{['Midnight','Lavender','Ocean'].map((t,i)=><button className={`theme-option ${theme===t?'chosen':''}`} onClick={()=>setTheme(t)} key={t}><span style={{background:['#171824','#242039','#10242b'][i]}}></span>{t}{theme===t&&<Check size={13}/>}</button>)}</div></div>
        <div className="inspector-section"><div className="section-title">AI tools <span className="ai-pill"><Sparkles size={10}/> AI</span></div><button className="ai-action" onClick={()=>{update('title',current.title.replace(/[.!?]+$/,'')+'.');notify('Headline refined.')}}><WandSparkles size={15}/><span><b>Improve headline</b><small>Make it sharper and clearer</small></span><ArrowRight size={14}/></button><button className="ai-action" onClick={()=>notify('Add your verified facts to generate a useful summary.')}><BarChart3 size={15}/><span><b>Suggest key metrics</b><small>Find the proof points to include</small></span><ArrowRight size={14}/></button></div>
        <div className="inspector-bottom"><div className="avatar">P</div><div><b>Pitchcraft Studio</b><small>Personal workspace</small></div><MoreHorizontal size={17}/></div>
      </aside>
    </main>
    {showBrief&&<div className="modal-backdrop" onClick={()=>setShowBrief(false)}><div className="brief-modal" onClick={e=>e.stopPropagation()}><div className="modal-head"><div><div className="modal-icon"><Sparkles size={18}/></div><h2>Generate your pitch deck</h2><p>Start with a clear brief. You can edit every slide afterwards.</p></div><button className="icon-btn" onClick={()=>setShowBrief(false)}><X size={18}/></button></div><label>COMPANY OR PROJECT NAME</label><input value={company} onChange={e=>setCompany(e.target.value)} placeholder="e.g. Northstar"/><label>WHAT ARE YOU BUILDING?</label><textarea value={brief} onChange={e=>setBrief(e.target.value)} rows={5} placeholder="Describe your product, customer, problem and why now..."/><label>WHO IS THIS DECK FOR?</label><select value={audience} onChange={e=>setAudience(e.target.value)}><option>Seed investors</option><option>Series A investors</option><option>Angel investors</option><option>Strategic partners</option><option>Internal stakeholders</option></select><div className="modal-foot"><span>10-slide investor narrative · editable</span><button className="generate-btn" disabled={generating} onClick={generate}>{generating?<Loader2 className="spin" size={16}/>:<Sparkles size={16}/>} {generating?'Building your deck':'Generate deck'}</button></div><p className="disclaimer">Demo mode uses an editable sample structure. Replace all illustrative metrics with verified data before presenting.</p></div></div>}
    {toast&&<div className="toast"><Check size={16}/>{toast}</div>}
  </div>;
}
export default App;