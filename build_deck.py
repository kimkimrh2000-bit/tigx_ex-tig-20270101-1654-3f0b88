from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

OUT = 'world_models_in_ai_survey.pptx'
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
blank = prs.slide_layouts[6]
NAVY='101B2D'; PANEL='19283D'; PANEL2='21344D'; INK='F4F5F7'; MUTED='A9B7C9'; TEAL='54D6C7'; GOLD='F2C66D'; BLUE='7DAAF7'; RED='F28C8C'

def rgb(h): return RGBColor.from_string(h)
def rect(slide,x,y,w,h,color,rad=False):
    s=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rad else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb=rgb(color); s.line.fill.background()
    if rad:
        try: s.adjustments[0]=0.12
        except: pass
    return s
def text(slide,x,y,w,h,txt,size=16,color=INK,bold=False,font='Aptos',align=None,margin=.02):
    box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf=box.text_frame; tf.clear(); tf.word_wrap=True
    tf.margin_left=tf.margin_right=Inches(margin); tf.margin_top=tf.margin_bottom=Inches(margin)
    p=tf.paragraphs[0]; p.text=txt; p.font.name=font; p.font.size=Pt(size); p.font.bold=bold; p.font.color.rgb=rgb(color)
    if align is not None: p.alignment=align
    return box
def rich(slide,x,y,w,h,paras,size=15):
    box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf=box.text_frame; tf.clear(); tf.word_wrap=True
    tf.margin_left=tf.margin_right=Inches(.02); tf.margin_top=tf.margin_bottom=Inches(.02)
    for i,item in enumerate(paras):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.text=item[0]; p.font.name='Aptos'; p.font.size=Pt(item[1] if len(item)>1 else size); p.font.bold=item[2] if len(item)>2 else False; p.font.color.rgb=rgb(item[3] if len(item)>3 else INK); p.space_after=Pt(8)
    return box
def base(title,kicker,source='',num=None):
    s=prs.slides.add_slide(blank); s.background.fill.solid(); s.background.fill.fore_color.rgb=rgb(NAVY)
    rect(s,.55,.48,.1,.28,TEAL); text(s,.82,.42,11.8,.3,kicker.upper(),10,TEAL,True)
    text(s,.58,.85,12.1,.58,title,27,INK,True)
    rect(s,.6,1.55,12.1,.015,PANEL2)
    if source: text(s,.62,7.13,11.6,.18,source,8,MUTED)
    text(s,12.45,7.08,.32,.2,str(num or len(prs.slides)).zfill(2),9,MUTED,True,align=PP_ALIGN.RIGHT)
    return s
def card(s,x,y,w,h,title,body,accent=TEAL,body_size=14):
    rect(s,x,y,w,h,PANEL,True); rect(s,x,y,.055,h,accent)
    text(s,x+.2,y+.18,w-.38,.35,title,16,INK,True)
    text(s,x+.2,y+.65,w-.4,h-.78,body,body_size,MUTED)
def bullet_list(s,x,y,w,items,size=14,accent=TEAL,line=0.56):
    for i,t in enumerate(items):
        yy=y+i*line; rect(s,x,yy+.11,.08,.08,accent,True); text(s,x+.2,yy,w-.2,line,t,size,INK)

# 1 cover
s=prs.slides.add_slide(blank); s.background.fill.solid(); s.background.fill.fore_color.rgb=rgb(NAVY)
rect(s,.7,.7,.12,.42,TEAL); text(s,1.02,.69,10,.3,'RESEARCH SURVEY  ·  JANUARY 2027',11,TEAL,True)
text(s,.72,1.75,11.7,1.4,'World Models\nin Artificial Intelligence',34,INK,True)
text(s,.76,4.05,8.8,.75,'From learned simulators to predictive representations and interactive environments',18,MUTED)
rect(s,.75,5.45,11.75,.025,PANEL2)
text(s,.78,5.72,5.8,.65,'A professor-facing map of the field: concepts, evidence, open questions',13,INK)
for i,(lab,col) in enumerate([('PREDICT',TEAL),('PLAN',BLUE),('ACT',GOLD)]):
    x=8.0+i*1.45; rect(s,x,5.76,1.25,.44,PANEL2,True); text(s,x,5.86,1.25,.2,lab,10,col,True,align=PP_ALIGN.CENTER)
text(s,.78,7.08,11,.18,'Scope: learned models of environment dynamics used for prediction, planning, control, or interactive generation',8,MUTED)

# 2 framing
s=base('“World model” names a family, not one architecture','01  /  DEFINITIONS','Framing follows Ha & Schmidhuber (2018); terminology has broadened since.',2)
card(s,.65,1.9,3.85,2.05,'Operational core','A compact internal state and a learned account of how that state changes—often conditioned on actions.',TEAL)
card(s,4.75,1.9,3.85,2.05,'Why learn it?','Predict consequences, evaluate candidate actions, train a policy in imagined rollouts, or create controllable environments.',BLUE)
card(s,8.85,1.9,3.85,2.05,'Boundary is contested','Some work predicts latent features; other work generates pixels or interactive scenes. Neither alone guarantees useful causal understanding.',GOLD)
text(s,.72,4.42,11.8,.35,'A useful minimum test',16,TEAL,True)
text(s,.75,4.92,11.7,1.05,'Does the model support counterfactual, action-conditioned prediction that improves decisions in an external environment?',23,INK,True)
text(s,.76,6.2,11.5,.42,'This definition is intentionally functional: it makes claims comparable without assuming a single representation or training objective.',12,MUTED)

# 3 architecture
s=base('A common computational loop','02  /  MECHANISM','Illustrative abstraction; individual systems omit or merge components.',3)
labels=[('OBSERVE','image / sensors'),('ENCODE','state zₜ'),('PREDICT','zₜ₊₁, reward'),('CHOOSE','action aₜ'),('CHECK','new observation')]
xs=[.7,3.1,5.5,7.9,10.3]
for i,(a,b) in enumerate(labels):
    rect(s,xs[i],2.15,1.95,1.05,PANEL,True); text(s,xs[i]+.12,2.35,1.7,.22,a,12,[TEAL,BLUE,GOLD,TEAL,BLUE][i],True,align=PP_ALIGN.CENTER); text(s,xs[i]+.1,2.72,1.75,.22,b,11,INK,align=PP_ALIGN.CENTER)
    if i<4:
        ln=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(xs[i]+1.98), Inches(2.68), Inches(xs[i+1]-.08), Inches(2.68)); ln.line.color.rgb=rgb(MUTED); ln.line.width=Pt(1.6); ln.line.end_arrowhead=True
rect(s,4.65,4.0,4.05,1.0,PANEL2,True); text(s,4.88,4.22,3.6,.26,'LEARNED DYNAMICS MODEL',14,TEAL,True,align=PP_ALIGN.CENTER); text(s,4.88,4.58,3.6,.2,'state + action → predicted future',11,INK,align=PP_ALIGN.CENTER)
text(s,.8,5.55,3.3,.33,'Training signal',14,GOLD,True); text(s,.8,5.95,3.45,.72,'Pixels, latent features, rewards, actions, or combinations thereof.',13,MUTED)
text(s,4.95,5.55,3.3,.33,'Planning interface',14,GOLD,True); text(s,4.95,5.95,3.45,.72,'Rollout, value estimation, search, MPC, or policy learning in imagination.',13,MUTED)
text(s,9.05,5.55,3.3,.33,'Reality check',14,GOLD,True); text(s,9.05,5.95,3.45,.72,'Predictions must remain decision-relevant beyond the training distribution.',13,MUTED)

#4 taxonomy
s=base('Three axes organize today’s approaches','03  /  TAXONOMY','A comparative lens; categories overlap.',4)
for i,(head,sub,body,col) in enumerate([
 ('What is predicted?','representation','Pixels / video frames  ↔  latent features, state, reward',TEAL),
 ('How is it used?','decision interface','Policy learning  ↔  search / MPC  ↔  interactive simulation',BLUE),
 ('Where does data come from?','supervision & scale','Agent experience  ↔  passive video  ↔  mixed embodiment data',GOLD)]):
    y=1.95+i*1.48; rect(s,.7,y,11.95,1.18,PANEL,True); text(s,.95,y+.16,3.0,.29,head,16,INK,True); text(s,.96,y+.55,2.8,.24,sub.upper(),9,col,True); text(s,4.15,y+.35,8.0,.48,body,16,MUTED)
text(s,.78,6.55,11.4,.25,'A model can be latent-predictive and video-pretrained, then action-conditioned only during post-training.',12,INK)

#5 timeline
s=base('A short lineage: from imagined rollouts to broader priors','04  /  SELECTED MILESTONES','Representative milestones, not a complete history.',5)
events=[('2018','World Models','Compressed visual state + recurrent dynamics; policy trained in “dreams”.',TEAL),('2020','MuZero','Learns planning-relevant dynamics without reconstructing observations.',BLUE),('2023','DreamerV3','One model-based RL recipe spans diverse domains and fixed settings.',GOLD),('2024','Genie','Action-controllable environments learned from unlabeled internet video.',TEAL),('2025','V-JEPA 2','Video-pretrained latent prediction plus robot-data action-conditioned planning.',BLUE)]
rect(s,.98,2.1,.025,3.55,PANEL2)
for i,(yr,name,desc,col) in enumerate(events):
    y=1.95+i*.9; rect(s,.86,y+.11,.27,.27,col,True); text(s,1.35,y,1.0,.26,yr,13,col,True); text(s,2.45,y,2.0,.26,name,15,INK,True); text(s,4.55,y,7.65,.44,desc,13,MUTED)
text(s,.85,6.67,11.6,.25,'Trajectory: better task-oriented imagination → attempts to transfer predictive structure across tasks and domains.',12,INK)

#6 families
s=base('Representative families answer different research questions','05  /  APPROACHES','Sources: MuZero (Nature 2020); DreamerV3 (Nature 2025); Genie (ICML 2024); V-JEPA 2 (arXiv 2025).',6)
card(s,.65,1.9,2.9,4.6,'Latent control','MuZero\n\nLearns dynamics, reward and value representations for search.\n\nQuestion: what is the minimal predictive state needed for strong decisions?',TEAL,13)
card(s,3.75,1.9,2.9,4.6,'Imagination RL','DreamerV3\n\nLearns a latent dynamics model from interaction and optimizes behavior through imagined trajectories.\n\nQuestion: how robustly can one recipe scale across tasks?',BLUE,13)
card(s,6.85,1.9,2.9,4.6,'Generative worlds','Genie / Genie 2\n\nGenerate action-controllable environments from visual prompts and video priors.\n\nQuestion: can synthetic environments broaden agent training and evaluation?',GOLD,13)
card(s,9.95,1.9,2.75,4.6,'Predictive features','JEPA / V-JEPA 2\n\nPredict target representations; V-JEPA 2 adds action-conditioned robot planning.\n\nQuestion: which physical regularities transfer from passive video?',TEAL,12)

#7 lesson
s=base('The central design tension: fidelity versus usefulness','06  /  REPRESENTATION','Predicting everything is expensive; predicting the wrong abstraction is dangerous.',7)
card(s,.75,2.0,5.65,3.6,'Pixel / video prediction','Strengths\n• Directly inspectable outputs\n• Can model appearance and scene variation\n\nCosts\n• High-dimensional, compute-intensive targets\n• Plausible frames can hide incorrect dynamics',BLUE,14)
card(s,6.75,2.0,5.65,3.6,'Latent / task-oriented prediction','Strengths\n• Compresses irrelevant detail\n• Can focus capacity on control-relevant variables\n\nCosts\n• Hidden errors and representation collapse\n• “Useful” depends on downstream tasks',TEAL,14)
text(s,.85,6.05,11.5,.5,'Professor’s prompt: define the downstream decisions before judging whether a representation is “world-like.”',17,GOLD,True)

#8 evidence
s=base('What the evidence supports—and what it does not','07  /  EVIDENCE','Claim strength should track evaluation design and deployment distance.',8)
card(s,.7,1.95,5.85,2.05,'Well-supported in bounded settings','Learned models can improve sample efficiency and planning in benchmarked control tasks; DreamerV3 reports broad results across more than 150 tasks.',TEAL,14)
card(s,6.8,1.95,5.85,2.05,'Promising early signal','Video-pretrained models can support selected physical prediction and robot planning tasks after action-conditioned adaptation (V-JEPA 2).',BLUE,14)
card(s,.7,4.35,5.85,2.05,'Still not established','Robust causal competence, reliable long-horizon planning, broad zero-shot transfer, or safe behavior in open-world deployment.',GOLD,14)
card(s,6.8,4.35,5.85,2.05,'Common inference trap','Visual plausibility ≠ physical validity; benchmark success ≠ a general-purpose internal simulator.',RED,14)

#9 evaluation
s=base('Evaluate the model, the planner, and the transfer separately','08  /  EVALUATION','Suggested rubric for seminar discussion or lab review.',9)
rows=[('Prediction','Calibration, multi-step error, uncertainty, intervention response'),('Decision value','Return / task success against model-free and oracle-model baselines'),('Transfer','New layouts, objects, dynamics, embodiments; data and compute budget'),('Robustness','Compounding error, rare events, distribution shift, recovery after surprises'),('Scientific validity','Reproducible seeds, matched budgets, ablations, held-out environments')]
for i,(a,b) in enumerate(rows):
    y=1.92+i*.88; rect(s,.7,y,2.3,.65,PANEL2,True); text(s,.9,y+.18,1.9,.25,a,14,[TEAL,BLUE,GOLD,RED,TEAL][i],True); rect(s,3.2,y,9.3,.65,PANEL,True); text(s,3.42,y+.16,8.8,.29,b,13,INK)
text(s,.83,6.55,11.5,.26,'Report model-only metrics and closed-loop outcomes: a good predictor may still induce a poor policy.',12,MUTED)

#10 open problems
s=base('Open problems for a research agenda','09  /  QUESTIONS','Prompts aimed at cross-disciplinary discussion.',10)
prompts=[('1','Which latent variables are causally sufficient for action, and how can that be tested?'),('2','How should models represent uncertainty over multiple plausible futures?'),('3','When does passive video provide transferable physics rather than visual regularities?'),('4','How do errors compound over long horizons, and when should an agent re-ground in reality?'),('5','Can synthetic worlds serve as valid benchmarks without rewarding simulator-specific shortcuts?'),('6','What data governance, safety and provenance standards apply to learned environments?')]
for i,(n,q) in enumerate(prompts):
    col=TEAL if i%2==0 else BLUE; x=.75+(i%2)*6.1; y=1.9+(i//2)*1.48
    rect(s,x,y,.48,.48,col,True); text(s,x,y+.1,.48,.22,n,13,NAVY,True,align=PP_ALIGN.CENTER); text(s,x+.7,y-.02,5.1,.86,q,14,INK)

#11 seminar
s=base('A 45-minute seminar plan','10  /  TEACHING USE','Optional structure for graduate discussion.',11)
segments=[('0–8 min','Agree on terminology','What makes a model a model of the world?'),('8–20 min','Contrast two paradigms','Dreamer-style latent control vs. JEPA-style predictive features'),('20–32 min','Interrogate evidence','Choose one benchmark claim; inspect data, baselines, horizon and transfer'),('32–42 min','Debate a failure mode','When would a plausible imagined future cause harmful action?'),('42–45 min','Takeaway','State one falsifiable criterion for “world understanding”.')]
for i,(tm,h,d) in enumerate(segments):
    y=1.9+i*.91; text(s,.8,y,1.35,.28,tm,12,TEAL,True); text(s,2.3,y,2.75,.3,h,15,INK,True); text(s,5.25,y,6.95,.43,d,13,MUTED); rect(s,.8,y+.54,11.6,.012,PANEL2)

#12 refs
s=base('Selected reading','11  /  REFERENCES','Primary papers and official research pages; links embedded in titles.',12)
refs=[
 ('Ha & Schmidhuber (2018). “World Models.” arXiv:1803.10122','https://arxiv.org/abs/1803.10122'),
 ('Schrittwieser et al. (2020). “Mastering Atari, Go, Chess and Shogi by Planning with a Learned Model.” Nature 588.','https://doi.org/10.1038/s41586-020-03051-4'),
 ('Hafner et al. (2023). “Mastering Diverse Domains through World Models.” arXiv:2301.04104; Nature 2025.','https://arxiv.org/abs/2301.04104'),
 ('Bruce et al. (2024). “Genie: Generative Interactive Environments.” ICML 2024 / arXiv:2402.15391.','https://arxiv.org/abs/2402.15391'),
 ('LeCun (2022). “A Path Towards Autonomous Machine Intelligence.” OpenReview.','https://openreview.net/forum?id=BZ5a1r-kVsf'),
 ('Assran et al. (2025). “V-JEPA 2: Self-Supervised Video Models Enable Understanding, Prediction and Planning.” arXiv:2506.09985.','https://arxiv.org/abs/2506.09985'),
 ('Google DeepMind (2024). “Genie 2: A large-scale foundation world model.” Research blog.','https://deepmind.google/blog/genie-2-a-large-scale-foundation-world-model/')]
for i,(label,url) in enumerate(refs):
    y=1.78+i*.69; text(s,.78,y,11.7,.42,label,11,INK)
    # hyperlink on a small linked label, avoiding long URL clutter
    box=text(s,11.95,y, .55,.3,'↗',12,TEAL,True,align=PP_ALIGN.RIGHT)
    box.text_frame.paragraphs[0].runs[0].hyperlink.address=url
text(s,.8,6.75,11.5,.2,'Prepared as an introductory synthesis; claims are bounded by the cited papers and their evaluations.',9,MUTED)

prs.core_properties.title='World Models in Artificial Intelligence: A Professor-Facing Survey'
prs.core_properties.subject='Research survey of world models, predictive representations, model-based control, and interactive environments'
prs.core_properties.author='OpenAI'
prs.save(OUT)
print(OUT, len(prs.slides))
