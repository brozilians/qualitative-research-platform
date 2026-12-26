import { useState, useRef, useEffect, useCallback } from "react";
import mammoth from "mammoth";
import * as XLSX from "xlsx";
import * as d3 from "d3";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, LineChart, Line, ComposedChart, Legend, ReferenceLine, CartesianGrid, Scatter, ScatterChart, ZAxis } from "recharts";

const STYLES = `
@import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,400;0,500;0,600;1,400&family=DM+Sans:wght@300;400;500&display=swap');
@keyframes spin { to { transform: rotate(360deg); } }
@keyframes fadeIn { from { opacity:0; transform:translateY(6px); } to { opacity:1; transform:translateY(0); } }
@keyframes slideUp { from { opacity:0; transform:translateY(20px); } to { opacity:1; transform:translateY(0); } }
@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:0.5} }
* { box-sizing: border-box; }
`;

// ─── CONSTANTS ────────────────────────────────────────────────────────────────
const WELTON_THEMES = [
  { id:'t1',  name:'Recovery experiences',                     color:'#1A5C9E', bg:'#D4E8F9' },
  { id:'t2',  name:'Serious leisure engagement',               color:'#0A6B52', bg:'#C6EDE1' },
  { id:'t3',  name:'Cross-domain cognitive transfer',          color:'#4A3DAF', bg:'#DED9F8' },
  { id:'t4',  name:'Resource dynamics',                        color:'#A86A12', bg:'#FAE6B8' },
  { id:'t5',  name:'Leadership and team impact',               color:'#852B10', bg:'#F8D5CA' },
  { id:'t6',  name:'Identity and self-efficacy',               color:'#852B4E', bg:'#F7D3E4' },
  { id:'t7',  name:'AI transformation context',                color:'#386510', bg:'#D3EBB8' },
  { id:'t8',  name:'Self-determination and flow',              color:'#1A6B7A', bg:'#C4EAF0' },
  { id:'t9',  name:'Boundary management and leisure crafting', color:'#5E4498', bg:'#E0D8F8' },
  { id:'t10', name:'Organisational and social context',        color:'#5C3D17', bg:'#F0DFC4' },
];
const WELTON_CODES = [
  { id:1,  theme:'t1', name:'Psychological detachment', def:'Participant mentally switches off from work-related thoughts during leisure time.', example:'When I am at the chess board on Saturday morning, I genuinely forget about the project deadline. My brain goes somewhere else entirely.', include:'Direct statements of not thinking about work; mental absence from work concerns during leisure.', exclude:'Physical absence from workplace alone; physically at home but mentally engaged with work.', theory:'Sonnentag & Fritz, 2007' },
  { id:2,  theme:'t1', name:'Relaxation', def:'Low-activation, restorative states during leisure — reduction in tension, stress, and cognitive arousal.', theory:'Sonnentag & Fritz, 2007' },
  { id:3,  theme:'t1', name:'Mastery experience', def:'Acquiring new skills or completing challenges outside work that generate a sense of accomplishment.', theory:'Sonnentag & Fritz, 2007' },
  { id:4,  theme:'t1', name:'Leisure control and autonomy', def:'Participant freely chooses how to spend non-work time according to personal preferences, free from external demands.', theory:'Sonnentag & Fritz, 2007' },
  { id:5,  theme:'t1', name:'Recovery paradox', def:'Demanding leisure activities produce better recovery outcomes than passive rest — high-effort leisure restores more than low-effort rest.', theory:'Sonnentag, 2012' },
  { id:6,  theme:'t1', name:'Sleep and neurobiological restoration', def:'Role of sleep quality and quantity in recovery, cognitive performance, and neurobiological restoration.', theory:'Hofmann & Sawyer, 2025' },
  { id:7,  theme:'t2', name:'Perseverance and commitment', def:'Sustained effort, dedication, and persistence in leisure despite obstacles, plateaus, or competing demands.', theory:'Stebbins, 1982; 2020' },
  { id:8,  theme:'t2', name:'Unique ethos', def:'Distinctive culture, values system, or community identity associated with the serious leisure activity.', theory:'Stebbins, 1982; 2020' },
  { id:9,  theme:'t2', name:'Personal effort and career progression', def:'Structured development in leisure — training, progression milestones, and measurable improvement over time.', theory:'Stebbins, 1982; 2020' },
  { id:10, theme:'t2', name:'Durable benefits', def:'Lasting personal outcomes from leisure — skills, knowledge, relationships, or qualities that persist over time.', theory:'Stebbins, 1982; 2020' },
  { id:11, theme:'t2', name:'Casual leisure contrast', def:'Participant contrasts serious leisure with passive activities, expressing greater benefit from demanding engagement.', theory:'Stebbins, 2020' },
  { id:12, theme:'t2', name:'Flow state during leisure', def:'Complete absorption where time distorts, self-consciousness disappears, and activity feels intrinsically rewarding.', example:'When I am deep in a painting, I lose track of time entirely. Two hours pass and it feels like twenty minutes.', include:'Time distortion; complete mental absorption; loss of self-consciousness; intrinsic reward.', exclude:'General enjoyment without absorption quality; relaxation states without full engagement.', theory:'Csikszentmihalyi, 1996' },
  { id:13, theme:'t2', name:'Leisure investment depth', def:'Psychological, financial, temporal, or social weight of commitment to the leisure activity.', example:'I spend more on my photography equipment than on my car. I have taken unpaid leave to do a workshop in Iceland.', include:'Statements about time, money, or social capital invested; sacrifice or trade-offs to sustain the activity.', exclude:'Objective duration data without psychological weight.', theory:'Stebbins, 1982; 2020; Hobfoll, 2001' },
  { id:14, theme:'t3', name:'Explicit skill transfer', def:'Participant explicitly applies a skill, technique, mindset, or approach learned in leisure to a work situation.', example:'The patience I developed in pottery — waiting for things to dry, not rushing — I consciously bring to change management.', include:'Direct first-person transfer statements; causal narrative linking hobby to work behaviour.', exclude:'General claims of being well-rounded; vague improvement without specifying mechanism.', theory:'Gentner & Holyoak, 1997; Eschleman et al., 2014' },
  { id:15, theme:'t3', name:'Analogical reasoning', def:'Uses metaphor, analogy, or structural parallel drawn from hobby domain to explain or solve a work problem.', example:'Running a transformation is like running an ultra-marathon. You do not sprint at the start. You manage your energy.', include:'Explicit metaphors or analogies drawing structural parallels between hobby and work.', exclude:'Casual use of sport metaphors as idioms without genuine structural mapping.', theory:'Gentner & Holyoak, 1997' },
  { id:16, theme:'t3', name:'Cognitive flexibility signal', def:'Ability to shift perspective, reframe a problem, or think in novel ways — linked to cross-domain experience.', example:'Theatre taught me to hold multiple characters\' truths simultaneously. Now I can genuinely inhabit the other side\'s perspective in negotiations.', include:'Perspective-shifting, reframing, or viewing problems from multiple angles attributed to cross-domain experience.', exclude:'General problem-solving not linked to cross-domain experience.', theory:'Miyake et al., 2000' },
  { id:17, theme:'t3', name:'Divergent thinking activation', def:'Creative or innovative moment at work attributed to mental states generated by leisure activity.', example:'I had the idea for our new product structure while I was hiking. Ideas just started connecting that had not connected before.', include:'Creative insights during or shortly after leisure; unusual connections between ideas.', exclude:'Creative insights at work with no reference to leisure or recovery states.', theory:'Mednick, 1962; Amabile, 1996' },
  { id:18, theme:'t3', name:'Cross-domain rule-switching', def:'Importing rules, norms, logic, or mental models from leisure domain into work — applying a fundamentally different framework.', example:'In improv comedy, the rule is: never block, always accept and build. I started applying that in brainstorming sessions.', include:'Importing frameworks, rules, or mental models from leisure into work.', theory:'Campbell-Nowlin, 2024; Epstein, 2019' },
  { id:19, theme:'t4', name:'Resource gain spiral', def:'Positive cycle where recovery leads to improved capacity, enabling better performance or more effective recovery — a self-reinforcing upward spiral.', theory:'Hobfoll, 2001; Fredrickson, 2001' },
  { id:20, theme:'t4', name:'Resource loss spiral', def:'Negative cycle where depletion reduces capacity for recovery, leading to further depletion — a downward spiral.', theory:'Hobfoll, 2001' },
  { id:21, theme:'t4', name:'Change fatigue', def:'Exhaustion from sustained exposure to organisational transformation — distinct from general work stress; a depletion of adaptive capacity.', theory:'Hobfoll, 2001' },
  { id:22, theme:'t4', name:'Recovery as proactive investment', def:'Leisure framed as deliberate, strategic investment in the personal resource base — treating recovery as proactive.', theory:'Hobfoll, 2001' },
  { id:23, theme:'t4', name:'Recovery self-efficacy', def:'Confidence in own ability to recover effectively — belief in having the skills and routines to restore after high-demand periods.', theory:'Bandura, 1997' },
  { id:24, theme:'t4', name:'Longitudinal change narrative', def:'Participant reflects on how recovery capacity, leisure engagement, or well-being has changed over time.', theory:'Hobfoll, 2001' },
  { id:25, theme:'t5', name:'Emotional contagion — downward', def:'Leader\'s emotional or energetic state transmitting to the team, affecting team mood, engagement, or stress levels.', theory:'Hatfield et al., 1993' },
  { id:26, theme:'t5', name:'Resonant leadership', def:'Leading with emotional attunement, empathy, and connection — generating positive resonance in the team.', theory:'Boyatzis & McKee, 2005' },
  { id:27, theme:'t5', name:'Team resilience modelling', def:'Intentionally or unintentionally modelling resilience, recovery, or healthy coping for the team through visible behaviour.', theory:'Sonnentag, 2012' },
  { id:28, theme:'t5', name:'Leadership identity enrichment', def:'Serious leisure enriches, deepens, or reaffirms identity as a leader — actively shaping how the participant leads.', theory:'Stebbins, 2020; Campbell-Nowlin, 2024' },
  { id:29, theme:'t5', name:'Post-recovery performance uplift', def:'Measurable or perceptible improvements in leadership performance following a period of effective recovery.', example:'I notice it every time. A weekend where I really disconnected — I come back sharper. Better decisions. More patience.', include:'Improved performance or decision quality following leisure; temporal link between recovery quality and performance.', exclude:'General work-life balance claims without specific performance implications.', theory:'Sonnentag, 2012' },
  { id:30, theme:'t6', name:'Professional identity threat', def:'Professional identity feels threatened by automation, restructuring, or AI-driven transformation.', example:'When we announced the AI would handle the analysis my team had always done, there was a visible identity crisis. What are we, if not that?', include:'Identity disruption caused by technological or organisational change; existential dimensions of transformation.', exclude:'General anxiety about job security without identity implications.', theory:'Weiss & Cropanzano, 1996' },
  { id:31, theme:'t6', name:'Hobby as identity anchor', def:'Leisure provides a stable, valued identity independent of professional role — a safe harbour when professional identity is under pressure.', example:'No matter what is happening at work — restructures, redundancies, uncertainty — I am still a sculptor. Nobody can take that.', include:'Hobby as source of stable self-worth independent of work; buffer against professional identity threats.', exclude:'Hobbies described purely for relaxation value without identity investment.', theory:'Stebbins, 2020; Campbell-Nowlin, 2024' },
  { id:32, theme:'t6', name:'Self-efficacy spillover', def:'Achieving competence in leisure increases general capability confidence that spills over into the professional context.', example:'Every time I finish a difficult piece on the piano, something shifts in me. I feel more capable in general.', theory:'Bandura, 1997; Campbell-Nowlin, 2024' },
  { id:33, theme:'t6', name:'Growth mindset signal', def:'Belief that abilities can be developed through effort — expressed in the participant\'s approach to both leisure and work challenges.', theory:'Dweck, 2006' },
  { id:34, theme:'t6', name:'Affective event impact', def:'A specific positive or negative work event and its affective consequences — and how leisure engagement buffers or amplifies those consequences.', theory:'Weiss & Cropanzano, 1996' },
  { id:35, theme:'t7', name:'AI-driven cognitive demand', def:'Elevated cognitive demands arising from AI implementation — managing outputs, redefining roles, or navigating human-AI collaboration.', theory:'Campbell-Nowlin, 2024' },
  { id:36, theme:'t7', name:'Human premium awareness', def:'Awareness that skills AI cannot replicate — creativity, emotional intelligence, complex judgement — are becoming more professionally valuable.', theory:'Campbell-Nowlin, 2024' },
  { id:37, theme:'t7', name:'Transformation perpetuity', def:'Organisational change described as a permanent state — continuous disruption and uncertainty as the new normal.', theory:'Campbell-Nowlin, 2024' },
  { id:38, theme:'t7', name:'AI-hobby creative parallel', def:'Connection between creative leisure activities and capacity to work with or manage AI systems effectively.', theory:'Campbell-Nowlin, 2024; Epstein, 2019' },
  { id:39, theme:'t7', name:'Wellbeing under automation', def:'Specific well-being challenges of working in an automated environment — identity uncertainty or pressure to demonstrate irreplaceability.', theory:'Campbell-Nowlin, 2024' },
  { id:40, theme:'t8', name:'Autonomy need satisfaction', def:'Acting in accordance with own values and interests during leisure — feeling volitional and free from external pressure.', theory:'Deci & Ryan, 2000' },
  { id:41, theme:'t8', name:'Competence need satisfaction', def:'Feeling effective and capable in the leisure domain — mastery satisfying the need to feel competent.', theory:'Deci & Ryan, 2000' },
  { id:42, theme:'t8', name:'Relatedness need satisfaction', def:'Genuine connection, belonging, and care within the leisure context — satisfying the need for meaningful connection.', theory:'Deci & Ryan, 2000' },
  { id:43, theme:'t8', name:'Basic needs thwarting', def:'Psychological needs frustrated at work — autonomy, competence, or relatedness — with leisure serving as compensation.', theory:'Deci & Ryan, 2000' },
  { id:44, theme:'t9', name:'Segmentation strategy', def:'Actively maintaining a hard boundary between work and leisure using behavioural, temporal, or spatial strategies.', theory:'Kreiner, 2006' },
  { id:45, theme:'t9', name:'Integration strategy', def:'Preference for blending work and leisure — finding that integration rather than separation serves recovery.', theory:'Kreiner, 2006' },
  { id:46, theme:'t9', name:'Boundary violation', def:'Unwanted intrusion of work into leisure time or space — experienced as disruptive or distressing.', theory:'Kreiner, 2006' },
  { id:47, theme:'t9', name:'Leisure crafting — proactive', def:'Deliberately seeking leisure that builds skills, fosters connections, or generates personal challenges.', theory:'Petrou et al., 2012' },
  { id:48, theme:'t9', name:'Leisure crafting — social', def:'Proactively building social connections and relationships within the leisure domain.', theory:'Petrou et al., 2012' },
  { id:49, theme:'t10', name:'Organisational recovery culture', def:'Extent to which the organisation\'s culture supports or undermines employee recovery.', theory:'Sonnentag, 2012' },
  { id:50, theme:'t10', name:'Manager recovery modelling', def:'Direct manager models healthy recovery behaviour, shaping the participant\'s permission to recover.', theory:'Sonnentag, 2012' },
  { id:51, theme:'t10', name:'Social support for leisure', def:'Role of significant others — partner, family, friends — in enabling or inhibiting serious leisure engagement.', theory:'Hobfoll, 2001' },
  { id:52, theme:'t10', name:'Prosocial motivation spillover', def:'Serious leisure involving community or mentoring amplifies motivation to contribute to others at work.', example:'Coaching the junior athletes has reminded me what it feels like to help someone discover they are capable of more than they thought.', include:'Leisure involving helping or mentoring; explicit connection between prosocial leisure and prosocial motivation at work.', theory:'Grant, 2012' },
  { id:53, theme:'t10', name:'Citizenship behaviour link', def:'Discretionary voluntary behaviour at work — helping, sharing, going beyond role — linked to recovery state or leisure engagement.', example:'When I am recovered and energised, I naturally become more generous at work. When I am depleted, I just try to survive.', include:'Voluntary, discretionary pro-organisational behaviour linked to recovery quality.', exclude:'Formal role behaviour with no connection to recovery state.', theory:'Organ, 1988; Zhu & Zhang, 2025' },
];

const CODEBOOKS = [
  { id:'welton', name:'Welton v2.1 — Serious Leisure & Leadership', short:'Welton v2.1', isDefault:true, description:'Beyond the Office: Hobbies, Recovery, Innovation and Leadership Performance. BI Norwegian Business School.', themes:WELTON_THEMES, codes:WELTON_CODES },
  { id:'saldana', name:"Saldaña — General Qualitative Coding", short:'Saldaña', description:"Based on Saldaña's Coding Manual for Qualitative Researchers (2016). Universal coding methods across all qualitative traditions.", themes:[{id:'D',name:'Descriptive coding',color:'#1E40AF',bg:'#DBEAFE'},{id:'P',name:'Process coding',color:'#065F46',bg:'#D1FAE5'},{id:'E',name:'Emotional coding',color:'#BE185D',bg:'#FCE7F3'},{id:'V',name:'Values coding',color:'#7C3AED',bg:'#EDE9FE'},{id:'F',name:'Pattern / focused coding',color:'#B45309',bg:'#FEF3C7'}], codes:[{id:'D1',theme:'D',name:'Topic descriptor',def:'Noun-based code summarising the basic topic or subject matter.',theory:'Saldaña, 2016'},{id:'D2',theme:'D',name:'Setting / context',def:'Where, when, or under what circumstances events occur.',theory:'Saldaña, 2016'},{id:'D3',theme:'D',name:'Actor / participant',def:'Key people, roles, or actors in the participant\'s account.',theory:'Saldaña, 2016'},{id:'P1',theme:'P',name:'Action / event',def:'Gerund-based code capturing participant actions or behaviours in motion.',theory:'Saldaña, 2016'},{id:'P2',theme:'P',name:'Sequence / routine',def:'Patterns of action occurring in a recurring or sequential order.',theory:'Saldaña, 2016'},{id:'P3',theme:'P',name:'Strategy',def:'Deliberate actions taken to achieve a goal or manage a situation.',theory:'Saldaña, 2016'},{id:'E1',theme:'E',name:'Emotion expressed',def:'An emotion the participant explicitly names or describes experiencing.',theory:'Saldaña, 2016'},{id:'E2',theme:'E',name:'Emotion recalled',def:'An emotion the participant reports having experienced in the past.',theory:'Saldaña, 2016'},{id:'E3',theme:'E',name:'Evaluative feeling',def:'A valenced assessment the participant makes about a person, event, or situation.',theory:'Saldaña, 2016'},{id:'V1',theme:'V',name:'Value statement',def:'What the participant believes is important, good, or right.',theory:'Saldaña, 2016'},{id:'V2',theme:'V',name:'Attitude',def:'A general orientation or stance the participant holds toward something.',theory:'Saldaña, 2016'},{id:'V3',theme:'V',name:'Belief',def:'What the participant holds to be true about the world or themselves.',theory:'Saldaña, 2016'},{id:'F1',theme:'F',name:'Pattern / theme',def:'A recurring pattern identified across multiple data segments.',theory:'Saldaña, 2016'},{id:'F2',theme:'F',name:'Concept / category',def:'An abstract concept grouping related codes under a higher-order label.',theory:'Saldaña, 2016'},{id:'F3',theme:'F',name:'Theoretical construct',def:'A code connecting empirical observation to an existing theoretical concept.',theory:'Saldaña, 2016'}] },
  { id:'gioia', name:'Gioia Methodology — Grounded Theory', short:'Gioia', description:'Based on Gioia, Corley & Hamilton (2013). Systematic grounded theory: 1st-order concepts → 2nd-order themes → aggregate dimensions.', themes:[{id:'1st',name:'1st-order concepts (informant terms)',color:'#1E40AF',bg:'#DBEAFE'},{id:'2nd',name:'2nd-order themes (researcher constructs)',color:'#065F46',bg:'#D1FAE5'},{id:'agg',name:'Aggregate dimensions (theoretical)',color:'#7C2D12',bg:'#FEE2E2'}], codes:[{id:'G1',theme:'1st',name:'In-vivo term',def:"Participant's own language and terminology — coded exactly as stated, preserving informant voice.",theory:'Gioia et al., 2013'},{id:'G2',theme:'1st',name:'Informant category',def:"A category as the participant understands or describes it — emic perspective.",theory:'Gioia et al., 2013'},{id:'G3',theme:'1st',name:'Vernacular concept',def:"A concept expressed in the participant's own idiom or professional language.",theory:'Gioia et al., 2013'},{id:'G4',theme:'2nd',name:'Researcher construct',def:'A more abstract category constructed to capture patterns across informant terms — etic perspective.',theory:'Gioia et al., 2013'},{id:'G5',theme:'2nd',name:'Emergent theme',def:'A theme emerging from patterns across multiple 1st-order concepts.',theory:'Gioia et al., 2013'},{id:'G6',theme:'2nd',name:'Theoretical bridge',def:'A category beginning to bridge empirical observation with existing theory.',theory:'Gioia et al., 2013'},{id:'G7',theme:'agg',name:'Core dimension',def:'An overarching dimension capturing the essence of multiple 2nd-order themes.',theory:'Gioia et al., 2013'},{id:'G8',theme:'agg',name:'Theoretical construct',def:'An abstract construct at the level of existing theory that explains the aggregate pattern.',theory:'Gioia et al., 2013'}] },
];

const METHODOLOGIES = [
  { id:'thematic',  name:'Thematic Analysis', abbr:'TA',  color:'#2563A8', desc:'Braun & Clarke — patterns and themes within data' },
  { id:'grounded',  name:'Grounded Theory',   abbr:'GT',  color:'#0A6B52', desc:'Inductive theory-building through iterative coding' },
  { id:'ipa',       name:'IPA',               abbr:'IPA', color:'#7C3AED', desc:'Interpretative Phenomenological Analysis — lived experience' },
  { id:'content',   name:'Content Analysis',  abbr:'CA',  color:'#B45309', desc:'Systematic categorisation and frequency analysis' },
  { id:'narrative', name:'Narrative Analysis',abbr:'NA',  color:'#BE185D', desc:'Stories, identity, and meaning through language' },
  { id:'framework', name:'Framework Analysis',abbr:'FA',  color:'#0E7490', desc:'Structured applied approach for policy/health research' },
  { id:'discourse', name:'Discourse Analysis',abbr:'DA',  color:'#4B5563', desc:'Language, power, and social construction of meaning' },
];

const DATA_TYPES = ['Interview transcript','Focus group transcript','Field notes / observations','Document / text source','Diary entry'];

const MEMO_TYPES = [
  { id:'analytical',     name:'Analytical',     color:'#0A6B52', bg:'#C6EDE1', icon:'◈', desc:'Interpreting patterns and meaning in the data' },
  { id:'methodological', name:'Methodological', color:'#1A5C9E', bg:'#D4E8F9', icon:'⚙', desc:'Coding decisions, process notes, consistency' },
  { id:'reflexivity',    name:'Reflexivity',    color:'#852B4E', bg:'#F7D3E4', icon:'◉', desc:'Researcher positionality, bias, subjectivity' },
  { id:'theoretical',    name:'Theoretical',    color:'#4A3DAF', bg:'#DED9F8', icon:'◆', desc:'Linking data to theoretical frameworks' },
];

const AUDIT_CATEGORIES = {
  ANALYSIS:   { color:'#1A5C9E', bg:'#D4E8F9', icon:'⚙',  label:'Analysis' },
  CODING:     { color:'#0A6B52', bg:'#C6EDE1', icon:'📍', label:'Coding' },
  CODEBOOK:   { color:'#4A3DAF', bg:'#DED9F8', icon:'📖', label:'Codebook' },
  MEMO:       { color:'#852B4E', bg:'#F7D3E4', icon:'📝', label:'Memo' },
  SESSION:    { color:'#5C3D17', bg:'#F0DFC4', icon:'🗄',  label:'Session' },
  EXPORT:     { color:'#386510', bg:'#D3EBB8', icon:'↓',  label:'Export' },
  INTERRATER: { color:'#1A6B7A', bg:'#C4EAF0', icon:'κ',  label:'Inter-rater' },
};

// Confidence thresholds
const CONF_HIGH = 0.80;
const CONF_MED  = 0.60;
function confLabel(c) { return c>=CONF_HIGH?'High':c>=CONF_MED?'Moderate':'Low'; }
function confColor(c) { return c>=CONF_HIGH?'#15803d':c>=CONF_MED?'#b45309':'#dc2626'; }
function confBg(c)    { return c>=CONF_HIGH?'#f0fdf4':c>=CONF_MED?'#fffbeb':'#fef2f2'; }

// ─── PROVENANCE CONSTANTS ────────────────────────────────────────────────────
const API_URL = '/api/messages'; // web build: answered inside the browser by src/ai/handler.js
const TOOL_VERSION = 'QRP 1.0';
const MODEL_ID = 'claude-sonnet-4-20250514';
const PROMPT_VERSION = 'qrp-prompts-2026.09';
const EXTRACTION_TEMPERATURE = 0; // structured extraction runs at temperature 0 for repeatability

// The model that actually answered (the server may use a different one from the name requested).
const MODELS_SEEN = new Set();
function modelsInUse() { return MODELS_SEEN.size ? [...MODELS_SEEN] : [MODEL_ID]; }
function providerOf(modelText) {
  const m = String(modelText || '').toLowerCase();
  if (m.includes('claude')) return 'Anthropic';
  if (m.includes('gemini')) return 'Google Gemini';
  return 'AI provider';
}
// Google advises leaving temperature at its default for Gemini 3.x, so the local server does not send it.
function usesDefaultSampling(modelText) { return /gemini-3/i.test(String(modelText || '')); }

// ─── RESILIENT JSON PARSER ───────────────────────────────────────────────────
// Tolerates markdown fences, surrounding prose, trailing commas, and truncated output.
function parseJSONResilient(text) {
  if (!text || typeof text !== 'string') throw new Error('Empty response from model');
  let s = text.replace(/```json/gi, '').replace(/```/g, '').trim();

  // 1. Direct attempt
  try { return JSON.parse(s); } catch {}

  // 2. Locate the outermost JSON structure: array preferred, else object
  const firstArr = s.indexOf('['), firstObj = s.indexOf('{');
  let start = -1, openCh = '', closeCh = '';
  if (firstArr !== -1 && (firstObj === -1 || firstArr < firstObj)) { start = firstArr; openCh = '['; closeCh = ']'; }
  else if (firstObj !== -1) { start = firstObj; openCh = '{'; closeCh = '}'; }
  if (start === -1) throw new Error('No JSON structure found in model response');

  // Walk forward, respecting strings/escapes, to find the matching close
  let depth = 0, end = -1, inStr = false, esc = false;
  for (let i = start; i < s.length; i++) {
    const ch = s[i];
    if (esc) { esc = false; continue; }
    if (ch === '\\') { esc = true; continue; }
    if (ch === '"') { inStr = !inStr; continue; }
    if (inStr) continue;
    if (ch === openCh) depth++;
    else if (ch === closeCh) { depth--; if (depth === 0) { end = i; break; } }
  }
  let candidate = end !== -1 ? s.slice(start, end + 1) : s.slice(start);

  // 3. Try the extracted candidate
  try { return JSON.parse(candidate); } catch {}

  // 4. Remove trailing commas
  let repaired = candidate.replace(/,(\s*[}\]])/g, '$1');
  try { return JSON.parse(repaired); } catch {}

  // 5. Truncated output, close any open brackets
  if (end === -1) {
    let trimmed = repaired.replace(/,\s*$/, '').replace(/:\s*"[^"]*$/, ':""');
    const stack = []; let iS = false, eS = false;
    for (const ch of trimmed) {
      if (eS) { eS = false; continue; }
      if (ch === '\\') { eS = true; continue; }
      if (ch === '"') { iS = !iS; continue; }
      if (iS) continue;
      if (ch === '[' || ch === '{') stack.push(ch);
      else if (ch === ']' || ch === '}') stack.pop();
    }
    if (iS) trimmed += '"';
    while (stack.length) trimmed += stack.pop() === '[' ? ']' : '}';
    try { return JSON.parse(trimmed.replace(/,(\s*[}\]])/g, '$1')); } catch {}
  }

  throw new Error('Model returned malformed JSON that could not be repaired');
}

// ─── API CALL WITH RETRY + BACKOFF ───────────────────────────────────────────
// Retries transient failures (429, 5xx, overloaded, network). Returns concatenated text.
async function callAnthropic({ messages, system, maxTokens = 4000, model = MODEL_ID, temperature, maxRetries = 3, signal }) {
  let lastErr;
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      const resp = await fetch(API_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ model, max_tokens: maxTokens, ...(system ? { system } : {}), ...(temperature !== undefined ? { temperature } : {}), messages }),
        signal,
      });
      // Retryable HTTP statuses
      if (resp.status === 429 || resp.status >= 500) {
        lastErr = new Error(`Service busy (HTTP ${resp.status})`);
        if (attempt < maxRetries) { await new Promise(r => setTimeout(r, Math.min(1500 * 2 ** attempt, 12000))); continue; }
        throw lastErr;
      }
      const data = await resp.json();
      if (data.error) {
        const t = data.error.type || '';
        if ((t.includes('overloaded') || t.includes('rate_limit')) && attempt < maxRetries) {
          lastErr = new Error(data.error.message);
          await new Promise(r => setTimeout(r, Math.min(1500 * 2 ** attempt, 12000)));
          continue;
        }
        // Anything else (bad key, used-up quota, invalid request) will not fix itself, so do not retry it.
        throw Object.assign(new Error(data.error.message || 'API error'), { fatal: true });
      }
      if (data.model) MODELS_SEEN.add(String(data.model));
      const out = (data.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
      if (!out.trim()) throw new Error('Model returned an empty response');
      return out;
    } catch (e) {
      lastErr = e;
      // Network errors are retryable; explicit aborts are not
      if (e.name === 'AbortError' || e.fatal) throw e;
      if (attempt < maxRetries) { await new Promise(r => setTimeout(r, Math.min(1500 * 2 ** attempt, 12000))); continue; }
    }
  }
  throw lastErr || new Error('API call failed after multiple attempts');
}

// ─── UTILITIES ────────────────────────────────────────────────────────────────
function codebookToPrompt(cb, extra=[]) {
  let out = `CODEBOOK: ${cb.name}\n${cb.description}\n\n`;
  cb.themes.forEach(t => {
    out += `--- ${t.name} ---\n`;
    [...cb.codes,...extra].filter(c=>c.theme===t.id).forEach(c=>{out+=`[${c.id}] ${c.name}: ${c.def||c.definition||''}\n`;});
    out += '\n';
  });
  return out;
}

function methodologyPrompt(ids) {
  const map = {
    thematic:'### Thematic Analysis (Braun & Clarke)\nIdentify recurring patterns. For each theme: name it, describe it, show supporting quotes, note which codes cluster under it.',
    grounded:'### Grounded Theory\nApply open coding (label concepts), axial coding (relationships), and propose core categories for theory-building.',
    ipa:'### IPA\nFocus on lived experience and meaning-making. Identify experiential themes capturing the texture of experience.',
    content:'### Content Analysis\nApply codes systematically and note each occurrence. Provide a structured frequency summary.',
    narrative:'### Narrative Analysis\nAnalyse the narrative arc, identity claims, temporal structure, and what the story reveals about sense of self.',
    framework:'### Framework Analysis\nApply the codebook as a structured analytical framework. Map segments to categories; identify gaps and exceptions.',
    discourse:'### Discourse Analysis\nAnalyse language, rhetoric, and positioning. What discourses are drawn upon? What is normalised or marginalised?',
  };
  return ids.map(id=>map[id]).filter(Boolean).join('\n\n');
}

function calculateKappa(aiCodes, humanCodes) {
  if (!aiCodes.length || humanCodes.length!==aiCodes.length) return null;
  const n=aiCodes.length; let agree=0;
  aiCodes.forEach((c,i)=>{if(c===humanCodes[i])agree++;});
  const Po=agree/n;
  const all=[...new Set([...aiCodes,...humanCodes])];
  const Pe=all.reduce((s,c)=>s+(aiCodes.filter(x=>x===c).length/n)*(humanCodes.filter(x=>x===c).length/n),0);
  if(Pe===1)return 1;
  return (Po-Pe)/(1-Pe);
}

function kappaLabel(k) {
  if(k===null||k===undefined) return {label:'—',color:'#9ca3af'};
  if(k>=0.81) return {label:'Almost perfect',color:'#15803d'};
  if(k>=0.61) return {label:'Substantial',color:'#0e7490'};
  if(k>=0.41) return {label:'Moderate',color:'#b45309'};
  if(k>=0.21) return {label:'Fair',color:'#be185d'};
  return {label:'Poor',color:'#dc2626'};
}

function extractTextFromHTML(html) {
  const dsMatches = html.match(/data-search="([^"]{80,})"/g)||[];
  if (dsMatches.length>=5) return dsMatches.map(m=>m.replace(/^data-search="/,'').replace(/"$/,'').replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>')).join('\n\n---\n\n');
  return html.replace(/<style[^>]*>[\s\S]*?<\/style>/gi,' ').replace(/<script[^>]*>[\s\S]*?<\/script>/gi,' ').replace(/<[^>]+>/g,' ').replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&nbsp;/g,' ').replace(/\s+/g,' ').trim();
}

function mdToHtml(text) {
  if(!text) return '';
  return text.split('\n').map(line=>{
    const esc = line.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
    const fmt = s=>s.replace(/\*\*([^*]+)\*\*/g,'<b>$1</b>').replace(/\*([^*]+)\*/g,'<i>$1</i>');
    if(esc.startsWith('## ')) return `<h2 style="font-size:13pt;color:#1a3a2e;margin:14pt 0 4pt">${fmt(esc.slice(3))}</h2>`;
    if(esc.startsWith('### ')) return `<h3 style="font-size:11pt;color:#2d5c48;margin:10pt 0 3pt">${fmt(esc.slice(4))}</h3>`;
    if(esc.match(/^[-•]\s/)) return `<p style="margin:0 0 4pt 14pt">• ${fmt(esc.slice(2))}</p>`;
    if(!esc.trim()) return '<p style="margin:4pt 0">&nbsp;</p>';
    return `<p style="margin:0 0 5pt">${fmt(esc)}</p>`;
  }).join('\n');
}

function generateWordDoc({ participants, results, synthesis, activeCB, selectedMethodologies, memos, projectName, auditLog=[] }) {
  const date = new Date().toLocaleDateString('en-GB',{year:'numeric',month:'long',day:'numeric'});
  const methods = selectedMethodologies.map(id=>METHODOLOGIES.find(m=>m.id===id)?.name).filter(Boolean).join(', ');
  const validPs = participants.filter(p=>results[p.id]);
  const title = projectName?.trim() || 'Qualitative Research Analysis Report';

  // Audit trail summary for appendix
  const auditSection = auditLog.length>0 ? `
    <div style="page-break-before:always">
      <h1 style="font-size:16pt;color:#1a3a2e;border-bottom:2pt solid #1a3a2e;padding-bottom:6pt">Appendix: Audit Trail</h1>
      <p style="font-size:9pt;color:#6b6b6b;margin:0 0 12pt">${auditLog.length} entries recorded · Generated ${date}</p>
      <table style="width:100%;border-collapse:collapse;font-size:9pt">
        <tr style="background:#1a3a2e;color:#fff">
          <td style="padding:5pt 7pt;font-weight:bold">Timestamp</td>
          <td style="padding:5pt 7pt;font-weight:bold">Category</td>
          <td style="padding:5pt 7pt;font-weight:bold">Action</td>
          <td style="padding:5pt 7pt;font-weight:bold">Description</td>
        </tr>
        ${auditLog.map((e,i)=>`<tr style="background:${i%2===0?'#fff':'#f8f8f8'}">
          <td style="padding:4pt 7pt;color:#6b6b6b">${new Date(e.timestamp).toLocaleString('en-GB')}</td>
          <td style="padding:4pt 7pt;color:${AUDIT_CATEGORIES[e.category]?.color||'#888'};font-weight:600">${e.category}</td>
          <td style="padding:4pt 7pt">${e.action}</td>
          <td style="padding:4pt 7pt">${e.description}</td>
        </tr>`).join('')}
      </table>
    </div>` : '';


  const pSections = validPs.map(p=>`
    <div style="page-break-before:always">
      <h1 style="font-size:16pt;color:#1a3a2e;border-bottom:2pt solid #1a3a2e;padding-bottom:6pt;margin-bottom:4pt">${p.label}</h1>
      <p style="font-size:9pt;color:#6b6b6b;margin:0 0 12pt">${p.dataType}</p>
      ${mdToHtml(results[p.id])}
    </div>`).join('');

  const synthSection = synthesis ? `
    <div style="page-break-before:always">
      <h1 style="font-size:16pt;color:#1a3a2e;border-bottom:2pt solid #1a3a2e;padding-bottom:6pt">Cross-Participant Synthesis</h1>
      ${mdToHtml(synthesis)}
    </div>` : '';

  const memosByType = Object.fromEntries(MEMO_TYPES.map(t=>[t.id, memos.filter(m=>m.type===t.id)]));
  const memoSection = memos.length>0 ? `
    <div style="page-break-before:always">
      <h1 style="font-size:16pt;color:#1a3a2e;border-bottom:2pt solid #1a3a2e;padding-bottom:6pt">Analytical Memos</h1>
      <p style="font-size:9pt;color:#6b6b6b;margin:0 0 16pt">${memos.length} memo${memos.length!==1?'s':''} across ${MEMO_TYPES.filter(t=>memosByType[t.id].length>0).length} type${MEMO_TYPES.filter(t=>memosByType[t.id].length>0).length!==1?'s':''}.</p>
      ${MEMO_TYPES.filter(t=>memosByType[t.id].length>0).map(t=>`
        <h2 style="font-size:13pt;color:${t.color};margin:16pt 0 8pt;border-bottom:1pt solid ${t.color}44;padding-bottom:4pt">${t.name} Memos</h2>
        ${memosByType[t.id].map(m=>`
          <div style="border-left:3pt solid ${t.color};padding:8pt 0 8pt 12pt;margin-bottom:12pt">
            <p style="font-size:12pt;font-weight:bold;margin:0 0 3pt;color:#1c1c1c">${m.title}</p>
            <p style="font-size:9pt;color:#6b6b6b;margin:0 0 6pt">${t.name} · ${m.attachment?.label||'Session'} · ${new Date(m.createdAt).toLocaleDateString('en-GB')}</p>
            <p style="margin:0;line-height:1.5">${m.content.replace(/\n/g,'<br/>')}</p>
          </div>`).join('')}`).join('')}
    </div>` : '';

  return `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word">
<head><meta charset="utf-8"><meta name=ProgId content=Word.Document>
<style>body{font-family:Calibri,sans-serif;font-size:11pt;margin:2.5cm 3cm;color:#1c1c1c;line-height:1.5}h1{font-size:16pt}h2{font-size:13pt}h3{font-size:11pt}p{margin:0 0 6pt}</style>
</head><body>
<div style="text-align:center;margin:80pt 0">
  <p style="font-size:22pt;font-weight:bold;color:#1a3a2e;margin-bottom:10pt">${title}</p>
  <p style="font-size:10pt;color:#6b6b6b;margin:3pt 0">Codebook: ${activeCB?.name||'Custom'}</p>
  <p style="font-size:10pt;color:#6b6b6b;margin:3pt 0">Methodologies: ${methods}</p>
  <p style="font-size:10pt;color:#6b6b6b;margin:3pt 0">Participants analysed: ${validPs.length}</p>
  ${memos.length>0?`<p style="font-size:10pt;color:#6b6b6b;margin:3pt 0">Memos: ${memos.length}</p>`:''}
  ${auditLog.length>0?`<p style="font-size:10pt;color:#6b6b6b;margin:3pt 0">Audit trail entries: ${auditLog.length}</p>`:''}
  <p style="font-size:10pt;color:#6b6b6b;margin:3pt 0">Generated: ${date}</p>
</div>
${pSections}${synthSection}${memoSection}${auditSection}
</body></html>`;
}

function generateCodebookHTML(cb, extra=[]) {
  const allCodes=[...cb.codes,...extra]; const tm=Object.fromEntries(cb.themes.map(t=>[t.id,t]));
  const codesHTML=allCodes.map(c=>{const t=tm[c.theme]||{name:'',color:'#888',bg:'#f0f0f0'};return`<div class="cc" style="border-color:${t.color}44"><div class="ch" style="background:${t.bg}"><div class="cn" style="background:${t.color}">${c.id}</div><div><div class="cname" style="color:${t.color}">${c.name}</div><div class="tname">${t.name}</div></div></div><div class="cb"><div class="fl"><span class="lbl">Definition</span>${c.def||c.definition||''}</div>${c.example?`<div class="fl fex"><span class="lbl">Example quote</span>"${c.example}"</div>`:''} ${c.theory?`<div class="fl fth"><span class="lbl">Theory</span>${c.theory}</div>`:''} ${(c.include||c.exclude)?`<div class="ie">${c.include?`<div class="inc"><div class="ie-lbl inc-lbl">✓ Include if</div>${c.include}</div>`:''} ${c.exclude?`<div class="exc"><div class="ie-lbl exc-lbl">✗ Exclude if</div>${c.exclude}</div>`:''}</div>`:''}</div></div>`;}).join('');
  return `<!DOCTYPE html><html><head><meta charset="UTF-8"><title>${cb.name}</title><style>*{box-sizing:border-box;margin:0;padding:0}body{font-family:-apple-system,sans-serif;background:#f0ede8;color:#1c1c1c;padding:20px;max-width:960px;margin:0 auto}.hdr{background:linear-gradient(135deg,#1A3A5C,#2563A8);color:#fff;border-radius:14px;padding:24px 28px;margin-bottom:16px}.hdr h1{font-size:20px;margin-bottom:4px}.cc{background:#fff;border-radius:10px;margin-bottom:9px;overflow:hidden;border:1px solid}.ch{display:flex;align-items:center;gap:10px;padding:10px 14px}.cn{width:26px;height:26px;border-radius:50%;color:#fff;font-size:11px;font-weight:700;display:flex;align-items:center;justify-content:center;flex-shrink:0}.cname{font-size:14px;font-weight:600}.tname{font-size:11px;opacity:.7}.cb{border-top:1px solid #e8e4de}.fl{padding:9px 13px;font-size:13px;line-height:1.6;border-bottom:1px solid #f0ede8}.fex{font-style:italic;color:#4A5568;background:#fafafa}.fth{color:#6b6b6b;font-style:italic}.lbl{display:block;font-size:10px;font-weight:600;color:#9b9b9b;text-transform:uppercase;letter-spacing:.06em;margin-bottom:3px}.ie{display:grid;grid-template-columns:1fr 1fr}.inc{background:#f0fbf4;padding:9px 12px;border-right:1px solid #e0f0e8;font-size:12px;line-height:1.5}.exc{background:#fff5f5;padding:9px 12px;font-size:12px;line-height:1.5}.ie-lbl{font-size:10px;font-weight:700;text-transform:uppercase;margin-bottom:3px}.inc-lbl{color:#1A6B35}.exc-lbl{color:#8B1A1A}</style></head><body><div class="hdr"><h1>${cb.name}</h1><p style="opacity:.8;font-size:13px">${cb.description||''}</p><p style="opacity:.7;font-size:12px;margin-top:8px">${cb.themes.length} themes · ${allCodes.length} codes</p></div>${codesHTML}</body></html>`;
}

// ─── DATA TYPE GUESSER ───────────────────────────────────────────────────────
function guessDataType(filename) {
  const n = filename.toLowerCase();
  if (n.match(/interview|transcript|conversation/)) return 'Interview transcript';
  if (n.match(/focus.?group|fg_|_fg/)) return 'Focus group transcript';
  if (n.match(/diary|journal|log|personal/)) return 'Diary entry';
  if (n.match(/note|field|obs|observation/)) return 'Field notes / observations';
  return 'Document / text source';
}

// ─── ANALYTICS & TRANSCRIPT HELPERS ─────────────────────────────────────────
function buildHighlightedSpans(text, segments, codebook) {
  if (!text || !segments?.length) return [{ type:'plain', text:text||'' }];
  const codes = codebook?.codes||[]; const themes = codebook?.themes||[];
  const themeMap = Object.fromEntries(themes.map(t=>[t.id,t]));
  const codeMap  = Object.fromEntries(codes.map(c=>[String(c.id),c]));
  const intervals = [];
  segments.forEach(seg => {
    if (!seg.segment) return;
    const pos = text.indexOf(seg.segment); if (pos===-1) return;
    const code=codeMap[String(seg.codeId)]; const theme=themeMap[code?.theme];
    intervals.push({ start:pos, end:pos+seg.segment.length, seg, code, theme });
  });
  intervals.sort((a,b)=>a.start-b.start);
  const non=[]; let last=0;
  for (const iv of intervals) { if(iv.start>=last){non.push(iv);last=iv.end;} }
  const spans=[]; let pos=0;
  for (const iv of non) {
    if(iv.start>pos) spans.push({type:'plain',text:text.slice(pos,iv.start)});
    spans.push({type:'coded',text:text.slice(iv.start,iv.end),...iv});
    pos=iv.end;
  }
  if(pos<text.length) spans.push({type:'plain',text:text.slice(pos)});
  return spans;
}

function getCodeFreqData(structuredCoding) {
  const counts={};
  Object.values(structuredCoding).flat().forEach(s=>{ const k=s.codeName||String(s.codeId); counts[k]=(counts[k]||0)+1; });
  return Object.entries(counts).sort((a,b)=>b[1]-a[1]).slice(0,15).map(([name,total])=>({name:name.length>22?name.slice(0,20)+'…':name,total}));
}

function getParticipantMatrix(structuredCoding, participants) {
  const allCodes=[...new Set(Object.values(structuredCoding).flat().map(s=>s.codeName))].slice(0,12);
  const matrix=participants.filter(p=>structuredCoding[p.id]).map(p=>{
    const row={label:p.label}; const segs=structuredCoding[p.id]||[];
    allCodes.forEach(c=>{ row[c]=segs.filter(s=>s.codeName===c).length; });
    return row;
  });
  return {matrix,codes:allCodes};
}

function getSaturationCurve(structuredCoding, participants) {
  const ordered=participants.filter(p=>structuredCoding[p.id]);
  const seen=new Set();
  return ordered.map(p=>{
    const segs=structuredCoding[p.id]||[]; const before=seen.size;
    segs.forEach(s=>seen.add(s.codeName));
    return {label:p.label,newCodes:seen.size-before,totalCodes:seen.size};
  });
}

function getCooccurrence(structuredCoding, participants, codebook) {
  const ctMap=Object.fromEntries((codebook?.codes||[]).map(c=>[String(c.id),c.theme]));
  const co={};
  participants.filter(p=>structuredCoding[p.id]).forEach(p=>{
    const themes=[...new Set((structuredCoding[p.id]||[]).map(s=>ctMap[String(s.codeId)]).filter(Boolean))];
    for(let i=0;i<themes.length;i++) for(let j=i;j<themes.length;j++){
      const key=[themes[i],themes[j]].sort().join('::'); co[key]=(co[key]||0)+1;
    }
  });
  return co;
}

// ─── SUBCOMPONENTS ────────────────────────────────────────────────────────────
function MD({ text }) {
  let k=0;
  return <>{(text||'').split('\n').map(line=>{
    if(line.startsWith('### ')) return <h4 key={k++} style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.1rem',fontWeight:600,color:'#1a3a2e',margin:'1.2rem 0 0.3rem'}}>{line.slice(4)}</h4>;
    if(line.startsWith('## ')) return <h3 key={k++} style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.3rem',fontWeight:600,color:'#1a3a2e',margin:'1.6rem 0 0.4rem',borderBottom:'1px solid #e0dbd3',paddingBottom:'0.25rem'}}>{line.slice(3)}</h3>;
    if(line.match(/^[-•]\s/)) return <div key={k++} style={{display:'flex',gap:'0.5rem',marginBottom:'0.2rem',paddingLeft:'0.25rem'}}><span style={{color:'#b8892a',flexShrink:0}}>–</span><span style={{lineHeight:1.65}}>{line.slice(2)}</span></div>;
    if(line.startsWith('**')&&line.endsWith('**')) return <p key={k++} style={{fontWeight:500,margin:'0.15rem 0'}}>{line.slice(2,-2)}</p>;
    if(!line.trim()) return <div key={k++} style={{height:'0.4rem'}}/>;
    return <p key={k++} style={{margin:'0.1rem 0',lineHeight:1.7}}>{line}</p>;
  })}</>;
}

function AddCodeForm({ codebook, onAdd, onCancel }) {
  const [form,setForm]=useState({name:'',theme:codebook?.themes?.[0]?.id||'',def:'',example:'',include:'',exclude:'',theory:''});
  const set=(k,v)=>setForm(p=>({...p,[k]:v}));
  const ok=form.name.trim()&&form.def.trim();
  const inp={width:'100%',padding:'0.5rem 0.65rem',border:'1px solid #e0dbd3',borderRadius:7,fontSize:'0.83rem',fontFamily:"'DM Sans',sans-serif",outline:'none',boxSizing:'border-box',background:'#fdfcfb',resize:'vertical'};
  const lbl={display:'block',fontSize:'0.7rem',fontWeight:600,color:'#9b9b9b',textTransform:'uppercase',letterSpacing:'0.07em',marginBottom:'0.25rem'};
  return (
    <div>
      <h3 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.1rem',fontWeight:600,color:'#1a3a2e',margin:'0 0 0.85rem'}}>Add New Code</h3>
      <div style={{display:'grid',gridTemplateColumns:'2fr 1fr',gap:'0.6rem',marginBottom:'0.6rem'}}>
        <div><label style={lbl}>Code name *</label><input value={form.name} onChange={e=>set('name',e.target.value)} placeholder="e.g. Mindfulness practice" style={inp}/></div>
        <div><label style={lbl}>Theme</label><select value={form.theme} onChange={e=>set('theme',e.target.value)} style={inp}>{codebook?.themes?.map(t=><option key={t.id} value={t.id}>{t.name}</option>)}</select></div>
      </div>
      <div style={{marginBottom:'0.6rem'}}><label style={lbl}>Definition *</label><textarea value={form.def} onChange={e=>set('def',e.target.value)} placeholder="Participant describes…" rows={3} style={inp}/></div>
      <div style={{marginBottom:'0.6rem'}}><label style={lbl}>Example quote</label><textarea value={form.example} onChange={e=>set('example',e.target.value)} placeholder={'"Quote from participant…"'} rows={2} style={inp}/></div>
      <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'0.6rem',marginBottom:'0.6rem'}}>
        <div><label style={{...lbl,color:'#1A6B35'}}>✓ Include if</label><textarea value={form.include} onChange={e=>set('include',e.target.value)} rows={2} style={inp}/></div>
        <div><label style={{...lbl,color:'#8B1A1A'}}>✗ Exclude if</label><textarea value={form.exclude} onChange={e=>set('exclude',e.target.value)} rows={2} style={inp}/></div>
      </div>
      <div style={{marginBottom:'0.85rem'}}><label style={lbl}>Theoretical grounding</label><input value={form.theory} onChange={e=>set('theory',e.target.value)} placeholder="e.g. Author, Year" style={inp}/></div>
      <div style={{display:'flex',gap:'0.5rem'}}>
        <button onClick={()=>ok&&onAdd({...form,id:`u_${Date.now()}`,isUserAdded:true})} disabled={!ok} style={{background:'#1a3a2e',color:'#fff',border:'none',borderRadius:7,padding:'0.55rem 1.1rem',fontSize:'0.83rem',cursor:ok?'pointer':'not-allowed',opacity:ok?1:0.45,fontFamily:"'DM Sans',sans-serif"}}>Add Code</button>
        <button onClick={onCancel} style={{background:'transparent',color:'#6b6b6b',border:'1px solid #e0dbd3',borderRadius:7,padding:'0.55rem 0.85rem',fontSize:'0.83rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Cancel</button>
      </div>
    </div>
  );
}

function CodebookModal({ codebook, extra, resolvedCodes, onAddCode, onEditCode, onDeleteCode, onClose, onDownload, customText, onAIParse, isParsing, parseError }) {
  const [search,setSearch]=useState('');
  const [activeTheme,setActiveTheme]=useState('all');
  const [expanded,setExpanded]=useState({});
  const [showAddForm,setShowAddForm]=useState(false);
  const [editingId,setEditingId]=useState(null);
  const [editForm,setEditForm]=useState({});
  const [confirmDelete,setConfirmDelete]=useState(null);
  const themes=codebook?.themes||[];
  const allCodes=[...(resolvedCodes||[]),...(extra||[])];
  const filtered=allCodes.filter(c=>{
    const okT=activeTheme==='all'||c.theme===activeTheme;
    const q=search.toLowerCase();
    const okS=!q||(c.name||'').toLowerCase().includes(q)||(c.def||c.definition||'').toLowerCase().includes(q);
    return okT&&okS;
  });
  const startEdit=code=>{setEditingId(String(code.id));setEditForm({name:code.name||'',def:code.def||code.definition||'',example:code.example||'',include:code.include||'',exclude:code.exclude||'',theory:code.theory||''});setExpanded(p=>({...p,[code.id]:true}));};
  const isCustom=codebook?.id==='custom';
  const hasStructure=allCodes.length>0;
  const inp={width:'100%',padding:'0.45rem 0.6rem',border:'1px solid #e0dbd3',borderRadius:6,fontSize:'0.82rem',fontFamily:"'DM Sans',sans-serif",outline:'none',boxSizing:'border-box',background:'#fdfcfb',resize:'vertical'};
  const lbl={display:'block',fontSize:'0.68rem',fontWeight:600,color:'#9b9b9b',textTransform:'uppercase',letterSpacing:'0.07em',marginBottom:'0.2rem'};
  return (
    <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.55)',zIndex:1000,overflowY:'auto'}}>
      <div style={{maxWidth:900,margin:'1.5rem auto',padding:'0 1rem 2rem'}}>
        <div style={{background:'linear-gradient(135deg,#1A3A5C,#2563A8)',borderRadius:'14px 14px 0 0',padding:'1.5rem 1.75rem',color:'#fff'}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:'1rem'}}>
            <div style={{flex:1}}><h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.6rem',fontWeight:600,margin:0}}>{codebook?.name}</h2><p style={{opacity:0.8,fontSize:'0.83rem',margin:'0.3rem 0 0'}}>{codebook?.description}</p></div>
            <button onClick={onClose} style={{background:'rgba(255,255,255,0.15)',border:'1px solid rgba(255,255,255,0.3)',color:'#fff',borderRadius:8,padding:'0.4rem 0.85rem',cursor:'pointer',fontSize:'0.82rem',fontFamily:"'DM Sans',sans-serif",whiteSpace:'nowrap',flexShrink:0}}>✕ Close</button>
          </div>
          <div style={{display:'flex',gap:'0.5rem',marginTop:'1rem',flexWrap:'wrap'}}>
            <span style={{background:'rgba(255,255,255,0.15)',border:'1px solid rgba(255,255,255,0.25)',borderRadius:20,padding:'3px 12px',fontSize:'0.75rem'}}>{themes.length} themes</span>
            <span style={{background:'rgba(255,255,255,0.15)',border:'1px solid rgba(255,255,255,0.25)',borderRadius:20,padding:'3px 12px',fontSize:'0.75rem'}}>{allCodes.length} codes</span>
            {extra?.length>0&&<span style={{background:'rgba(184,137,42,0.35)',border:'1px solid rgba(184,137,42,0.5)',borderRadius:20,padding:'3px 12px',fontSize:'0.75rem'}}>+{extra.length} user-added</span>}
          </div>
        </div>
        <div style={{background:'#fff',padding:'1rem 1.25rem',borderLeft:'1px solid #e0dbd3',borderRight:'1px solid #e0dbd3'}}>
          <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Search codes, definitions…" style={{width:'100%',padding:'0.6rem 0.8rem',border:'1px solid #e0dbd3',borderRadius:8,fontSize:'0.85rem',fontFamily:"'DM Sans',sans-serif",outline:'none',marginBottom:'0.75rem',boxSizing:'border-box'}}/>
          <div style={{display:'flex',flexWrap:'wrap',gap:'0.4rem'}}>
            {[{id:'all',name:`All (${allCodes.length})`,color:'#1A3A5C'},...themes.map(t=>({...t,lc:allCodes.filter(c=>c.theme===t.id).length}))].map((t,i)=>{const on=activeTheme===t.id;return(<button key={t.id} onClick={()=>setActiveTheme(t.id)} style={{display:'inline-flex',alignItems:'center',gap:4,padding:'4px 11px',borderRadius:20,border:`1px solid ${on?t.color:'#d4cfc7'}`,background:on?t.color:'#fff',color:on?'#fff':'#4A5568',fontSize:'0.75rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>{i>0&&<span style={{width:7,height:7,borderRadius:'50%',background:on?'#fff':t.color,display:'inline-block'}}/>}{i===0?t.name:`${t.name} (${t.lc})`}</button>);})}
          </div>
        </div>
        <div style={{background:'#f0ede8',padding:'0.65rem 1.25rem',borderLeft:'1px solid #e0dbd3',borderRight:'1px solid #e0dbd3',display:'flex',gap:'0.5rem',flexWrap:'wrap',alignItems:'center'}}>
          <button onClick={()=>setShowAddForm(s=>!s)} style={{background:'#1a3a2e',color:'#fff',border:'none',borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>{showAddForm?'— Cancel':'+ Add code'}</button>
          <button onClick={onDownload} style={{background:'transparent',color:'#1a3a2e',border:'1px solid #1a3a2e',borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Download HTML</button>
          {isCustom&&!hasStructure&&<button onClick={onAIParse} disabled={isParsing} style={{background:'#b8892a',color:'#fff',border:'none',borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:isParsing?'not-allowed':'pointer',opacity:isParsing?0.6:1,fontFamily:"'DM Sans',sans-serif"}}>{isParsing?'⟳ Parsing…':'✦ AI Parse & Structure'}</button>}
          <span style={{marginLeft:'auto',fontSize:'0.73rem',color:'#9b9b9b'}}>{filtered.length} of {allCodes.length} shown</span>
        </div>
        {showAddForm&&<div style={{background:'#fdf8f0',borderLeft:'1px solid #e0dbd3',borderRight:'1px solid #e0dbd3',borderBottom:'1px solid #e0c97a',padding:'1.25rem 1.5rem'}}><AddCodeForm codebook={codebook} onAdd={code=>{onAddCode(code);setShowAddForm(false);}} onCancel={()=>setShowAddForm(false)}/></div>}
        {confirmDelete&&<div style={{background:'#fdf0f0',border:'1px solid #f0c0c0',borderLeft:'1px solid #e0dbd3',borderRight:'1px solid #e0dbd3',padding:'0.85rem 1.25rem',display:'flex',alignItems:'center',gap:'1rem',flexWrap:'wrap'}}><span style={{fontSize:'0.85rem',color:'#8b1a1a',flex:1}}>Delete <strong>{confirmDelete.name}</strong>?</span><button onClick={()=>{onDeleteCode(confirmDelete.id);setConfirmDelete(null);}} style={{background:'#8b1a1a',color:'#fff',border:'none',borderRadius:7,padding:'0.4rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Delete</button><button onClick={()=>setConfirmDelete(null)} style={{background:'transparent',color:'#6b6b6b',border:'1px solid #e0dbd3',borderRadius:7,padding:'0.4rem 0.7rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Cancel</button></div>}
        {isCustom&&!hasStructure&&customText&&<div style={{background:'#fff',borderLeft:'1px solid #e0dbd3',borderRight:'1px solid #e0dbd3',padding:'1rem 1.5rem'}}><p style={{fontSize:'0.82rem',color:'#6b6b6b',margin:'0 0 0.6rem'}}>{customText.length.toLocaleString()} chars loaded. Click <strong>AI Parse &amp; Structure</strong> to generate visual cards.</p>{parseError&&<div style={{background:'#fdf0f0',border:'1px solid #f0c0c0',borderRadius:8,padding:'0.65rem 0.9rem',color:'#8b1a1a',fontSize:'0.82rem',marginBottom:'0.6rem'}}><strong>Parse failed:</strong> {parseError}<div style={{marginTop:'0.3rem',color:'#b45309'}}>💡 Try again — results vary slightly each run.</div></div>}<div style={{background:'#fafafa',border:'1px solid #e0dbd3',borderRadius:8,padding:'0.75rem',fontSize:'0.78rem',maxHeight:130,overflowY:'auto',fontFamily:'monospace',lineHeight:1.6,whiteSpace:'pre-wrap',color:'#4A5568'}}>{customText.slice(0,600)}…</div></div>}
        <div style={{background:'#f0ede8',padding:'1rem',borderRadius:'0 0 14px 14px',border:'1px solid #e0dbd3',borderTop:'none',minHeight:200}}>
          {filtered.length===0&&<p style={{textAlign:'center',color:'#9b9b9b',padding:'2.5rem 0'}}>{allCodes.length===0?'No codes yet.':'No codes match your search.'}</p>}
          {filtered.map(code=>{
            const theme=themes.find(t=>t.id===code.theme);const open=expanded[code.id];const isEditing=editingId===String(code.id);
            return(
              <div key={code.id} style={{background:'#fff',borderRadius:10,marginBottom:8,overflow:'hidden',border:`1px solid ${theme?.color?theme.color+'44':'#e0dbd3'}`}}>
                <div style={{display:'flex',alignItems:'center',gap:'0.75rem',padding:'0.75rem 1rem',background:theme?.bg||'#fdfcfb',userSelect:'none'}}>
                  <div onClick={()=>setExpanded(p=>({...p,[code.id]:!p[code.id]}))} style={{display:'flex',alignItems:'center',gap:'0.75rem',flex:1,cursor:'pointer'}}>
                    <div style={{width:26,height:26,borderRadius:'50%',background:theme?.color||'#888',color:'#fff',fontSize:'0.72rem',fontWeight:700,display:'flex',alignItems:'center',justifyContent:'center',flexShrink:0}}>{code.id}</div>
                    <div><div style={{fontWeight:600,fontSize:'0.9rem',color:theme?.color||'#1c1c1c'}}>{code.name}</div><div style={{fontSize:'0.72rem',color:theme?.color||'#9b9b9b',opacity:0.8}}>{theme?.name||''}{code.isUserAdded?' · user-added':''}</div></div>
                  </div>
                  <div style={{display:'flex',gap:'0.3rem',flexShrink:0}}>
                    <button onClick={()=>isEditing?setEditingId(null):startEdit(code)} style={{background:isEditing?'#f0f5f2':'transparent',border:`1px solid ${isEditing?'#1a3a2e':'#d4cfc7'}`,borderRadius:6,padding:'3px 9px',fontSize:'0.72rem',color:isEditing?'#1a3a2e':'#6b6b6b',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>{isEditing?'✕ Cancel':'✏ Edit'}</button>
                    <button onClick={()=>setConfirmDelete({id:code.id,name:code.name})} style={{background:'transparent',border:'1px solid #f0c0c0',borderRadius:6,padding:'3px 8px',fontSize:'0.72rem',color:'#8b1a1a',cursor:'pointer'}}>🗑</button>
                    <span onClick={()=>setExpanded(p=>({...p,[code.id]:!p[code.id]}))} style={{fontSize:'0.65rem',color:'#9b9b9b',cursor:'pointer',padding:'3px 4px'}}>{open?'▼':'▶'}</span>
                  </div>
                </div>
                {open&&isEditing&&(
                  <div style={{borderTop:'1px solid #e8e4de',padding:'1rem',background:'#fdf8f0'}}>
                    <div style={{display:'grid',gridTemplateColumns:'2fr 1fr',gap:'0.6rem',marginBottom:'0.6rem'}}>
                      <div><label style={lbl}>Name</label><input value={editForm.name} onChange={e=>setEditForm(p=>({...p,name:e.target.value}))} style={{...inp,resize:'none'}}/></div>
                      <div><label style={lbl}>Theme</label><select value={editForm.theme||code.theme} onChange={e=>setEditForm(p=>({...p,theme:e.target.value}))} style={{...inp,resize:'none'}}>{themes.map(t=><option key={t.id} value={t.id}>{t.name}</option>)}</select></div>
                    </div>
                    <div style={{marginBottom:'0.6rem'}}><label style={lbl}>Definition</label><textarea value={editForm.def} onChange={e=>setEditForm(p=>({...p,def:e.target.value}))} rows={3} style={inp}/></div>
                    <div style={{marginBottom:'0.6rem'}}><label style={lbl}>Example quote</label><textarea value={editForm.example} onChange={e=>setEditForm(p=>({...p,example:e.target.value}))} rows={2} style={inp}/></div>
                    <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'0.6rem',marginBottom:'0.6rem'}}>
                      <div><label style={{...lbl,color:'#1A6B35'}}>✓ Include if</label><textarea value={editForm.include} onChange={e=>setEditForm(p=>({...p,include:e.target.value}))} rows={2} style={inp}/></div>
                      <div><label style={{...lbl,color:'#8B1A1A'}}>✗ Exclude if</label><textarea value={editForm.exclude} onChange={e=>setEditForm(p=>({...p,exclude:e.target.value}))} rows={2} style={inp}/></div>
                    </div>
                    <div style={{marginBottom:'0.85rem'}}><label style={lbl}>Theoretical grounding</label><input value={editForm.theory} onChange={e=>setEditForm(p=>({...p,theory:e.target.value}))} style={{...inp,resize:'none'}}/></div>
                    <button onClick={()=>{onEditCode(code.id,editForm);setEditingId(null);}} style={{background:'#1a3a2e',color:'#fff',border:'none',borderRadius:7,padding:'0.5rem 1rem',fontSize:'0.82rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Save changes</button>
                  </div>
                )}
                {open&&!isEditing&&(
                  <div style={{borderTop:'1px solid #e8e4de'}}>
                    <div style={{padding:'0.7rem 1rem 0.55rem',borderBottom:'1px solid #f0ede8'}}><div style={lbl}>Definition</div><div style={{fontSize:'0.85rem',lineHeight:1.65}}>{code.def||code.definition}</div></div>
                    {code.example&&<div style={{padding:'0.6rem 1rem',fontStyle:'italic',color:'#4A5568',background:'#fafafa',borderBottom:'1px solid #f0ede8',fontSize:'0.83rem',lineHeight:1.6}}><div style={{...lbl,fontStyle:'normal'}}>Example quote</div>"{code.example}"</div>}
                    {(code.include||code.exclude)&&<div style={{display:'grid',gridTemplateColumns:'1fr 1fr'}}>{code.include&&<div style={{padding:'0.6rem 0.85rem',background:'#f0fbf4',borderRight:'1px solid #e0f0e8'}}><div style={{...lbl,color:'#1A6B35'}}>✓ Include if</div><div style={{fontSize:'0.78rem',lineHeight:1.5}}>{code.include}</div></div>}{code.exclude&&<div style={{padding:'0.6rem 0.85rem',background:'#fff5f5'}}><div style={{...lbl,color:'#8B1A1A'}}>✗ Exclude if</div><div style={{fontSize:'0.78rem',lineHeight:1.5}}>{code.exclude}</div></div>}</div>}
                    {code.theory&&<div style={{padding:'0.45rem 1rem',fontSize:'0.72rem',fontStyle:'italic',color:'#9b9b9b',borderTop:'1px solid #f0ede8'}}>{code.theory}</div>}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ─── MEMO PANEL ───────────────────────────────────────────────────────────────
function MemoPanel({ memos, participants, activeCB, onAdd, onEdit, onDelete, pendingMemo, onClearPending }) {
  const [showForm, setShowForm] = useState(!!pendingMemo);
  const [editingMemo, setEditingMemo] = useState(null);
  const [filterType, setFilterType] = useState('all');
  const [filterAttach, setFilterAttach] = useState('all');

  // Open form whenever a pending memo arrives
  useEffect(() => { if (pendingMemo) { setShowForm(true); setEditingMemo(null); } }, [pendingMemo]);

  const filtered = memos.filter(m => {
    const okType = filterType === 'all' || m.type === filterType;
    const okAttach = filterAttach === 'all' || m.attachment?.type === filterAttach;
    return okType && okAttach;
  });

  const typeStats = Object.fromEntries(MEMO_TYPES.map(t => [t.id, memos.filter(m => m.type === t.id).length]));
  const C = { primary:'#1a3a2e', muted:'#6b6b6b', border:'#e0dbd3', surface:'#fff', bg:'#f0ede8' };

  const MemoForm = ({ initial, onSave, onCancel }) => {
    const defaultInitial = pendingMemo
      ? { title:'', content:'', type: pendingMemo.type || 'reflexivity', attachment: pendingMemo.attachment || { type:'session', id:'session', label:'Overall Session / Project' } }
      : { title:'', content:'', type:'analytical', attachment:{ type:'session', label:'Overall Session', id:'session' } };
    const [form, setForm] = useState(initial || defaultInitial);
    const set = (k,v) => setForm(p => ({...p,[k]:v}));
    const ok = form.title.trim() && form.content.trim();
    const inp = { width:'100%', padding:'0.5rem 0.65rem', border:'1px solid #e0dbd3', borderRadius:7, fontSize:'0.85rem', fontFamily:"'DM Sans',sans-serif", outline:'none', boxSizing:'border-box', background:'#fdfcfb', resize:'vertical' };
    const lbl = { display:'block', fontSize:'0.72rem', fontWeight:600, color:'#6b6b6b', textTransform:'uppercase', letterSpacing:'0.07em', marginBottom:'0.3rem' };

    // Build attachment options
    const attachOptions = [
      { type:'session', id:'session', label:'Overall Session / Project' },
      ...participants.map(p => ({ type:'participant', id:p.id, label:`Participant: ${p.label}` })),
      ...(activeCB?.codes||[]).map(c => ({ type:'code', id:String(c.id), label:`Code: [${c.id}] ${c.name}` })),
      ...(activeCB?.themes||[]).map(t => ({ type:'theme', id:t.id, label:`Theme: ${t.name}` })),
    ];

    return (
      <div style={{ background:'#fdf8f0', border:'1px solid #e0c97a', borderRadius:10, padding:'1.25rem 1.5rem', marginBottom:'1rem', animation:'fadeIn 0.2s ease' }}>
        <h3 style={{ fontFamily:"'Cormorant Garamond',serif", fontSize:'1.1rem', fontWeight:600, color:C.primary, margin:'0 0 1rem' }}>{initial ? 'Edit memo' : 'New memo'}</h3>
        <div style={{ marginBottom:'0.65rem' }}><label style={lbl}>Title *</label><input value={form.title} onChange={e=>set('title',e.target.value)} placeholder="Memo title…" style={inp}/></div>
        <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:'0.65rem', marginBottom:'0.65rem' }}>
          <div>
            <label style={lbl}>Type</label>
            <select value={form.type} onChange={e=>set('type',e.target.value)} style={inp}>
              {MEMO_TYPES.map(t => <option key={t.id} value={t.id}>{t.name} — {t.desc}</option>)}
            </select>
          </div>
          <div>
            <label style={lbl}>Attach to</label>
            <select value={`${form.attachment.type}::${form.attachment.id}`} onChange={e => {
              const [type, id] = e.target.value.split('::');
              const opt = attachOptions.find(o => o.type===type && o.id===id);
              set('attachment', { type, id, label: opt?.label || '' });
            }} style={inp}>
              {attachOptions.map(o => <option key={`${o.type}::${o.id}`} value={`${o.type}::${o.id}`}>{o.label}</option>)}
            </select>
          </div>
        </div>
        <div style={{ marginBottom:'0.85rem' }}><label style={lbl}>Content *</label><textarea value={form.content} onChange={e=>set('content',e.target.value)} placeholder="Write your analytical note here…" rows={5} style={inp}/></div>
        <div style={{ display:'flex', gap:'0.5rem' }}>
          <button onClick={() => ok && onSave(form)} disabled={!ok} style={{ background:C.primary, color:'#fff', border:'none', borderRadius:7, padding:'0.55rem 1.1rem', fontSize:'0.83rem', cursor:ok?'pointer':'not-allowed', opacity:ok?1:0.45, fontFamily:"'DM Sans',sans-serif" }}>Save memo</button>
          <button onClick={onCancel} style={{ background:'transparent', color:C.muted, border:`1px solid ${C.border}`, borderRadius:7, padding:'0.55rem 0.85rem', fontSize:'0.83rem', cursor:'pointer', fontFamily:"'DM Sans',sans-serif" }}>Cancel</button>
        </div>
      </div>
    );
  };

  return (
    <div style={{ animation:'fadeIn 0.3s ease' }}>
      {/* Header */}
      <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', marginBottom:'1.25rem', flexWrap:'wrap', gap:'0.75rem' }}>
        <div>
          <h2 style={{ fontFamily:"'Cormorant Garamond',serif", fontSize:'1.5rem', fontWeight:600, color:C.primary, margin:0 }}>Analytical Memos</h2>
          <p style={{ color:C.muted, fontSize:'0.83rem', margin:'0.2rem 0 0' }}>{memos.length} memo{memos.length!==1?'s':''} · {MEMO_TYPES.filter(t=>typeStats[t.id]>0).map(t=>`${typeStats[t.id]} ${t.name.toLowerCase()}`).join(' · ')||'none yet'}</p>
        </div>
        <button onClick={() => { setShowForm(true); setEditingMemo(null); }} style={{ background:C.primary, color:'#fff', border:'none', borderRadius:8, padding:'0.65rem 1.1rem', fontSize:'0.88rem', fontWeight:500, cursor:'pointer', fontFamily:"'DM Sans',sans-serif" }}>+ New memo</button>
      </div>

      {/* New memo form */}
      {showForm && !editingMemo && (
        <MemoForm
          onSave={form => { onAdd(form); setShowForm(false); if(onClearPending) onClearPending(); }}
          onCancel={() => { setShowForm(false); if(onClearPending) onClearPending(); }}
        />
      )}

      {/* Type stat chips */}
      <div style={{ display:'flex', gap:'0.5rem', flexWrap:'wrap', marginBottom:'1rem' }}>
        <button onClick={() => setFilterType('all')} style={{ padding:'4px 12px', borderRadius:20, border:`1px solid ${filterType==='all'?C.primary:C.border}`, background:filterType==='all'?C.primary:'#fff', color:filterType==='all'?'#fff':C.muted, fontSize:'0.78rem', cursor:'pointer', fontFamily:"'DM Sans',sans-serif" }}>All ({memos.length})</button>
        {MEMO_TYPES.map(t => (
          <button key={t.id} onClick={() => setFilterType(t.id)} style={{ padding:'4px 12px', borderRadius:20, border:`1px solid ${filterType===t.id?t.color:C.border}`, background:filterType===t.id?t.color:'#fff', color:filterType===t.id?'#fff':C.muted, fontSize:'0.78rem', cursor:'pointer', fontFamily:"'DM Sans',sans-serif", display:'flex', alignItems:'center', gap:4 }}>
            <span>{t.icon}</span> {t.name} ({typeStats[t.id]})
          </button>
        ))}
      </div>

      {/* Empty state */}
      {memos.length === 0 && (
        <div style={{ background:C.surface, borderRadius:12, padding:'3rem', textAlign:'center', color:C.muted, border:`1px solid ${C.border}` }}>
          <p style={{ fontSize:'1rem', margin:0 }}>No memos yet.</p>
          <p style={{ fontSize:'0.83rem', margin:'0.4rem 0 1.25rem' }}>Analytical memos help you track interpretations, methodological decisions, and reflexive notes as you code.</p>
          <button onClick={() => setShowForm(true)} style={{ background:C.primary, color:'#fff', border:'none', borderRadius:8, padding:'0.65rem 1.2rem', fontSize:'0.88rem', cursor:'pointer', fontFamily:"'DM Sans',sans-serif" }}>Write your first memo</button>
        </div>
      )}

      {/* Memo cards */}
      {filtered.map(memo => {
        const mtype = MEMO_TYPES.find(t => t.id === memo.type);
        const isEditing = editingMemo?.id === memo.id;
        return (
          <div key={memo.id} style={{ background:C.surface, borderRadius:12, border:`1px solid ${C.border}`, marginBottom:'0.85rem', overflow:'hidden', borderLeft:`4px solid ${mtype?.color||C.border}` }}>
            {isEditing ? (
              <div style={{ padding:'0 0 0 0' }}>
                <MemoForm
                  initial={memo}
                  onSave={form => { onEdit(memo.id, form); setEditingMemo(null); }}
                  onCancel={() => setEditingMemo(null)}
                />
              </div>
            ) : (
              <div style={{ padding:'1rem 1.25rem' }}>
                <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', gap:'0.75rem', marginBottom:'0.6rem' }}>
                  <div style={{ flex:1 }}>
                    <h3 style={{ fontFamily:"'Cormorant Garamond',serif", fontSize:'1.1rem', fontWeight:600, color:C.primary, margin:'0 0 0.25rem' }}>{memo.title}</h3>
                    <div style={{ display:'flex', gap:'0.4rem', flexWrap:'wrap' }}>
                      <span style={{ fontSize:'0.72rem', background:mtype?.bg, color:mtype?.color, padding:'2px 9px', borderRadius:12, fontWeight:500 }}>{mtype?.icon} {mtype?.name}</span>
                      <span style={{ fontSize:'0.72rem', background:'#f0ede8', color:C.muted, padding:'2px 9px', borderRadius:12 }}>📌 {memo.attachment?.label||'Session'}</span>
                      <span style={{ fontSize:'0.72rem', color:C.muted }}>{new Date(memo.createdAt).toLocaleDateString('en-GB',{day:'numeric',month:'short',year:'numeric'})}</span>
                    </div>
                  </div>
                  <div style={{ display:'flex', gap:'0.3rem', flexShrink:0 }}>
                    <button onClick={() => setEditingMemo(memo)} style={{ background:'transparent', border:`1px solid ${C.border}`, borderRadius:6, padding:'3px 9px', fontSize:'0.72rem', color:C.muted, cursor:'pointer', fontFamily:"'DM Sans',sans-serif" }}>✏ Edit</button>
                    <button onClick={() => onDelete(memo.id)} style={{ background:'transparent', border:'1px solid #f0c0c0', borderRadius:6, padding:'3px 8px', fontSize:'0.72rem', color:'#8b1a1a', cursor:'pointer' }}>🗑</button>
                  </div>
                </div>
                <p style={{ fontSize:'0.88rem', lineHeight:1.65, color:'#2c2c2c', margin:0, whiteSpace:'pre-wrap' }}>{memo.content}</p>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

// ─── SEGMENT UTILITIES ───────────────────────────────────────────────────────
// Map a string to a normalised form (lower case, punctuation ignored, whitespace collapsed) while remembering original positions.
// Quotation marks and apostrophes are dropped, other punctuation becomes a space, so only the words and their order must match.
function normWithMap(s) {
  let out = ''; const map = []; let lastSpace = false;
  for (let i = 0; i < s.length; i++) {
    let ch = s[i];
    if (/['"`\u2018\u2019\u201C\u201D]/.test(ch)) continue;
    if (!/[\p{L}\p{N}]/u.test(ch)) ch = ' ';
    if (ch === ' ') { if (lastSpace) continue; lastSpace = true; } else lastSpace = false;
    for (const c of ch.toLowerCase()) { out += c; map.push(i); }
  }
  return { out, map };
}

// Find a quote in the source text. verified = true only when the whole quote is present (exact or after normalising formatting).
function findQuote(fullText, quote) {
  const q = (quote || '').trim();
  if (!q || !fullText) return { start: -1, end: -1, verified: false, match: 'none' };
  const exact = fullText.indexOf(q);
  if (exact !== -1) return { start: exact, end: exact + q.length, verified: true, match: 'exact' };
  const T = normWithMap(fullText);
  const Q = normWithMap(q).out.trim();
  if (Q) {
    const i = T.out.indexOf(Q);
    if (i !== -1) return { start: T.map[i], end: T.map[i + Q.length - 1] + 1, verified: true, match: 'normalised' };
    if (Q.length > 60) {
      const head = Q.slice(0, 50);
      const j = T.out.indexOf(head);
      if (j !== -1) return { start: T.map[j], end: T.map[j + head.length - 1] + 1, verified: false, match: 'partial' };
    }
  }
  return { start: -1, end: -1, verified: false, match: 'none' };
}

function locateSegments(fullText, segments) {
  return segments.map(seg => {
    if (typeof seg.start === 'number' && seg.start >= 0 && seg.verified !== undefined) return seg;
    const r = findQuote(fullText, seg.text || '');
    return { ...seg, start: r.start, end: r.end, verified: r.verified, matchType: r.match };
  });
}

// Calibration summary used by the methods statement (same bins and formula as the Calibration chart).
function calibrationStats(participants, codingSegments) {
  const reviewed = participants.flatMap(p => (codingSegments[p.id] || []).filter(s => s.addedBy === 'ai' && typeof s.confidence === 'number' && (s.confirmed || s.rejected)));
  if (reviewed.length < 3) return null;
  const bins = [[0, 0.5], [0.5, 0.6], [0.6, 0.7], [0.7, 0.8], [0.8, 0.9], [0.9, 1.001]];
  let ece = 0;
  bins.forEach(([lo, hi]) => {
    const inBin = reviewed.filter(s => s.confidence >= lo && s.confidence < hi);
    if (!inBin.length) return;
    const agree = inBin.filter(s => s.confirmed).length / inBin.length;
    const avg = inBin.reduce((a, s) => a + s.confidence, 0) / inBin.length;
    ece += (inBin.length / reviewed.length) * Math.abs(agree - avg);
  });
  return { ece, n: reviewed.length, agreePct: Math.round(reviewed.filter(s => s.confirmed).length / reviewed.length * 100) };
}

// A segment counts in charts and reports if it was not rejected, its quote was verified (or a human confirmed it anyway).
function segmentUsable(s, confirmedOnly) {
  if (!s || s.rejected) return false;
  if (s.verified === false && !s.confirmed) return false;
  if (confirmedOnly && !s.confirmed) return false;
  return true;
}

// Cohen's kappa with agreement, standard error and 95% interval. Only pass segments a human has actually rated.
function kappaStats(aiCodes, humanCodes) {
  const n = aiCodes.length;
  if (!n || humanCodes.length !== n) return null;
  let agree = 0; const confusions = {};
  aiCodes.forEach((c, i) => {
    if (c === humanCodes[i]) agree++;
    else { const k = c + '>' + humanCodes[i]; confusions[k] = (confusions[k] || 0) + 1; }
  });
  const po = agree / n;
  const cats = [...new Set([...aiCodes, ...humanCodes])];
  const pe = cats.reduce((s, c) => s + (aiCodes.filter(x => x === c).length / n) * (humanCodes.filter(x => x === c).length / n), 0);
  const kappa = pe === 1 ? 1 : (po - pe) / (1 - pe);
  const se = pe === 1 ? 0 : Math.sqrt((po * (1 - po)) / (n * Math.pow(1 - pe, 2)));
  return { kappa, po, pe, n, agree, se, ciLow: Math.max(-1, kappa - 1.96 * se), ciHigh: Math.min(1, kappa + 1.96 * se), confusions };
}

function hashString(str) {
  let h = 5381;
  for (let i = 0; i < str.length; i++) h = ((h << 5) + h + str.charCodeAt(i)) | 0;
  return (h >>> 0).toString(16).padStart(8, '0');
}

// ─── DE-IDENTIFICATION ───────────────────────────────────────────────────────
function escapeRegExp(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
const ID_PATTERNS = {
  email: { re: /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, token: '[EMAIL]' },
  url:   { re: /\bhttps?:\/\/[^\s)]+|\bwww\.[^\s)]+/g, token: '[URL]' },
  phone: { re: /(?:\+\d[\d\s.()-]{7,}\d|\(\d{1,4}\)[\d\s.-]{6,}\d|\b0\d[\d\s.-]{7,}\d)/g, token: '[PHONE]' },
};
function deidentifyText(text, { names = [], email = true, phone = true, url = true } = {}) {
  let out = text || '';
  const counts = { names: 0, email: 0, phone: 0, url: 0 };
  const sweep = (pat, key, test) => { out = out.replace(pat.re, m => { if (test && !test(m)) return m; counts[key]++; return pat.token; }); };
  if (email) sweep(ID_PATTERNS.email, 'email');
  if (url) sweep(ID_PATTERNS.url, 'url');
  if (phone) sweep(ID_PATTERNS.phone, 'phone', m => m.replace(/\D/g, '').length >= 9);
  names.filter(r => r.find && r.find.trim() && r.replace && r.replace.trim())
    .sort((a, b) => b.find.trim().length - a.find.trim().length)
    .forEach(r => {
      const re = new RegExp('(?<![\\p{L}\\p{N}])' + escapeRegExp(r.find.trim()) + '(?![\\p{L}\\p{N}])', 'giu');
      out = out.replace(re, () => { counts.names++; return r.replace.trim(); });
    });
  return { text: out, counts };
}

function buildTextParts(text, segments) {
  const valid = segments
    .filter(s => s.start >= 0 && s.end > s.start && !s.rejected)
    .sort((a, b) => a.start - b.start);
  const noOverlap = [];
  let last = 0;
  for (const s of valid) { if (s.start >= last) { noOverlap.push(s); last = s.end; } }
  const parts = []; let cursor = 0;
  for (const s of noOverlap) {
    if (s.start > cursor) parts.push({ text: text.slice(cursor, s.start), seg: null });
    parts.push({ text: text.slice(s.start, s.end), seg: s });
    cursor = s.end;
  }
  if (cursor < text.length) parts.push({ text: text.slice(cursor), seg: null });
  return parts;
}

// ─── CODE PICKER ─────────────────────────────────────────────────────────────
function CodePicker({ x, y, codes, themes, onAdd, onClose }) {
  const [codeId, setCodeId] = useState(codes[0]?.id || '');
  const themeMap = Object.fromEntries(themes.map(t => [t.id, t]));
  const selected = codes.find(c => String(c.id) === String(codeId));
  const theme = selected ? themeMap[selected.theme] : null;
  return (
    <div style={{ position:'fixed', left: Math.min(x, window.innerWidth - 280), top: Math.max(y - 120, 10), zIndex:2000, background:'#fff', border:'1px solid #e0dbd3', borderRadius:10, padding:'0.85rem', boxShadow:'0 4px 20px rgba(0,0,0,0.15)', width:270, animation:'slideUp 0.15s ease' }}>
      <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginBottom:'0.6rem' }}>
        <span style={{ fontSize:'0.8rem', fontWeight:600, color:'#1a3a2e' }}>Assign code</span>
        <button onClick={onClose} style={{ background:'none', border:'none', cursor:'pointer', color:'#9b9b9b', fontSize:'1rem' }}>✕</button>
      </div>
      <select value={codeId} onChange={e => setCodeId(e.target.value)} style={{ width:'100%', padding:'0.45rem 0.6rem', border:'1px solid #e0dbd3', borderRadius:7, fontSize:'0.8rem', marginBottom:'0.5rem', fontFamily:"'DM Sans',sans-serif", outline:'none' }}>
        {themes.map(t => (
          <optgroup key={t.id} label={t.name}>
            {codes.filter(c => c.theme === t.id).map(c => <option key={c.id} value={c.id}>[{c.id}] {c.name}</option>)}
          </optgroup>
        ))}
      </select>
      {theme && <div style={{ fontSize:'0.72rem', background:theme.bg, color:theme.color, padding:'2px 8px', borderRadius:4, marginBottom:'0.5rem', display:'inline-block' }}>{theme.name}</div>}
      <button onClick={() => { if (selected) onAdd(selected); }} style={{ width:'100%', background:'#1a3a2e', color:'#fff', border:'none', borderRadius:7, padding:'0.5rem', fontSize:'0.82rem', cursor:'pointer', fontFamily:"'DM Sans',sans-serif" }}>Add segment</button>
    </div>
  );
}

// ─── TRANSCRIPT / CODING VIEW ────────────────────────────────────────────────
function CodingView({ participant, fullText, segments, themes, codes, onAdd, onUpdate, onRemove }) {
  const [selection, setSelection] = useState(null);
  const [activeSegId, setActiveSegId] = useState(null);
  const containerRef = useRef();
  const themeMap = Object.fromEntries(themes.map(t => [t.id, t]));
  const parts = buildTextParts(fullText, segments);
  const positioned = segments.filter(s => s.start >= 0);
  const unpositioned = segments.filter(s => s.start < 0 || s.start === undefined);

  const handleMouseUp = useCallback(() => {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || sel.toString().trim().length < 8) { setSelection(null); return; }
    const text = sel.toString().trim();
    const range = sel.getRangeAt(0);
    const rect = range.getBoundingClientRect();
    setSelection({ text, x: rect.left + rect.width / 2, y: rect.top });
  }, []);

  const addFromSelection = (codeInfo) => {
    const found = findQuote(fullText, selection.text);
    const seg = {
      id: `s_${Date.now()}`, text: selection.text,
      start: found.start, end: found.end, verified: found.verified, matchType: found.match,
      codes: [{ codeId: String(codeInfo.id), codeName: codeInfo.name, themeId: codeInfo.theme, themeName: themeMap[codeInfo.theme]?.name || '' }],
      addedBy: 'human', confirmed: true, rejected: false, memo: ''
    };
    onAdd(seg);
    setSelection(null);
    window.getSelection()?.removeAllRanges();
  };

  return (
    <div style={{ display:'grid', gridTemplateColumns:'1fr 300px', gap:'1rem', minHeight:400 }}>
      {/* Transcript panel */}
      <div ref={containerRef} onMouseUp={handleMouseUp} style={{ background:'#fdfcfb', border:'1px solid #e0dbd3', borderRadius:10, padding:'1.25rem', fontSize:'0.85rem', lineHeight:2, fontFamily:'Georgia, serif', cursor:'text', position:'relative', maxHeight:600, overflowY:'auto' }}>
        {parts.map((part, i) => {
          if (!part.seg) return <span key={i}>{part.text}</span>;
          const s = part.seg;
          const t = s.codes?.[0] ? themeMap[s.codes[0].themeId] : null;
          const isActive = activeSegId === s.id;
          return (
            <mark key={i} onClick={() => setActiveSegId(isActive ? null : s.id)} title={`${s.codes.map(c=>c.codeName).join(', ')} · ${confLabel(s.confidence??1)} confidence (${((s.confidence??1)*100).toFixed(0)}%)${s.confidenceReason?' · '+s.confidenceReason:''}`} style={{ background: t ? `${t.color}${Math.round((s.confidence??0.75)*0.45*255+40).toString(16).padStart(2,'0')}` : '#ffe08a55', borderBottom: `2px ${(s.confidence??1)>=CONF_HIGH?'solid':(s.confidence??1)>=CONF_MED?'dashed':'dotted'} ${t?.color||'#b8892a'}`, cursor:'pointer', borderRadius:2, position:'relative', outline: isActive?`2px solid ${t?.color||'#b8892a'}`:'none' }}>
              {part.text}
            </mark>
          );
        })}
        <div style={{ marginTop:'1rem', fontSize:'0.75rem', color:'#9b9b9b', borderTop:'1px solid #f0ede8', paddingTop:'0.5rem' }}>
          Select text to assign a code · Click a highlight to manage it
        </div>
      </div>

      {/* Segment panel */}
      <div style={{ display:'flex', flexDirection:'column', gap:'0.5rem', maxHeight:600, overflowY:'auto' }}>
        <div style={{ fontSize:'0.72rem', fontWeight:600, color:'#9b9b9b', textTransform:'uppercase', letterSpacing:'0.07em', marginBottom:'0.25rem' }}>
          {segments.filter(s => !s.rejected).length} segments · {segments.filter(s => s.confirmed).length} confirmed · {segments.filter(s => !s.rejected && s.verified !== false).length} quotes verified
        </div>
        {segments.filter(s => !s.rejected).map(s => {
          const t = s.codes?.[0] ? themeMap[s.codes[0].themeId] : null;
          const isActive = activeSegId === s.id;
          return (
            <div key={s.id} onClick={() => setActiveSegId(isActive ? null : s.id)} style={{ background: isActive ? (t?.bg || '#f0ede8') : '#fff', border:`1px solid ${isActive ? (t?.color || '#b8892a') : '#e0dbd3'}`, borderRadius:8, padding:'0.6rem 0.75rem', cursor:'pointer', fontSize:'0.78rem' }}>
              <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', gap:'0.3rem', marginBottom:'0.3rem' }}>
                <span style={{ background:t?.bg||'#f0ede8', color:t?.color||'#b8892a', padding:'1px 7px', borderRadius:4, fontSize:'0.7rem', fontWeight:500, flex:1 }}>{s.codes?.[0]?.codeName || 'Unassigned'}</span>
                <span style={{ fontSize:'0.65rem', color: s.addedBy==='human' ? '#0A6B52' : '#1A5C9E', flexShrink:0 }}>{s.addedBy==='human' ? '✍ Manual' : '✦ AI'}</span>
                {s.addedBy==='ai' && s.confidence!=null && (
                  <span title={s.confidenceReason||''} style={{ fontSize:'0.62rem', background:confBg(s.confidence), color:confColor(s.confidence), padding:'1px 6px', borderRadius:4, fontWeight:600, flexShrink:0 }}>
                    {confLabel(s.confidence)} {(s.confidence*100).toFixed(0)}%
                  </span>
                )}
                {s.verified === false && (
                  <span title="This quote could not be matched word for word in the transcript. Check the wording before confirming." style={{ fontSize:'0.62rem', background:'#fffbeb', color:'#92400e', padding:'1px 6px', borderRadius:4, fontWeight:600, flexShrink:0 }}>not verified</span>
                )}
              </div>
              <p style={{ margin:'0 0 0.3rem', color:'#4A5568', fontStyle:'italic', lineHeight:1.4 }}>"{isActive ? s.text : s.text?.slice(0,80)}{!isActive && s.text?.length>80?'…':''}"</p>
              {isActive && (
                <div style={{ display:'flex', gap:'0.3rem', marginTop:'0.4rem', flexWrap:'wrap' }}>
                  {!s.confirmed && <button onClick={e=>{e.stopPropagation();onUpdate(s.id,{confirmed:true});}} style={{ background:'#f0fdf4', border:'1px solid #15803d', borderRadius:5, padding:'2px 8px', fontSize:'0.7rem', color:'#15803d', cursor:'pointer' }}>✓ Confirm</button>}
                  {s.confirmed && <span style={{ fontSize:'0.7rem', color:'#15803d' }}>✓ Confirmed</span>}
                  <button onClick={e=>{e.stopPropagation();onRemove(s.id);}} style={{ background:'#fdf0f0', border:'1px solid #f0c0c0', borderRadius:5, padding:'2px 8px', fontSize:'0.7rem', color:'#8b1a1a', cursor:'pointer' }}>✕ Remove</button>
                </div>
              )}
            </div>
          );
        })}
        {segments.filter(s => !s.rejected && s.verified === false).length > 0 && (
          <div style={{ fontSize:'0.72rem', color:'#92400e', padding:'0.5rem 0.6rem', background:'#fffbeb', borderRadius:6, border:'1px solid #f5d98b', lineHeight:1.5 }}>
            ⚠ {segments.filter(s => !s.rejected && s.verified === false).length} AI quote{segments.filter(s => !s.rejected && s.verified === false).length!==1?'s do':' does'} not match the transcript word for word (marked "not verified"). They stay out of charts and reports until you check the wording and confirm them, or remove them.
          </div>
        )}
      </div>

      {/* Code picker on text selection */}
      {selection && <CodePicker x={selection.x} y={selection.y} codes={codes} themes={themes} onAdd={addFromSelection} onClose={() => setSelection(null)} />}
    </div>
  );
}

// ─── VISUALISATION PANEL ─────────────────────────────────────────────────────
function VisualisationPanel({ participants, codingSegments, activeCB, allParticipants }) {
  const [tab, setTab] = useState('frequency');
  const [confirmedOnly, setConfirmedOnly] = useState(false);
  const [reportTheme, setReportTheme] = useState('');
  const [reportCode, setReportCode] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  // Shared rule for every chart: not rejected, quote verified (or human-confirmed), and optionally confirmed only.
  const usable = s => segmentUsable(s, confirmedOnly);
  const rawCount = participants.reduce((n, p) => n + (codingSegments[p.id] || []).filter(s => !s.rejected).length, 0);
  const codes = activeCB?.codes || [];
  const themes = activeCB?.themes || [];
  const themeMap = Object.fromEntries(themes.map(t => [t.id, t]));
  const allSegs = participants.flatMap(p => (codingSegments[p.id] || []).filter(usable).map(s => ({ ...s, participantLabel: p.label, participantId: p.id })));

  const C = { primary:'#1a3a2e', muted:'#6b6b6b', border:'#e0dbd3', surface:'#fff' };
  const tabBtn = id => ({ padding:'0.5rem 0.9rem', border:'none', borderBottom: tab===id ? `2px solid ${C.primary}` : '2px solid transparent', background:'transparent', color: tab===id ? C.primary : C.muted, fontWeight: tab===id ? 500 : 400, fontSize:'0.82rem', cursor:'pointer', fontFamily:"'DM Sans',sans-serif", whiteSpace:'nowrap' });

  // ── 1. Code frequency
  const FrequencyChart = () => {
    const counts = {};
    allSegs.forEach(s => (s.codes||[]).forEach(c => { counts[c.codeName] = (counts[c.codeName]||0)+1; }));
    const data = Object.entries(counts).sort((a,b)=>b[1]-a[1]).slice(0,15).map(([name,count])=>({ name:name.length>22?name.slice(0,20)+'…':name, count, color: themeMap[codes.find(c=>c.name===name)?.theme]?.color||'#1a3a2e' }));
    if (!data.length) return <p style={{color:C.muted,textAlign:'center',padding:'2rem'}}>No coded segments yet. Extract segments from the Results tab first.</p>;
    return (
      <div>
        <p style={{fontSize:'0.78rem',color:C.muted,margin:'0 0 0.75rem'}}>Top {data.length} codes by frequency across all participants</p>
        <ResponsiveContainer width="100%" height={350}>
          <BarChart data={data} layout="vertical" margin={{left:100,right:30}}>
            <XAxis type="number" tick={{fontSize:11}}/>
            <YAxis type="category" dataKey="name" tick={{fontSize:11}} width={100}/>
            <Tooltip contentStyle={{fontSize:12}}/>
            <Bar dataKey="count" radius={[0,4,4,0]}>{data.map((d,i)=><Cell key={i} fill={d.color}/>)}</Bar>
          </BarChart>
        </ResponsiveContainer>
      </div>
    );
  };

  // ── 2. Theme heatmap
  const ThemeHeatmap = () => {
    const validPs = participants.filter(p => codingSegments[p.id]?.length);
    if (!validPs.length) return <p style={{color:C.muted,textAlign:'center',padding:'2rem'}}>No coded segments yet.</p>;
    const matrix = validPs.map(p => ({
      label: p.label,
      counts: themes.map(t => ({ theme:t, count:(codingSegments[p.id]||[]).filter(s=>usable(s)&&s.codes?.some(c=>c.themeId===t.id)).length }))
    }));
    const max = Math.max(1, ...matrix.flatMap(r=>r.counts.map(c=>c.count)));
    return (
      <div style={{overflowX:'auto'}}>
        <p style={{fontSize:'0.78rem',color:C.muted,margin:'0 0 0.75rem'}}>Segment count per participant × theme. Darker = more segments.</p>
        <table style={{borderCollapse:'collapse',fontSize:'0.78rem',width:'100%'}}>
          <thead>
            <tr>
              <th style={{padding:'6px 10px',textAlign:'left',fontWeight:600,color:C.muted,background:'#fafafa',borderBottom:'1px solid #e0dbd3',minWidth:80}}>Participant</th>
              {themes.map(t=><th key={t.id} style={{padding:'6px 8px',fontWeight:600,color:t.color,background:t.bg+'88',borderBottom:'1px solid #e0dbd3',fontSize:'0.72rem',maxWidth:90,verticalAlign:'bottom'}}>{t.name}</th>)}
            </tr>
          </thead>
          <tbody>
            {matrix.map((row,i)=>(
              <tr key={row.label} style={{background:i%2===0?'#fff':'#fafafa'}}>
                <td style={{padding:'6px 10px',fontWeight:500,color:C.primary,borderBottom:'1px solid #f0ede8'}}>{row.label}</td>
                {row.counts.map(({theme,count})=>(
                  <td key={theme.id} style={{padding:'6px 8px',textAlign:'center',borderBottom:'1px solid #f0ede8',background:count>0?`${theme.color}${Math.round((count/max)*180+40).toString(16).padStart(2,'0')}`:'#f8f8f8',color:count>0?'#fff':'#ccc',fontWeight:count>0?600:400}}>
                    {count||''}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  };

  // ── 3. Co-occurrence network
  const CoOccurrenceNetwork = () => {
    const svgRef = useRef();
    useEffect(() => {
      if (!svgRef.current || !d3) return;
      const svg = d3.select(svgRef.current);
      svg.selectAll('*').remove();
      const w = svgRef.current.clientWidth || 600, h = 420;
      svg.attr('viewBox', `0 0 ${w} ${h}`);

      const codeCount = {}, coOccur = {};
      participants.forEach(p => {
        const segs = (codingSegments[p.id]||[]).filter(usable);
        const codesInP = new Set(segs.flatMap(s=>(s.codes||[]).map(c=>String(c.codeId))));
        codesInP.forEach(c => { codeCount[c]=(codeCount[c]||0)+1; });
        const arr=[...codesInP];
        for(let i=0;i<arr.length;i++) for(let j=i+1;j<arr.length;j++){
          const k=[arr[i],arr[j]].sort().join('::');
          coOccur[k]=(coOccur[k]||0)+1;
        }
      });

      const usedCodes=codes.filter(c=>codeCount[String(c.id)]);
      if(!usedCodes.length){svg.append('text').attr('x',w/2).attr('y',h/2).attr('text-anchor','middle').attr('fill','#9b9b9b').text('No coded segments yet.');return;}
      const nodes=usedCodes.map(c=>({id:String(c.id),name:c.name,count:codeCount[String(c.id)]||0,color:themeMap[c.theme]?.color||'#888'}));
      const links=Object.entries(coOccur).map(([k,v])=>{const[s,t]=k.split('::');return{source:s,target:t,value:v};}).filter(l=>l.value>0&&nodes.find(n=>n.id===l.source)&&nodes.find(n=>n.id===l.target));

      const sim=d3.forceSimulation(nodes)
        .force('link',d3.forceLink(links).id(d=>d.id).distance(90))
        .force('charge',d3.forceManyBody().strength(-180))
        .force('center',d3.forceCenter(w/2,h/2))
        .force('collide',d3.forceCollide().radius(d=>Math.max(10,Math.sqrt(d.count)*8)+16));

      const link=svg.append('g').selectAll('line').data(links).join('line').attr('stroke','#d4cfc7').attr('stroke-width',d=>Math.sqrt(d.value)*1.5).attr('opacity',0.6);
      const node=svg.append('g').selectAll('g').data(nodes).join('g').call(d3.drag().on('start',(e,d)=>{if(!e.active)sim.alphaTarget(0.3).restart();d.fx=d.x;d.fy=d.y;}).on('drag',(e,d)=>{d.fx=e.x;d.fy=e.y;}).on('end',(e,d)=>{if(!e.active)sim.alphaTarget(0);d.fx=null;d.fy=null;}));
      node.append('circle').attr('r',d=>Math.max(8,Math.sqrt(d.count)*7)).attr('fill',d=>d.color).attr('opacity',0.85).attr('stroke','#fff').attr('stroke-width',2);
      node.append('text').attr('text-anchor','middle').attr('dy',d=>Math.max(8,Math.sqrt(d.count)*7)+13).attr('font-size','10').attr('fill','#4A5568').text(d=>d.name.length>18?d.name.slice(0,16)+'…':d.name);
      node.append('title').text(d=>`${d.name} — ${d.count} participant${d.count!==1?'s':''}`);
      sim.on('tick',()=>{link.attr('x1',d=>d.source.x).attr('y1',d=>d.source.y).attr('x2',d=>d.target.x).attr('y2',d=>d.target.y);node.attr('transform',d=>`translate(${d.x},${d.y})`);});
      return ()=>sim.stop();
    }, []);
    return (
      <div>
        <p style={{fontSize:'0.78rem',color:C.muted,margin:'0 0 0.5rem'}}>Nodes = codes · Size = participant frequency · Links = codes appearing together · Drag to explore</p>
        <svg ref={svgRef} style={{width:'100%',height:420,background:'#fafafa',borderRadius:10,border:'1px solid #e0dbd3'}}/>
      </div>
    );
  };

  // ── 4. Participant comparison matrix
  const ParticipantMatrix = () => {
    const validPs = participants.filter(p=>codingSegments[p.id]?.length);
    if (!validPs.length) return <p style={{color:C.muted,textAlign:'center',padding:'2rem'}}>No coded segments yet.</p>;
    const countMap = {};
    validPs.forEach(p=>(codingSegments[p.id]||[]).filter(usable).forEach(s=>(s.codes||[]).forEach(c=>{const k=`${p.id}::${c.codeId}`;countMap[k]=(countMap[k]||0)+1;})));
    const activeCodes = codes.filter(c=>validPs.some(p=>countMap[`${p.id}::${c.id}`]));
    const max = Math.max(1,...Object.values(countMap));
    return (
      <div style={{overflowX:'auto'}}>
        <p style={{fontSize:'0.78rem',color:C.muted,margin:'0 0 0.75rem'}}>Segment count per participant × code. Darker = more coded segments.</p>
        <table style={{borderCollapse:'collapse',fontSize:'0.72rem',width:'100%'}}>
          <thead>
            <tr>
              <th style={{padding:'5px 8px',textAlign:'left',fontWeight:600,color:C.muted,background:'#fafafa',borderBottom:'1px solid #e0dbd3',position:'sticky',left:0,minWidth:70}}>Participant</th>
              {activeCodes.map(c=>{const t=themeMap[c.theme];return(<th key={c.id} style={{padding:'4px 5px',fontWeight:500,fontSize:'0.68rem',color:t?.color||C.muted,borderBottom:'1px solid #e0dbd3',maxWidth:70,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',verticalAlign:'bottom',background:t?.bg+'55'||'#fafafa'}} title={c.name}>{c.name.length>12?c.name.slice(0,11)+'…':c.name}</th>);})}
            </tr>
          </thead>
          <tbody>
            {validPs.map((p,i)=>(
              <tr key={p.id} style={{background:i%2===0?'#fff':'#fafafa'}}>
                <td style={{padding:'5px 8px',fontWeight:500,color:C.primary,borderBottom:'1px solid #f0ede8',position:'sticky',left:0,background:i%2===0?'#fff':'#fafafa'}}>{p.label}</td>
                {activeCodes.map(c=>{const count=countMap[`${p.id}::${c.id}`]||0;const t=themeMap[c.theme];const intensity=count>0?Math.round((count/max)*180+40):0;return(<td key={c.id} style={{padding:'5px 5px',textAlign:'center',borderBottom:'1px solid #f0ede8',background:count>0?`${t?.color||'#888'}${intensity.toString(16).padStart(2,'0')}`:'transparent',color:count>0?'#fff':'#ccc',fontWeight:count>0?600:400,fontSize:'0.78rem'}}>{count||''}</td>);})}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  };

  // ── 5. Confidence calibration (AI confidence vs human agreement)
  const CalibrationChart = () => {
    // All AI segments that a human has reviewed (confirmed = agree, rejected = disagree)
    const reviewed = participants.flatMap(p => (codingSegments[p.id]||[])
      .filter(s => s.addedBy==='ai' && typeof s.confidence==='number' && (s.confirmed || s.rejected)));
    if (reviewed.length < 3) {
      return (
        <div style={{padding:'1.5rem',textAlign:'center',color:C.muted}}>
          <p style={{margin:'0 0 0.4rem',fontWeight:500}}>Not enough reviewed segments yet</p>
          <p style={{fontSize:'0.83rem',margin:0,lineHeight:1.6}}>Calibration compares the AI's confidence against your own judgement. Go to a participant's <strong>📍 Coding</strong> view and confirm or reject AI-suggested segments. Once at least a few are reviewed, this chart shows whether the AI's confidence is trustworthy.</p>
        </div>
      );
    }
    const bins = [
      { label:'<0.5', min:0, max:0.5 },
      { label:'0.5–0.6', min:0.5, max:0.6 },
      { label:'0.6–0.7', min:0.6, max:0.7 },
      { label:'0.7–0.8', min:0.7, max:0.8 },
      { label:'0.8–0.9', min:0.8, max:0.9 },
      { label:'0.9–1.0', min:0.9, max:1.001 },
    ];
    const data = bins.map(b => {
      const inBin = reviewed.filter(s => s.confidence>=b.min && s.confidence<b.max);
      const agreed = inBin.filter(s => s.confirmed).length;
      const avgConf = inBin.length ? inBin.reduce((sum,s)=>sum+s.confidence,0)/inBin.length : (b.min+b.max)/2;
      return {
        label: b.label,
        n: inBin.length,
        agreement: inBin.length ? Math.round((agreed/inBin.length)*100) : null,
        avgConf: Math.round(avgConf*100),
        perfect: Math.round(((b.min+b.max)/2)*100),
      };
    }).filter(d => d.n > 0);
    // Expected Calibration Error
    const N = reviewed.length;
    const ece = data.reduce((sum,d)=> sum + (d.n/N)*Math.abs(d.agreement - d.avgConf), 0) / 100;
    const eceLabel = ece <= 0.05 ? 'Excellent' : ece <= 0.10 ? 'Good' : ece <= 0.20 ? 'Moderate' : 'Poor';
    const eceColor = ece <= 0.05 ? '#15803d' : ece <= 0.10 ? '#16a34a' : ece <= 0.20 ? '#b45309' : '#dc2626';
    const overallAgree = Math.round((reviewed.filter(s=>s.confirmed).length / N) * 100);

    return (
      <div>
        <p style={{fontSize:'0.78rem',color:C.muted,margin:'0 0 0.5rem',lineHeight:1.6}}>
          Each bar shows how often you agreed with AI segments at a given confidence level. The dashed line is perfect calibration (agreement = confidence). Bars near the line mean the AI's confidence is trustworthy.
        </p>
        <div style={{display:'flex',gap:'0.75rem',flexWrap:'wrap',marginBottom:'0.85rem'}}>
          <div style={{background:eceColor+'15',border:`1px solid ${eceColor}55`,borderRadius:8,padding:'0.5rem 0.85rem'}}>
            <div style={{fontSize:'0.68rem',color:C.muted,textTransform:'uppercase',letterSpacing:'0.06em'}}>Calibration error (ECE)</div>
            <div style={{fontSize:'1.1rem',fontWeight:600,color:eceColor}}>{ece.toFixed(3)} · {eceLabel}</div>
          </div>
          <div style={{background:'#f0f5f2',border:'1px solid #c6ede1',borderRadius:8,padding:'0.5rem 0.85rem'}}>
            <div style={{fontSize:'0.68rem',color:C.muted,textTransform:'uppercase',letterSpacing:'0.06em'}}>Reviewed segments</div>
            <div style={{fontSize:'1.1rem',fontWeight:600,color:C.primary}}>{N} · {overallAgree}% agreement</div>
          </div>
        </div>
        <ResponsiveContainer width="100%" height={300}>
          <ComposedChart data={data} margin={{left:0,right:20,top:10}}>
            <CartesianGrid strokeDasharray="3 3" stroke="#f0ede8"/>
            <XAxis dataKey="label" tick={{fontSize:11}} label={{value:'AI confidence',position:'insideBottom',offset:-2,fontSize:11,fill:'#6b6b6b'}}/>
            <YAxis domain={[0,100]} tick={{fontSize:11}} label={{value:'Agreement %',angle:-90,position:'insideLeft',fontSize:11,fill:'#6b6b6b'}}/>
            <Tooltip contentStyle={{fontSize:12}} formatter={(v,n)=>n==='agreement'?[`${v}%`,'Your agreement']:n==='perfect'?[`${v}%`,'Perfect calibration']:[v,n]}/>
            <Bar dataKey="agreement" radius={[4,4,0,0]} name="agreement">
              {data.map((d,i)=><Cell key={i} fill={d.agreement>=d.perfect-10&&d.agreement<=d.perfect+10?'#15803d':'#b45309'}/>)}
            </Bar>
            <Line type="monotone" dataKey="perfect" stroke="#1a3a2e" strokeDasharray="5 4" dot={false} name="perfect"/>
          </ComposedChart>
        </ResponsiveContainer>
        <div style={{display:'flex',gap:'0.5rem',flexWrap:'wrap',marginTop:'0.5rem'}}>
          {data.map(d=>(
            <span key={d.label} style={{fontSize:'0.7rem',color:C.muted,background:'#fafafa',border:'1px solid #e0dbd3',borderRadius:5,padding:'2px 7px'}}>
              {d.label}: {d.n} segment{d.n!==1?'s':''}
            </span>
          ))}
        </div>
        <p style={{fontSize:'0.74rem',color:C.muted,margin:'0.75rem 0 0',lineHeight:1.6,fontStyle:'italic'}}>
          ECE (Expected Calibration Error) is the average gap between confidence and actual agreement, weighted by how many segments fall in each band. Lower is better: ≤0.05 excellent, ≤0.10 good, ≤0.20 moderate. This statistic is reportable as a validation result.
        </p>
      </div>
    );
  };

  // ── 6. Saturation tracking (new codes appearing as participants are added)
  const SaturationChart = () => {
    const ordered = participants.filter(p => (codingSegments[p.id]||[]).some(usable));
    if (ordered.length < 2) {
      return (
        <div style={{padding:'1.5rem',textAlign:'center',color:C.muted}}>
          <p style={{margin:'0 0 0.4rem',fontWeight:500}}>Need at least 2 coded participants</p>
          <p style={{fontSize:'0.83rem',margin:0,lineHeight:1.6}}>Saturation tracking shows how many new codes each additional participant introduces. When new codes stop appearing, you have empirical evidence the sample is adequate. Extract coded segments for more participants to build the curve.</p>
        </div>
      );
    }
    const seen = new Set();
    const data = ordered.map((p,idx)=>{
      const segs = (codingSegments[p.id]||[]).filter(usable);
      const here = new Set(segs.flatMap(s=>(s.codes||[]).map(c=>String(c.codeId))));
      let nw = 0;
      here.forEach(c=>{ if(!seen.has(c)){ nw++; seen.add(c); } });
      return {
        label: p.label,
        order: idx+1,
        cumulative: seen.size,
        newCodes: nw,
        totalHere: here.size,
        newRate: here.size ? Math.round((nw/here.size)*100) : 0,
      };
    });
    // Saturation: last participant(s) introducing <10% new codes
    const lastNewRate = data[data.length-1].newRate;
    const satIdx = data.findIndex((d,i)=> i>0 && d.newRate<10 && data.slice(i).every(x=>x.newRate<15));
    const saturated = satIdx !== -1;

    return (
      <div>
        <p style={{fontSize:'0.78rem',color:C.muted,margin:'0 0 0.75rem',lineHeight:1.6}}>
          The line shows cumulative unique codes as each participant is added; bars show how many codes each participant introduced for the first time. A flattening line and shrinking bars indicate theoretical saturation.
        </p>
        <div style={{display:'flex',gap:'0.75rem',flexWrap:'wrap',marginBottom:'0.85rem'}}>
          <div style={{background:saturated?'#f0fdf4':'#fffbeb',border:`1px solid ${saturated?'#15803d55':'#e8c97a'}`,borderRadius:8,padding:'0.5rem 0.85rem'}}>
            <div style={{fontSize:'0.68rem',color:C.muted,textTransform:'uppercase',letterSpacing:'0.06em'}}>Saturation</div>
            <div style={{fontSize:'1.0rem',fontWeight:600,color:saturated?'#15803d':'#b45309'}}>
              {saturated ? `Likely reached at ${data[satIdx].label}` : 'Not yet reached'}
            </div>
          </div>
          <div style={{background:'#f0f5f2',border:'1px solid #c6ede1',borderRadius:8,padding:'0.5rem 0.85rem'}}>
            <div style={{fontSize:'0.68rem',color:C.muted,textTransform:'uppercase',letterSpacing:'0.06em'}}>Total unique codes</div>
            <div style={{fontSize:'1.0rem',fontWeight:600,color:C.primary}}>{seen.size} · last added {lastNewRate}% new</div>
          </div>
        </div>
        <ResponsiveContainer width="100%" height={300}>
          <ComposedChart data={data} margin={{left:0,right:20,top:10}}>
            <CartesianGrid strokeDasharray="3 3" stroke="#f0ede8"/>
            <XAxis dataKey="label" tick={{fontSize:11}}/>
            <YAxis yAxisId="left" tick={{fontSize:11}} label={{value:'Cumulative codes',angle:-90,position:'insideLeft',fontSize:11,fill:'#6b6b6b'}}/>
            <YAxis yAxisId="right" orientation="right" tick={{fontSize:11}} label={{value:'New per participant',angle:90,position:'insideRight',fontSize:11,fill:'#6b6b6b'}}/>
            <Tooltip contentStyle={{fontSize:12}} formatter={(v,n)=>n==='cumulative'?[v,'Cumulative unique']:n==='newCodes'?[v,'New this participant']:[v,n]}/>
            <Bar yAxisId="right" dataKey="newCodes" radius={[4,4,0,0]} fill="#b8892a" name="newCodes" opacity={0.55}/>
            <Line yAxisId="left" type="monotone" dataKey="cumulative" stroke="#1a3a2e" strokeWidth={2} dot={{r:3}} name="cumulative"/>
          </ComposedChart>
        </ResponsiveContainer>
        <p style={{fontSize:'0.74rem',color:C.muted,margin:'0.75rem 0 0',lineHeight:1.6,fontStyle:'italic'}}>
          Saturation is flagged when a participant introduces fewer than 10% new codes and all subsequent participants stay below 15%. Participant order follows the order in your Participants list. Reportable as evidence for sample adequacy in grounded theory designs.
        </p>
      </div>
    );
  };

  const hasData = allSegs.length > 0;
  const hidden = rawCount - allSegs.length;
  const showBar = tab !== 'search' && tab !== 'calibration';

  // ── 7. Code report: every quotation under a code, across participants
  const renderCodeReport = () => {
    const index = {};
    allSegs.forEach(s => (s.codes || []).forEach(c => {
      const key = String(c.codeId);
      if (!index[key]) index[key] = { id: key, name: c.codeName, themeId: c.themeId, themeName: c.themeName, segs: [] };
      index[key].segs.push(s);
    }));
    const rows = Object.values(index).filter(r => !reportTheme || r.themeId === reportTheme).sort((a, b) => b.segs.length - a.segs.length);
    const chosen = reportCode && index[reportCode] ? index[reportCode] : null;
    const exportRows = chosen ? [chosen] : rows;
    const flat = exportRows.flatMap(r => r.segs.map(s => [r.name, r.themeName || '', s.participantLabel, s.text, s.addedBy === 'ai' && typeof s.confidence === 'number' ? s.confidence : '', s.addedBy === 'human' ? 'Human' : 'AI', s.confirmed ? 'Confirmed' : 'Pending', s.verified === false ? 'Not verified' : 'Verified']));
    const downloadXlsx = () => {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Code', 'Theme', 'Participant', 'Quote', 'Confidence', 'Coded by', 'Status', 'Quote check'], ...flat]), 'Quotations');
      XLSX.writeFile(wb, `code-report${chosen ? '-' + chosen.name.replace(/[^a-z0-9]+/gi, '_').toLowerCase() : ''}.xlsx`);
    };
    const downloadText = () => {
      const lines = [];
      exportRows.forEach(r => { lines.push(`## ${r.name} (${r.segs.length} segment${r.segs.length !== 1 ? 's' : ''})`, ''); r.segs.forEach(s => lines.push(`- ${s.participantLabel}: "${s.text}"`)); lines.push(''); });
      const url = URL.createObjectURL(new Blob([lines.join('\n')], { type: 'text/plain' }));
      const a = document.createElement('a'); a.href = url; a.download = 'code-report.txt'; a.click(); URL.revokeObjectURL(url);
    };
    const sel = { padding: '0.4rem 0.6rem', border: `1px solid ${C.border}`, borderRadius: 7, fontSize: '0.8rem', fontFamily: "'DM Sans',sans-serif", background: '#fff', outline: 'none', maxWidth: 260 };
    const dl = { background: 'transparent', color: C.primary, border: `1px solid ${C.border}`, borderRadius: 7, padding: '0.4rem 0.75rem', fontSize: '0.78rem', cursor: 'pointer', fontFamily: "'DM Sans',sans-serif" };
    return (
      <div>
        <p style={{ fontSize: '0.78rem', color: C.muted, margin: '0 0 0.75rem', lineHeight: 1.6 }}>Every quotation coded under a code, across all participants. Use it to see how a theme is expressed and to pull evidence for your write-up.</p>
        <div style={{ display: 'flex', gap: '0.5rem', flexWrap: 'wrap', marginBottom: '0.85rem', alignItems: 'center' }}>
          <select value={reportTheme} onChange={e => { setReportTheme(e.target.value); setReportCode(''); }} style={sel}>
            <option value="">All themes</option>
            {themes.map(t => <option key={t.id} value={t.id}>{t.name}</option>)}
          </select>
          <select value={reportCode} onChange={e => setReportCode(e.target.value)} style={sel}>
            <option value="">All codes (summary)</option>
            {rows.map(r => <option key={r.id} value={r.id}>{r.name} ({r.segs.length})</option>)}
          </select>
          <span style={{ flex: 1 }} />
          <button onClick={downloadXlsx} style={dl}>↓ Excel</button>
          <button onClick={downloadText} style={dl}>↓ Text</button>
        </div>
        {!chosen ? (
          <div style={{ overflowX: 'auto' }}>
            <table style={{ borderCollapse: 'collapse', fontSize: '0.8rem', width: '100%' }}>
              <thead><tr>{['Code', 'Theme', 'Segments', 'Participants'].map(h => <th key={h} style={{ textAlign: 'left', padding: '6px 10px', background: '#fafafa', borderBottom: `1px solid ${C.border}`, color: C.muted, fontWeight: 600 }}>{h}</th>)}</tr></thead>
              <tbody>
                {rows.map((r, i) => (
                  <tr key={r.id} onClick={() => setReportCode(r.id)} style={{ cursor: 'pointer', background: i % 2 === 0 ? '#fff' : '#fafafa' }}>
                    <td style={{ padding: '6px 10px', fontWeight: 500, color: themeMap[r.themeId]?.color || C.primary }}>{r.name}</td>
                    <td style={{ padding: '6px 10px', color: C.muted }}>{r.themeName || ''}</td>
                    <td style={{ padding: '6px 10px' }}>{r.segs.length}</td>
                    <td style={{ padding: '6px 10px' }}>{new Set(r.segs.map(s => s.participantId)).size}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            {rows.length === 0 && <p style={{ color: C.muted, textAlign: 'center', padding: '1.5rem' }}>No codes match this theme yet.</p>}
          </div>
        ) : (
          <div>
            <h4 style={{ fontFamily: "'Cormorant Garamond',serif", fontSize: '1.15rem', color: themeMap[chosen.themeId]?.color || C.primary, margin: '0 0 0.6rem' }}>{chosen.name} <span style={{ fontSize: '0.75rem', color: C.muted, fontFamily: "'DM Sans',sans-serif" }}>{chosen.themeName} · {chosen.segs.length} segment{chosen.segs.length !== 1 ? 's' : ''}</span></h4>
            {Object.entries(chosen.segs.reduce((acc, s) => { (acc[s.participantLabel] = acc[s.participantLabel] || []).push(s); return acc; }, {})).map(([label, segs]) => (
              <div key={label} style={{ marginBottom: '0.9rem' }}>
                <div style={{ fontWeight: 600, fontSize: '0.85rem', color: C.primary, marginBottom: '0.3rem' }}>{label} <span style={{ fontWeight: 400, color: C.muted }}>({segs.length})</span></div>
                {segs.map(s => (
                  <div key={s.id} style={{ borderLeft: `3px solid ${themeMap[chosen.themeId]?.color || C.primary}`, background: '#fafaf8', padding: '0.5rem 0.75rem', marginBottom: '0.4rem', borderRadius: '0 6px 6px 0' }}>
                    <p style={{ margin: 0, fontStyle: 'italic', fontSize: '0.84rem', lineHeight: 1.55, color: '#2c2c2c' }}>"{s.text}"</p>
                    <div style={{ display: 'flex', gap: '0.4rem', marginTop: '0.3rem', flexWrap: 'wrap', fontSize: '0.68rem' }}>
                      <span style={{ color: s.addedBy === 'human' ? '#0A6B52' : '#1A5C9E' }}>{s.addedBy === 'human' ? 'Manual' : 'AI'}</span>
                      {s.addedBy === 'ai' && typeof s.confidence === 'number' && <span style={{ background: confBg(s.confidence), color: confColor(s.confidence), padding: '0 6px', borderRadius: 4, fontWeight: 600 }}>{confLabel(s.confidence)} {(s.confidence * 100).toFixed(0)}%</span>}
                      <span style={{ color: s.confirmed ? '#15803d' : C.muted }}>{s.confirmed ? 'Confirmed' : 'Pending review'}</span>
                      {s.verified === false && <span style={{ color: '#b45309' }}>quote not matched verbatim</span>}
                    </div>
                  </div>
                ))}
              </div>
            ))}
            <button onClick={() => setReportCode('')} style={{ ...dl, marginTop: '0.25rem' }}>← All codes</button>
          </div>
        )}
      </div>
    );
  };

  // ── 8. Search across every participant source
  const renderSearch = () => {
    const q = searchQuery.trim();
    const hits = []; const perP = {}; let total = 0;
    if (q.length >= 2) {
      const re = new RegExp(escapeRegExp(q), 'gi');
      (allParticipants || participants).forEach(p => (p.files || []).forEach(f => {
        const text = f.text || ''; if (!text) return;
        re.lastIndex = 0; let m;
        while ((m = re.exec(text)) !== null) {
          total++; perP[p.label] = (perP[p.label] || 0) + 1;
          if (hits.length < 150) {
            const a = Math.max(0, m.index - 90), b = Math.min(text.length, m.index + m[0].length + 90);
            hits.push({ label: p.label, source: f.fileName || f.dataType, before: text.slice(a, m.index), match: m[0], after: text.slice(m.index + m[0].length, b) });
          }
        }
      }));
    }
    return (
      <div>
        <p style={{ fontSize: '0.78rem', color: C.muted, margin: '0 0 0.6rem', lineHeight: 1.6 }}>Search every source file of every participant at once. Useful for checking whether a word or idea appears elsewhere before you finalise a code.</p>
        <input value={searchQuery} onChange={e => setSearchQuery(e.target.value)} placeholder="Search all transcripts (2 or more characters)…" style={{ width: '100%', padding: '0.6rem 0.8rem', border: `1px solid ${C.border}`, borderRadius: 8, fontSize: '0.85rem', fontFamily: "'DM Sans',sans-serif", outline: 'none', boxSizing: 'border-box', marginBottom: '0.75rem' }} />
        {q.length >= 2 && <p style={{ fontSize: '0.8rem', color: C.muted, margin: '0 0 0.6rem' }}>{total} match{total !== 1 ? 'es' : ''} in {Object.keys(perP).length} participant{Object.keys(perP).length !== 1 ? 's' : ''}{Object.keys(perP).length > 0 ? ' (' + Object.entries(perP).map(([l, n]) => `${l}: ${n}`).join(', ') + ')' : ''}{total > hits.length ? `. Showing the first ${hits.length}.` : ''}</p>}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '0.4rem', maxHeight: 460, overflowY: 'auto' }}>
          {hits.map((h, i) => (
            <div key={i} style={{ border: `1px solid ${C.border}`, borderRadius: 7, padding: '0.5rem 0.75rem', background: '#fff', fontSize: '0.82rem', lineHeight: 1.6 }}>
              <span style={{ fontSize: '0.7rem', color: C.muted, display: 'block' }}>{h.label} · {h.source}</span>
              <span style={{ color: '#4a5568' }}>…{h.before}</span><mark style={{ background: '#ffe08a', padding: '0 1px' }}>{h.match}</mark><span style={{ color: '#4a5568' }}>{h.after}…</span>
            </div>
          ))}
        </div>
      </div>
    );
  };

  return (
    <div style={{background:C.surface,borderRadius:12,border:`1px solid ${C.border}`,overflow:'hidden'}}>
      <div style={{display:'flex',borderBottom:`1px solid ${C.border}`,overflowX:'auto',background:'#fafafa'}}>
        {[['frequency','📊 Code Frequency'],['heatmap','🟦 Theme Heatmap'],['cooccurrence','🕸 Co-occurrence'],['matrix','📋 Participant Matrix'],['report','📑 Code Report'],['calibration','🎯 Calibration'],['saturation','📉 Saturation'],['search','🔎 Search']].map(([id,label])=>(
          <button key={id} onClick={()=>setTab(id)} style={tabBtn(id)}>{label}</button>
        ))}
      </div>
      {tab !== 'search' && tab !== 'calibration' && !hasData && (
        <div style={{padding:'2.5rem',textAlign:'center',color:C.muted}}>
          <p style={{margin:0}}>No usable coded segments yet.</p>
          <p style={{fontSize:'0.83rem',margin:'0.4rem 0 0',lineHeight:1.6}}>{rawCount > 0 ? `${rawCount} segment${rawCount!==1?'s are':' is'} hidden because ${confirmedOnly?'they are not yet confirmed, or ':''}their quotes could not be matched in the transcript. Confirm them in the Coding view${confirmedOnly?', or switch off "Confirmed segments only"':''}.` : 'Extract segments from the Results tab for at least one participant first.'}</p>
        </div>
      )}
      {(tab === 'search' || tab === 'calibration' || hasData) && (
        <div style={{padding:'1.25rem'}}>
          {showBar && (
            <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:'0.75rem',flexWrap:'wrap',marginBottom:'0.85rem',padding:'0.5rem 0.75rem',background:'#fafaf8',border:`1px solid ${C.border}`,borderRadius:8,fontSize:'0.78rem',color:C.muted}}>
              <label style={{display:'flex',alignItems:'center',gap:'0.4rem',cursor:'pointer'}}>
                <input type="checkbox" checked={confirmedOnly} onChange={e=>setConfirmedOnly(e.target.checked)}/> Confirmed segments only
              </label>
              <span>{allSegs.length} segment{allSegs.length!==1?'s':''} shown{hidden>0?`, ${hidden} hidden (unconfirmed, or quote not found in the transcript)`:''}</span>
            </div>
          )}
          {tab==='frequency' && <FrequencyChart/>}
          {tab==='heatmap' && <ThemeHeatmap/>}
          {tab==='cooccurrence' && <CoOccurrenceNetwork/>}
          {tab==='matrix' && <ParticipantMatrix/>}
          {tab==='report' && renderCodeReport()}
          {tab==='calibration' && <CalibrationChart/>}
          {tab==='saturation' && <SaturationChart/>}
          {tab==='search' && renderSearch()}
        </div>
      )}
    </div>
  );
}

// ─── TIME UTILITY ─────────────────────────────────────────────────────────────
function timeAgo(iso) {
  const diff = Date.now() - new Date(iso).getTime();
  const s = Math.floor(diff/1000), m = Math.floor(s/60), h = Math.floor(m/60), d = Math.floor(h/24);
  if (d>0) return `${d}d ago`; if (h>0) return `${h}h ago`;
  if (m>0) return `${m}m ago`; return 'just now';
}

// ─── AUDIT TRAIL ──────────────────────────────────────────────────────────────
function AuditTrail({ entries, onExportCSV, onClear }) {
  const [filter, setFilter] = useState('all');
  const [search, setSearch] = useState('');
  const [expanded, setExpanded] = useState(null);
  const [confirmClear, setConfirmClear] = useState(false);
  const C = { primary:'#1a3a2e', muted:'#6b6b6b', border:'#e0dbd3', surface:'#fff', bg:'#f0ede8' };

  const filtered = [...entries].reverse()
    .filter(e => filter==='all' || e.category===filter)
    .filter(e => !search || e.description.toLowerCase().includes(search.toLowerCase()) || e.action.toLowerCase().includes(search.toLowerCase()));

  const counts = Object.keys(AUDIT_CATEGORIES).reduce((acc,cat) => {
    acc[cat]=entries.filter(e=>e.category===cat).length; return acc;
  }, {});

  return (
    <div style={{animation:'fadeIn 0.3s ease'}}>
      {/* Header */}
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',marginBottom:'1.25rem',flexWrap:'wrap',gap:'0.75rem'}}>
        <div>
          <h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.5rem',fontWeight:600,color:C.primary,margin:0}}>Audit Trail</h2>
          <p style={{color:C.muted,fontSize:'0.83rem',margin:'0.2rem 0 0'}}>
            Complete log of all analytical decisions and session events · {entries.length} entries
          </p>
        </div>
        <div style={{display:'flex',gap:'0.5rem'}}>
          <button onClick={onExportCSV} style={{background:C.primary,color:'#fff',border:'none',borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Export trail</button>
          {!confirmClear
            ? <button onClick={()=>setConfirmClear(true)} style={{background:'transparent',color:C.muted,border:`1px solid ${C.border}`,borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Clear</button>
            : <><button onClick={()=>{onClear();setConfirmClear(false);}} style={{background:'#8b1a1a',color:'#fff',border:'none',borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Confirm clear</button><button onClick={()=>setConfirmClear(false)} style={{background:'transparent',color:C.muted,border:`1px solid ${C.border}`,borderRadius:7,padding:'0.5rem 0.9rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Cancel</button></>
          }
        </div>
      </div>

      {/* Category stats */}
      <div style={{display:'flex',gap:'0.5rem',flexWrap:'wrap',marginBottom:'1rem'}}>
        <button onClick={()=>setFilter('all')} style={{padding:'4px 12px',borderRadius:20,border:`1px solid ${filter==='all'?C.primary:C.border}`,background:filter==='all'?C.primary:'#fff',color:filter==='all'?'#fff':C.muted,fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>
          All ({entries.length})
        </button>
        {Object.entries(AUDIT_CATEGORIES).map(([key,cat])=>(
          <button key={key} onClick={()=>setFilter(key)} style={{display:'inline-flex',alignItems:'center',gap:4,padding:'4px 12px',borderRadius:20,border:`1px solid ${filter===key?cat.color:C.border}`,background:filter===key?cat.color:'#fff',color:filter===key?'#fff':C.muted,fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>
            {cat.icon} {cat.label} ({counts[key]||0})
          </button>
        ))}
      </div>

      {/* Search */}
      <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Search log…"
        style={{width:'100%',padding:'0.6rem 0.8rem',border:`1px solid ${C.border}`,borderRadius:8,fontSize:'0.85rem',fontFamily:"'DM Sans',sans-serif",outline:'none',marginBottom:'1rem',boxSizing:'border-box'}}/>

      {/* Empty state */}
      {entries.length===0&&(
        <div style={{background:C.surface,borderRadius:12,padding:'3rem',textAlign:'center',color:C.muted,border:`1px solid ${C.border}`}}>
          <p style={{margin:0}}>No entries yet.</p>
          <p style={{fontSize:'0.83rem',margin:'0.4rem 0 0'}}>The audit trail records automatically as you work — run an analysis, code segments, or write a memo to begin.</p>
        </div>
      )}

      {/* Log entries */}
      <div style={{display:'flex',flexDirection:'column',gap:'0.4rem'}}>
        {filtered.map(entry=>{
          const cat=AUDIT_CATEGORIES[entry.category]||AUDIT_CATEGORIES.SESSION;
          const isExp=expanded===entry.id;
          const hasDetails=entry.details&&Object.keys(entry.details).length>0;
          return(
            <div key={entry.id} style={{background:C.surface,borderRadius:9,border:`1px solid ${C.border}`,borderLeft:`4px solid ${cat.color}`,overflow:'hidden',transition:'all 0.15s'}}>
              <div onClick={()=>hasDetails&&setExpanded(isExp?null:entry.id)}
                style={{display:'flex',alignItems:'center',gap:'0.75rem',padding:'0.6rem 0.9rem',cursor:hasDetails?'pointer':'default',userSelect:'none'}}>
                <span style={{fontSize:'0.95rem',flexShrink:0}}>{cat.icon}</span>
                <span style={{fontSize:'0.7rem',fontWeight:600,padding:'2px 8px',borderRadius:12,background:cat.bg,color:cat.color,flexShrink:0,minWidth:70,textAlign:'center'}}>{cat.label}</span>
                <span style={{flex:1,fontSize:'0.84rem',color:'#2c2c2c',lineHeight:1.4}}>{entry.description}</span>
                <span style={{fontSize:'0.72rem',color:C.muted,flexShrink:0,whiteSpace:'nowrap'}} title={new Date(entry.timestamp).toLocaleString('en-GB')}>{timeAgo(entry.timestamp)}</span>
                {hasDetails&&<span style={{fontSize:'0.65rem',color:C.muted}}>{isExp?'▼':'▶'}</span>}
              </div>
              {isExp&&hasDetails&&(
                <div style={{borderTop:`1px solid ${C.border}`,padding:'0.6rem 0.9rem 0.7rem',background:'#fafaf8'}}>
                  <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(180px,1fr))',gap:'0.4rem'}}>
                    {Object.entries(entry.details).filter(([,v])=>v!==undefined&&v!==null&&v!=='').map(([k,v])=>(
                      <div key={k} style={{fontSize:'0.75rem'}}>
                        <span style={{color:C.muted,display:'block',textTransform:'uppercase',letterSpacing:'0.06em',fontSize:'0.67rem',marginBottom:'1px'}}>{k.replace(/_/g,' ')}</span>
                        <span style={{color:'#2c2c2c',fontWeight:500}}>{Array.isArray(v)?v.join(', '):String(v)}</span>
                      </div>
                    ))}
                    <div style={{fontSize:'0.75rem'}}>
                      <span style={{color:C.muted,display:'block',textTransform:'uppercase',letterSpacing:'0.06em',fontSize:'0.67rem',marginBottom:'1px'}}>Timestamp</span>
                      <span style={{color:'#2c2c2c',fontWeight:500}}>{new Date(entry.timestamp).toLocaleString('en-GB')}</span>
                    </div>
                    {entry.researcher&&<div style={{fontSize:'0.75rem'}}>
                      <span style={{color:C.muted,display:'block',textTransform:'uppercase',letterSpacing:'0.06em',fontSize:'0.67rem',marginBottom:'1px'}}>Researcher</span>
                      <span style={{color:'#2c2c2c',fontWeight:500}}>{entry.researcher}</span>
                    </div>}
                  </div>
                </div>
              )}
            </div>
          );
        })}
        {filtered.length===0&&entries.length>0&&(
          <p style={{textAlign:'center',color:C.muted,padding:'1.5rem'}}>No entries match your filter.</p>
        )}
      </div>
    </div>
  );
}

// ─── SUGGESTED CODES PANEL ───────────────────────────────────────────────────
function SuggestedCodesPanel({ suggestions, themes, onAdd, onAddAll, onDismiss }) {
  const C = { primary:'#1a3a2e', muted:'#6b6b6b', border:'#e0dbd3' };
  if (!suggestions?.length) return null;
  const themeMap = Object.fromEntries((themes||[]).map(t=>[t.id,t]));
  return (
    <div style={{background:'#f5f3ff',border:'1px solid #c4b5fd',borderRadius:10,padding:'1.25rem',marginTop:'1rem',animation:'fadeIn 0.3s ease'}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:'0.85rem',flexWrap:'wrap',gap:'0.5rem'}}>
        <div>
          <h4 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.1rem',color:'#4A3DAF',margin:0}}>✨ Emergent Code Suggestions</h4>
          <p style={{fontSize:'0.75rem',color:C.muted,margin:'0.15rem 0 0'}}>Patterns in the data not captured by the current codebook · {suggestions.length} suggestion{suggestions.length!==1?'s':''}</p>
        </div>
        <button onClick={onAddAll} style={{background:'#4A3DAF',color:'#fff',border:'none',borderRadius:7,padding:'0.4rem 0.85rem',fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>+ Add all to codebook</button>
      </div>
      <div style={{display:'flex',flexDirection:'column',gap:'0.65rem'}}>
        {suggestions.map((s,i)=>{
          const t = themes?.find(x=>x.id===s.suggestedThemeId) || themes?.[0];
          return(
            <div key={i} style={{background:'#fff',border:'1px solid #ddd6fe',borderRadius:8,padding:'0.85rem',position:'relative'}}>
              <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:'0.5rem',marginBottom:'0.4rem'}}>
                <div style={{flex:1}}>
                  <span style={{fontWeight:600,fontSize:'0.88rem',color:'#1c1c1c'}}>{s.name}</span>
                  {t&&<span style={{marginLeft:'0.5rem',fontSize:'0.7rem',background:t.bg||'#ede9fe',color:t.color||'#4A3DAF',padding:'1px 7px',borderRadius:4}}>{s.suggestedThemeName||t.name}</span>}
                </div>
                <div style={{display:'flex',gap:'0.3rem',flexShrink:0}}>
                  <button onClick={()=>onAdd(s)} style={{background:'#ede9fe',color:'#4A3DAF',border:'1px solid #c4b5fd',borderRadius:6,padding:'2px 9px',fontSize:'0.75rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>+ Add</button>
                  <button onClick={()=>onDismiss(i)} style={{background:'transparent',color:C.muted,border:'1px solid #e0dbd3',borderRadius:6,padding:'2px 7px',fontSize:'0.75rem',cursor:'pointer'}}>✕</button>
                </div>
              </div>
              <p style={{fontSize:'0.82rem',color:'#374151',margin:'0 0 0.3rem',lineHeight:1.5}}>{s.definition}</p>
              {s.example&&<p style={{fontSize:'0.78rem',color:C.muted,fontStyle:'italic',margin:'0 0 0.3rem',lineHeight:1.4}}>"{s.example?.slice(0,120)}{s.example?.length>120?'…':''}"</p>}
              {s.rationale&&<p style={{fontSize:'0.72rem',color:'#6b6b6b',margin:0}}>→ {s.rationale}</p>}
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ─── INDUCTIVE CODEBOOK MODAL ─────────────────────────────────────────────────
function InductiveCodebookModal({ codebook, onUseAsActive, onAddCode, onDownload, onClose }) {
  const [selTheme, setSelTheme] = useState(null);
  const [added, setAdded] = useState(new Set());
  const C = { primary:'#1a3a2e', muted:'#6b6b6b', border:'#e0dbd3', surface:'#fff' };
  const themes = codebook.themes || [];
  const codes  = codebook.codes  || [];
  const visible = selTheme ? codes.filter(c=>c.theme===selTheme) : codes;

  return (
    <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.55)',zIndex:3000,display:'flex',alignItems:'flex-start',justifyContent:'center',padding:'4vh 1rem',overflowY:'auto'}}>
      <div style={{background:C.surface,borderRadius:14,width:'100%',maxWidth:860,boxShadow:'0 20px 60px rgba(0,0,0,0.25)',display:'flex',flexDirection:'column',maxHeight:'88vh'}}>
        {/* Header */}
        <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',padding:'1.25rem 1.5rem',borderBottom:`1px solid ${C.border}`,background:'#f5f3ff',borderRadius:'14px 14px 0 0',flexShrink:0}}>
          <div>
            <h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.5rem',color:'#4A3DAF',margin:0}}>✨ Generated Inductive Codebook</h2>
            <p style={{fontSize:'0.8rem',color:C.muted,margin:'0.2rem 0 0'}}>{themes.length} themes · {codes.length} codes · generated from your data via open coding</p>
          </div>
          <div style={{display:'flex',gap:'0.5rem',flexShrink:0}}>
            <button onClick={onDownload} style={{background:'transparent',color:C.primary,border:`1px solid ${C.border}`,borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Download HTML</button>
            <button onClick={onUseAsActive} style={{background:'#4A3DAF',color:'#fff',border:'none',borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",fontWeight:500}}>Use as active codebook</button>
            <button onClick={onClose} style={{background:'transparent',border:`1px solid ${C.border}`,borderRadius:7,padding:'0.45rem 0.7rem',fontSize:'0.8rem',cursor:'pointer',color:C.muted}}>✕</button>
          </div>
        </div>

        {/* Body — theme list + code panel */}
        <div style={{display:'grid',gridTemplateColumns:'220px 1fr',flex:1,overflow:'hidden',minHeight:0}}>
          {/* Theme list */}
          <div style={{borderRight:`1px solid ${C.border}`,overflowY:'auto',padding:'0.75rem'}}>
            <button onClick={()=>setSelTheme(null)} style={{width:'100%',textAlign:'left',padding:'0.5rem 0.7rem',borderRadius:7,border:`1px solid ${selTheme===null?'#c4b5fd':C.border}`,background:selTheme===null?'#ede9fe':'transparent',color:selTheme===null?'#4A3DAF':C.muted,cursor:'pointer',marginBottom:'0.4rem',fontSize:'0.82rem',fontFamily:"'DM Sans',sans-serif"}}>
              All themes ({codes.length} codes)
            </button>
            {themes.map(t=>(
              <button key={t.id} onClick={()=>setSelTheme(t.id)} style={{width:'100%',textAlign:'left',padding:'0.5rem 0.7rem',borderRadius:7,border:`1px solid ${selTheme===t.id?t.color||'#c4b5fd':C.border}`,background:selTheme===t.id?(t.bg||'#ede9fe'):'transparent',color:selTheme===t.id?(t.color||'#4A3DAF'):C.primary,cursor:'pointer',marginBottom:'0.35rem',fontFamily:"'DM Sans',sans-serif",display:'block'}}>
                <div style={{fontWeight:500,fontSize:'0.83rem',marginBottom:'1px'}}>{t.name}</div>
                <div style={{fontSize:'0.7rem',color:selTheme===t.id?(t.color||'#4A3DAF'):C.muted}}>{codes.filter(c=>c.theme===t.id).length} codes</div>
              </button>
            ))}
          </div>

          {/* Code list */}
          <div style={{overflowY:'auto',padding:'0.85rem 1rem'}}>
            {visible.map((code,i)=>{
              const theme = themes.find(t=>t.id===code.theme);
              const isAdded = added.has(code.id||i);
              return(
                <div key={code.id||i} style={{border:`1px solid ${C.border}`,borderRadius:9,padding:'0.85rem',marginBottom:'0.6rem',background:isAdded?'#f0fdf4':'#fff'}}>
                  <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:'0.5rem',marginBottom:'0.35rem'}}>
                    <div style={{flex:1}}>
                      <span style={{fontWeight:600,fontSize:'0.9rem',color:C.primary}}>{code.name}</span>
                      {theme&&<span style={{marginLeft:'0.5rem',fontSize:'0.7rem',background:theme.bg||'#ede9fe',color:theme.color||'#4A3DAF',padding:'1px 7px',borderRadius:4}}>{theme.name}</span>}
                    </div>
                    {!isAdded
                      ? <button onClick={()=>{onAddCode(code,theme);setAdded(s=>new Set([...s,code.id||i]));}} style={{background:'#ede9fe',color:'#4A3DAF',border:'1px solid #c4b5fd',borderRadius:6,padding:'3px 9px',fontSize:'0.75rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",flexShrink:0}}>+ Add</button>
                      : <span style={{fontSize:'0.72rem',color:'#15803d',flexShrink:0}}>✓ Added</span>
                    }
                  </div>
                  <p style={{fontSize:'0.82rem',color:'#374151',margin:'0 0 0.25rem',lineHeight:1.5}}>{code.def}</p>
                  {code.example&&<p style={{fontSize:'0.78rem',color:C.muted,fontStyle:'italic',margin:0}}>"{code.example?.slice(0,120)}{code.example?.length>120?'…':''}"</p>}
                </div>
              );
            })}
          </div>
        </div>

        {/* Footer */}
        <div style={{padding:'0.75rem 1.5rem',borderTop:`1px solid ${C.border}`,background:'#fafafa',borderRadius:'0 0 14px 14px',flexShrink:0,display:'flex',justifyContent:'space-between',alignItems:'center'}}>
          <p style={{fontSize:'0.75rem',color:C.muted,margin:0}}>Individual codes add to your current codebook. "Use as active" replaces it entirely.</p>
          <button onClick={onClose} style={{background:'transparent',color:C.muted,border:`1px solid ${C.border}`,borderRadius:7,padding:'0.4rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Close</button>
        </div>
      </div>
    </div>
  );
}

// ─── PRIVACY / DE-IDENTIFICATION PANEL ───────────────────────────────────────
function PrivacyPanel({ participants, hasResults, onApply, keyCount, onDownloadKey }) {
  const [open, setOpen] = useState(false);
  const [rules, setRules] = useState([{ find: '', replace: '' }]);
  const [flags, setFlags] = useState({ email: true, phone: true, url: true });
  const [done, setDone] = useState(null);
  const C = { primary: '#1a3a2e', muted: '#6b6b6b', border: '#e0dbd3' };
  const pdfCount = participants.reduce((n, p) => n + (p.files || []).filter(f => f.pdfB64).length, 0);
  const preview = open ? participants.reduce((acc, p) => {
    (p.files || []).forEach(f => { if (!f.text) return; const r = deidentifyText(f.text, { names: rules, ...flags }); Object.keys(acc).forEach(k => { acc[k] += r.counts[k]; }); });
    return acc;
  }, { names: 0, email: 0, phone: 0, url: 0 }) : null;
  const validRules = rules.filter(r => r.find.trim() && r.replace.trim());
  const setRule = (i, field, v) => setRules(rs => rs.map((r, j) => j === i ? { ...r, [field]: v } : r));
  const inp = { padding: '0.4rem 0.6rem', border: `1px solid ${C.border}`, borderRadius: 6, fontSize: '0.82rem', fontFamily: "'DM Sans',sans-serif", outline: 'none', flex: 1, minWidth: 0 };
  return (
    <div style={{ background: '#fff', border: `1px solid ${C.border}`, borderRadius: 12, marginBottom: '1.25rem', overflow: 'hidden' }}>
      <button onClick={() => setOpen(o => !o)} style={{ width: '100%', display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '1rem', padding: '0.9rem 1.25rem', background: '#fafaf8', border: 'none', cursor: 'pointer', textAlign: 'left', fontFamily: "'DM Sans',sans-serif" }}>
        <span>
          <span style={{ fontWeight: 600, fontSize: '0.9rem', color: C.primary }}>🔒 Privacy and de-identification</span>
          <span style={{ display: 'block', fontSize: '0.76rem', color: C.muted, marginTop: 2, lineHeight: 1.5 }}>Transcripts are sent to an external AI service for analysis. Replace names and contact details first if your ethics approval or data protection agreement requires it.</span>
        </span>
        <span style={{ color: C.muted, fontSize: '0.8rem' }}>{open ? '▲' : '▼'}</span>
      </button>
      {open && (
        <div style={{ padding: '1rem 1.25rem 1.25rem', borderTop: `1px solid ${C.border}` }}>
          <div style={{ display: 'flex', gap: '1rem', flexWrap: 'wrap', fontSize: '0.82rem', marginBottom: '0.9rem' }}>
            {[['email', 'Email addresses'], ['phone', 'Phone numbers'], ['url', 'Web addresses']].map(([k, label]) => (
              <label key={k} style={{ display: 'flex', alignItems: 'center', gap: '0.35rem', cursor: 'pointer' }}>
                <input type="checkbox" checked={flags[k]} onChange={e => setFlags(f => ({ ...f, [k]: e.target.checked }))} /> {label}
              </label>
            ))}
          </div>
          <div style={{ fontSize: '0.78rem', fontWeight: 600, color: C.muted, textTransform: 'uppercase', letterSpacing: '0.06em', marginBottom: '0.4rem' }}>Names and places to replace</div>
          {rules.map((r, i) => (
            <div key={i} style={{ display: 'flex', gap: '0.5rem', marginBottom: '0.4rem', alignItems: 'center' }}>
              <input value={r.find} onChange={e => setRule(i, 'find', e.target.value)} placeholder="Real name or place" style={inp} />
              <span style={{ color: C.muted }}>→</span>
              <input value={r.replace} onChange={e => setRule(i, 'replace', e.target.value)} placeholder="Pseudonym, e.g. P01 or [CITY]" style={inp} />
              <button onClick={() => setRules(rs => rs.length > 1 ? rs.filter((_, j) => j !== i) : [{ find: '', replace: '' }])} style={{ background: 'transparent', border: `1px solid ${C.border}`, borderRadius: 6, padding: '0.3rem 0.55rem', cursor: 'pointer', color: C.muted }}>✕</button>
            </div>
          ))}
          <button onClick={() => setRules(rs => [...rs, { find: '', replace: '' }])} style={{ background: 'transparent', border: `1px dashed ${C.border}`, borderRadius: 6, padding: '0.3rem 0.75rem', cursor: 'pointer', color: C.muted, fontSize: '0.78rem', fontFamily: "'DM Sans',sans-serif", marginBottom: '0.9rem' }}>+ Add name</button>
          <p style={{ fontSize: '0.78rem', color: C.muted, margin: '0 0 0.75rem', lineHeight: 1.6 }}>
            Would change now: {preview.names} name{preview.names !== 1 ? 's' : ''}, {preview.email} email{preview.email !== 1 ? 's' : ''}, {preview.phone} phone number{preview.phone !== 1 ? 's' : ''}, {preview.url} web address{preview.url !== 1 ? 'es' : ''}. Matching is whole word and ignores capitals. Automatic detection cannot find every identifier, so read your transcripts before relying on it.
          </p>
          {pdfCount > 0 && <p style={{ fontSize: '0.78rem', color: '#92400e', background: '#fffbeb', border: '1px solid #f5d98b', borderRadius: 6, padding: '0.5rem 0.7rem', margin: '0 0 0.75rem', lineHeight: 1.5 }}>{pdfCount} PDF file{pdfCount !== 1 ? 's are' : ' is'} sent as uploaded and cannot be redacted here. Convert {pdfCount !== 1 ? 'them' : 'it'} to text first if it contains identifiers.</p>}
          {hasResults && <p style={{ fontSize: '0.78rem', color: '#92400e', background: '#fffbeb', border: '1px solid #f5d98b', borderRadius: 6, padding: '0.5rem 0.7rem', margin: '0 0 0.75rem', lineHeight: 1.5 }}>Analyses already exist and were produced from the original text. After de-identifying, run the analysis again so results and quotes match the new text.</p>}
          <div style={{ display: 'flex', gap: '0.5rem', flexWrap: 'wrap', alignItems: 'center' }}>
            <button onClick={() => { const r = onApply({ names: validRules, ...flags }); setDone(r); }} disabled={preview.names + preview.email + preview.phone + preview.url === 0 && !validRules.length} style={{ background: C.primary, color: '#fff', border: 'none', borderRadius: 7, padding: '0.5rem 1rem', fontSize: '0.82rem', cursor: 'pointer', fontFamily: "'DM Sans',sans-serif", opacity: (preview.names + preview.email + preview.phone + preview.url === 0 && !validRules.length) ? 0.5 : 1 }}>Apply to all participants</button>
            {keyCount > 0 && <button onClick={onDownloadKey} style={{ background: 'transparent', color: C.primary, border: `1px solid ${C.border}`, borderRadius: 7, padding: '0.5rem 1rem', fontSize: '0.82rem', cursor: 'pointer', fontFamily: "'DM Sans',sans-serif" }}>↓ Download pseudonym key ({keyCount})</button>}
          </div>
          {done && <p style={{ fontSize: '0.8rem', color: '#15803d', margin: '0.75rem 0 0', lineHeight: 1.6 }}>Done: {done.names} name{done.names !== 1 ? 's' : ''}, {done.email} email{done.email !== 1 ? 's' : ''}, {done.phone} phone number{done.phone !== 1 ? 's' : ''}, {done.url} web address{done.url !== 1 ? 'es' : ''} replaced, including in participant labels and file names.</p>}
          {keyCount > 0 && <p style={{ fontSize: '0.76rem', color: C.muted, margin: '0.5rem 0 0', lineHeight: 1.5 }}>The key links pseudonyms to real names. It is kept only in this browser session and is never written to the project file or the audit trail, so download it now and store it separately from your data.</p>}
        </div>
      )}
    </div>
  );
}

// ─── MAIN PLATFORM ────────────────────────────────────────────────────────────
export default function QualResearchPlatform() {
  // ── Core state
  const [activeTab, setActiveTab] = useState('setup');
  const [selectedCodebookId, setSelectedCodebookId] = useState('welton');
  const [customCodebook, setCustomCodebook] = useState({ text:'', fileName:'', themes:[], codes:[] });
  const [userAddedCodes, setUserAddedCodes] = useState([]);
  const [selectedMethodologies, setSelectedMethodologies] = useState(['thematic','ipa']);
  const [customFileLoading, setCustomFileLoading] = useState(false);
  // ── Codebook modal
  const [modalOpen, setModalOpen] = useState(false);
  const [modalCodebookId, setModalCodebookId] = useState(null);
  const [isParsing, setIsParsing] = useState(false);
  const [parseError, setParseError] = useState('');
  const [codeEdits, setCodeEdits] = useState({});
  const [codeDeletes, setCodeDeletes] = useState({});
  // ── Participants
  const [participants, setParticipants] = useState([{ id:'p1', label:'P01', files:[{ id:'f0', fileName:'', dataType:'Interview transcript', text:'', pdfB64:'' }] }]);
  const [bulkDragOver, setBulkDragOver] = useState(false);
  const [folderProcessing, setFolderProcessing] = useState(''); // '' | 'reading' | 'N files from M participants'
  const bulkUploadRef = useRef();
  const folderInputRef = useRef();
  // ── Analysis
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [progress, setProgress] = useState({ current:0, total:0, label:'' });
  const [results, setResults] = useState({});
  const [synthesis, setSynthesis] = useState('');
  const [activeResultTab, setActiveResultTab] = useState('');
  // ── Inter-rater
  const [structuredCoding, setStructuredCoding] = useState({});
  const [humanRatings, setHumanRatings] = useState({});
  const [kappaScores, setKappaScores] = useState({});
  const [extractingIR, setExtractingIR] = useState(false);
  // ── Memos
  const [memos, setMemos] = useState([]);
  const [pendingMemo, setPendingMemo] = useState(null); // pre-fills new memo form
  // ── Reflexivity prompts
  const [reflexivityPrompt, setReflexivityPrompt] = useState(null); // { message, attachment }
  // ── Negative cases
  const [negativeCases, setNegativeCases] = useState({});   // { [pid]: string }
  const [loadingNegCase, setLoadingNegCase] = useState({}); // { [pid]: boolean }
  // ── Segment-level coding
  const [codingSegments, setCodingSegments] = useState({});
  const [extractingSegs, setExtractingSegs] = useState({});
  const [participantView, setParticipantView] = useState({});
  // ── Project save / load
  const [projectName, setProjectName] = useState('');
  const projectFileRef = useRef();
  const [researcherName, setResearcherName] = useState('');
  const researcherRef = useRef('');
  researcherRef.current = researcherName;
  // ── Provenance and reliability statistics
  const [analysisMeta, setAnalysisMeta] = useState(null);     // model, settings and codebook version of the last analysis run
  const [kappaStatsMap, setKappaStatsMap] = useState({});     // { [pid|'pooled']: kappaStats result }
  const [blindMode, setBlindMode] = useState(true);           // hide AI codes while rating
  const [pseudonymKey, setPseudonymKey] = useState([]);       // session only, never persisted
  // ── Audit trail
  const [auditLog, setAuditLog] = useState([]);
  const addLog = useCallback((category, action, description, details={}) => {
    setAuditLog(prev => {
      const entry = { id:`L${Date.now()}_${Math.random().toString(36).slice(2,6)}`, timestamp:new Date().toISOString(), category, action, description, details, ...(researcherRef.current ? { researcher: researcherRef.current } : {}) };
      return [...prev.slice(-499), entry];
    });
  }, []);
  // ── Code discovery
  const [emergentSuggestions, setEmergentSuggestions] = useState({});
  const [loadingSuggestions,  setLoadingSuggestions]  = useState({});
  const [inductiveCodebook,   setInductiveCodebook]   = useState(null);
  const [generatingInductive, setGeneratingInductive] = useState(false);
  // ── Persistence
  const [storageReady, setStorageReady] = useState(false);
  const [saveStatus, setSaveStatus] = useState(''); // '' | 'saving' | 'saved'
  const [error, setError] = useState('');
  const customFileRef = useRef();
  const pFileRefs = useRef({});

  // ── PERSISTENCE: Load on mount
  useEffect(() => {
    const load = async () => {
      try {
        const keys = ['qrp_setup','qrp_custom_cb','qrp_code_overrides','qrp_participants','qrp_results','qrp_ir','qrp_memos','qrp_audit','qrp_coding','qrp_project'];
        const items = await Promise.allSettled(keys.map(k => window.storage.get(k)));
        const get = i => { try { const r=items[i]; return r.status==='fulfilled'&&r.value ? JSON.parse(r.value.value) : null; } catch { return null; } };
        const setup=get(0), cc=get(1), co=get(2), ps=get(3), res=get(4), ir=get(5), mm=get(6), al=get(7), cod=get(8), prj=get(9);
        if(setup){ if(setup.selectedCodebookId) setSelectedCodebookId(setup.selectedCodebookId); if(setup.selectedMethodologies) setSelectedMethodologies(setup.selectedMethodologies); }
        if(cc) setCustomCodebook(cc);
        if(co){ if(co.codeEdits) setCodeEdits(co.codeEdits); if(co.codeDeletes) setCodeDeletes(co.codeDeletes); if(co.userAddedCodes) setUserAddedCodes(co.userAddedCodes); }
        if(ps) setParticipants(ps);
        if(res){ if(res.results) setResults(res.results); if(res.synthesis) setSynthesis(res.synthesis); if(res.analysisMeta) setAnalysisMeta(res.analysisMeta); if(Object.keys(res.results||{}).length) setActiveResultTab(Object.keys(res.results)[0]); }
        if(ir){ if(ir.structuredCoding) setStructuredCoding(ir.structuredCoding); if(ir.humanRatings) setHumanRatings(ir.humanRatings); if(ir.kappaScores) setKappaScores(ir.kappaScores); if(ir.kappaStatsMap) setKappaStatsMap(ir.kappaStatsMap); }
        if(mm) setMemos(mm);
        if(al) setAuditLog(al);
        if(cod){ if(cod.codingSegments) setCodingSegments(cod.codingSegments); if(cod.negativeCases) setNegativeCases(cod.negativeCases); }
        if(prj){ if(prj.projectName) setProjectName(prj.projectName); if(prj.researcherName) setResearcherName(prj.researcherName); }
      } catch(e) { /* storage not available */ }
      setStorageReady(true);
      // Log session start after load
      setAuditLog(prev => [...prev, {
        id:`L${Date.now()}`, timestamp:new Date().toISOString(),
        category:'SESSION', action:'START', description:'Session opened', details:{}
      }]);
    };
    load();
  }, []);

  // ── PERSISTENCE: Save on change (debounced indicator)
  const saveToStorage = useCallback(async (key, value) => {
    if(!storageReady) return;
    try { setSaveStatus('saving'); await window.storage.set(key, JSON.stringify(value)); setSaveStatus('saved'); setTimeout(()=>setSaveStatus(''),2000); }
    catch(e) { /* storage unavailable */ }
  }, [storageReady]);

  useEffect(() => { if(storageReady) saveToStorage('qrp_setup',{selectedCodebookId,selectedMethodologies}); }, [selectedCodebookId,selectedMethodologies,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_custom_cb',customCodebook); }, [customCodebook,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_code_overrides',{codeEdits,codeDeletes,userAddedCodes}); }, [codeEdits,codeDeletes,userAddedCodes,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_participants', participants.map(p=>({...p, files:(p.files||[]).map(f=>({...f,pdfB64:undefined}))})));}, [participants,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_results',{results,synthesis,analysisMeta}); }, [results,synthesis,analysisMeta,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_ir',{structuredCoding,humanRatings,kappaScores,kappaStatsMap}); }, [structuredCoding,humanRatings,kappaScores,kappaStatsMap,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_coding',{codingSegments,negativeCases}); }, [codingSegments,negativeCases,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_project',{projectName,researcherName}); }, [projectName,researcherName,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_memos',memos); }, [memos,storageReady]);
  useEffect(() => { if(storageReady) saveToStorage('qrp_audit',auditLog.slice(-200)); }, [auditLog,storageReady]);

  // ── Derived
  const activeCB = selectedCodebookId==='custom'
    ? {id:'custom',name:'Custom Codebook',short:'Custom',description:'User-provided codebook',themes:customCodebook.themes,codes:customCodebook.codes}
    : CODEBOOKS.find(c=>c.id===selectedCodebookId)||CODEBOOKS[0];
  const modalCB = modalCodebookId==='custom'
    ? {id:'custom',name:'Custom Codebook',short:'Custom',description:'User-provided codebook',themes:customCodebook.themes,codes:customCodebook.codes}
    : CODEBOOKS.find(c=>c.id===modalCodebookId);
  const extraForCB = cbId => userAddedCodes.filter(c=>c._codebook===cbId);
  const openModal = cbId => { setModalCodebookId(cbId); setModalOpen(true); };
  const getResolvedCodes = (cbId, codes) => {
    const edits=codeEdits[cbId]||{}; const deleted=new Set(codeDeletes[cbId]||[]);
    return codes.filter(c=>!deleted.has(String(c.id))).map(c=>({...c,...(edits[String(c.id)]||{})}));
  };
  const hasResults = Object.keys(results).length>0;
  const validP = participants.filter(p=>(p.files||[]).some(f=>f.text?.trim()||f.pdfB64));

  // ── File reading utility (shared)
  const readFile = async file => {
    if (file.type==='application/pdf') {
      const pdfB64=await new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(r.result.split(',')[1]);r.onerror=rej;r.readAsDataURL(file);});
      return { text:'', pdfB64, fileName:file.name };
    }
    let text='';
    if(file.name.endsWith('.docx')){const buf=await file.arrayBuffer();const r=await mammoth.extractRawText({arrayBuffer:buf});text=r.value;}
    else if(file.name.match(/\.(xlsx|csv)$/i)){const buf=await file.arrayBuffer();const wb=XLSX.read(buf,{type:'array'});text=XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]]);}
    else{text=await file.text();}
    return { text, pdfB64:'', fileName:file.name };
  };

  // ── Bulk drop: N files → N participants
  const handleBulkDrop = async fileList => {
    const files = Array.from(fileList).filter(f=>f.name.match(/\.(docx|txt|pdf|csv|html?)$/i));
    if(!files.length) return;
    const newPs = [];
    for(let i=0;i<files.length;i++){
      try {
        const {text,pdfB64,fileName}=await readFile(files[i]);
        const label=fileName.replace(/\.[^.]+$/,'').replace(/[-_]/g,' ').trim();
        newPs.push({id:`p${Date.now()}_${i}`,label,files:[{id:'f0',fileName,dataType:'Interview transcript',text,pdfB64}]});
      } catch(e){ /* skip unreadable files */ }
    }
    if(!newPs.length) return;
    // If only one empty default participant exists, replace it; otherwise append
    setParticipants(prev=>{
      const isDefault=prev.length===1&&!(prev[0].files||[]).some(f=>f.text||f.pdfB64);
      return isDefault ? newPs : [...prev,...newPs];
    });
  };

  // ── Folder structure upload: root/participant-subfolder/files
  const processStructuredFiles = async (files) => {
    // files must have .webkitRelativePath or ._relativePath set
    const byParticipant = {};
    files.forEach(file => {
      const path = file.webkitRelativePath || file._relativePath || file.name;
      const parts = path.split('/').filter(Boolean);
      // Expect at least root/participant/filename (depth >= 3)
      // or root/filename (depth 2) treated as single-participant bulk
      const participantKey = parts.length >= 3 ? parts[1] : parts[0];
      if (!byParticipant[participantKey]) byParticipant[participantKey] = [];
      byParticipant[participantKey].push(file);
    });

    const participantNames = Object.keys(byParticipant);
    const isSingleFolder = participantNames.length === 1 && files[0]?.webkitRelativePath?.split('/').length < 3;
    setFolderProcessing(`Reading ${files.length} files across ${participantNames.length} participant${participantNames.length !== 1 ? 's' : ''}…`);

    const newPs = [];
    for (const [pName, pFiles] of Object.entries(byParticipant)) {
      const supported = pFiles.filter(f => f.name.match(/\.(docx|txt|pdf|csv|xlsx|html?)$/i) && !f.name.startsWith('.'));
      const skipped = pFiles.filter(f => f.name.match(/\.(mp3|mp4|wav|m4a|aac|mov|avi)/i));
      const processedFiles = [];
      for (const file of supported) {
        try {
          const { text, pdfB64, fileName } = await readFile(file);
          processedFiles.push({ id:`f${Date.now()}_${Math.random().toString(36).slice(2)}`, fileName:file.name, dataType:guessDataType(file.name), text, pdfB64 });
        } catch(e) {}
      }
      if (processedFiles.length > 0) {
        newPs.push({ id:`p${Date.now()}_${pName}`, label:pName, files:processedFiles, _skipped:skipped.length });
      }
    }

    if (newPs.length > 0) {
      setParticipants(prev => {
        const isDefault = prev.length === 1 && !(prev[0].files||[]).some(f=>f.text||f.pdfB64);
        return isDefault ? newPs : [...prev, ...newPs];
      });
    }
    setFolderProcessing('');
  };

  // ── Handle webkitdirectory input (folder picker button)
  const handleFolderInput = async (fileList) => {
    const files = Array.from(fileList);
    if (!files.length) return;
    await processStructuredFiles(files);
  };

  // ── Read all files recursively from a DataTransferEntry (drag-and-drop folder)
  const getAllFilesFromEntry = async (entry, basePath = '') => {
    if (entry.isFile) {
      return new Promise(res => entry.file(file => {
        file._relativePath = basePath + '/' + entry.name;
        res([file]);
      }, () => res([])));
    }
    if (entry.isDirectory) {
      const reader = entry.createReader();
      const entries = await new Promise(res => {
        const all = []; const read = () => reader.readEntries(batch => { if (!batch.length) res(all); else { all.push(...batch); read(); } }); read();
      });
      const nested = await Promise.all(entries.map(e => getAllFilesFromEntry(e, basePath + '/' + entry.name)));
      return nested.flat();
    }
    return [];
  };


  const addFileToParticipant = async (pid, file) => {
    try {
      const {text,pdfB64,fileName}=await readFile(file);
      const newFile={id:`f${Date.now()}`,fileName,dataType:'Interview transcript',text,pdfB64};
      setParticipants(p=>p.map(x=>x.id===pid?{...x,files:[...(x.files||[]),newFile]}:x));
    } catch(e){setError('Could not read file: '+e.message);}
  };

  // ── Update a specific file within a participant
  const updateParticipantFile=(pid,fid,fields)=>setParticipants(p=>p.map(x=>x.id===pid?{...x,files:(x.files||[]).map(f=>f.id===fid?{...f,...fields}:f)}:x));

  // ── Remove a specific file from a participant
  const removeParticipantFile=(pid,fid)=>setParticipants(p=>p.map(x=>x.id===pid?{...x,files:(x.files||[]).filter(f=>f.id!==fid)}:x));


  // ── Custom codebook file handler
  const handleCustomFile = async file => {
    if(!file) return;
    setCustomFileLoading(true); setError('');
    try {
      let text='';
      if(file.name.endsWith('.docx')){const buf=await file.arrayBuffer();const r=await mammoth.extractRawText({arrayBuffer:buf});text=r.value;}
      else if(file.name.match(/\.(xlsx|xls|csv)$/i)){const buf=await file.arrayBuffer();const wb=XLSX.read(buf,{type:'array'});text=XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]]);}
      else if(file.name.match(/\.html?$/i)){const raw=await file.text();text=extractTextFromHTML(raw);}
      else{text=await file.text();}
      setCustomCodebook(p=>({...p,text,fileName:file.name,themes:[],codes:[]}));
    } catch(e){setError('Could not read file: '+e.message);}
    setCustomFileLoading(false);
  };


  const aiParseCustom = async () => {
    if(!customCodebook.text) return;
    setIsParsing(true); setParseError('');
    try {
      const raw = await callAnthropic({maxTokens:8000,messages:[{role:'user',content:`Parse this qualitative research codebook. Return ONLY valid JSON starting with { and ending with }:\n{"themes":[{"id":"t1","name":"Theme name","color":"#1A5C9E","bg":"#D4E8F9"}],"codes":[{"id":"1","theme":"t1","name":"Code name","def":"1-2 sentence definition.","example":"Brief example quote if present, else empty string.","include":"Include criteria if present (1-2 sentences), else empty string.","exclude":"Exclude criteria if present (1-2 sentences), else empty string.","theory":"Theoretical reference if present, else empty string."}]}\nCRITICAL: Include EVERY code. Keep each field to 1-2 sentences. Output JSON only.\n\nCodebook:\n${customCodebook.text}`}]});
      const parsed = parseJSONResilient(raw);
      if(!(parsed.codes||[]).length) throw new Error('No codes found. Check your file contains named codes with definitions.');
      setCustomCodebook(p=>({...p,themes:parsed.themes||[],codes:parsed.codes||[]}));setParseError('');
    } catch(e){setParseError(e.message);}
    setIsParsing(false);
  };

  const downloadCB = cbId => {
    const cb=cbId==='custom'?activeCB:CODEBOOKS.find(c=>c.id===cbId);if(!cb) return;
    const html=generateCodebookHTML(cb,extraForCB(cbId));
    const blob=new Blob([html],{type:'text/html'});const url=URL.createObjectURL(blob);
    const a=document.createElement('a');a.href=url;a.download=`${cb.id||'codebook'}.html`;a.click();
  };

  const addCode = code => { const cbId=modalCodebookId||selectedCodebookId; setUserAddedCodes(p=>[...p,{...code,_codebook:cbId}]); addLog('CODEBOOK','ADD_CODE',`Code added: "${code.name}"`,{theme:code.theme,codebook:cbId}); };

  const editCode = (cbId,codeId,fields) => {
    if(cbId==='custom'){setCustomCodebook(p=>({...p,codes:p.codes.map(c=>String(c.id)===String(codeId)?{...c,...fields}:c)}));}
    else{setCodeEdits(p=>({...p,[cbId]:{...(p[cbId]||{}),[String(codeId)]:{...(p[cbId]?.[String(codeId)]||{}),...fields}}}));}
    setUserAddedCodes(p=>p.map(c=>String(c.id)===String(codeId)&&c._codebook===cbId?{...c,...fields}:c));
    addLog('CODEBOOK','EDIT_CODE',`Code edited: "${fields.name||codeId}"`,{fields:Object.keys(fields).join(', '),codebook:cbId});
  };

  const deleteCode = (cbId,codeId) => {
    if(cbId==='custom'){setCustomCodebook(p=>({...p,codes:p.codes.filter(c=>String(c.id)!==String(codeId))}));}
    else{setCodeDeletes(p=>({...p,[cbId]:[...(p[cbId]||[]),String(codeId)]}));}
    setUserAddedCodes(p=>p.filter(c=>!(String(c.id)===String(codeId)&&c._codebook===cbId)));
    addLog('CODEBOOK','DELETE_CODE',`Code deleted: [${codeId}]`,{codebook:cbId});
  };

  // ── Memo handlers
  const addMemo  = form => { setMemos(p=>[...p,{...form,id:`m_${Date.now()}`,createdAt:new Date().toISOString(),updatedAt:new Date().toISOString()}]); addLog('MEMO','CREATE',`Memo created: "${form.title}"`,{type:form.type,attachment:form.attachment?.label||'Session'}); };
  const editMemo = (id,form) => { setMemos(p=>p.map(m=>m.id===id?{...m,...form,updatedAt:new Date().toISOString()}:m)); addLog('MEMO','EDIT',`Memo edited: "${form.title}"`,{type:form.type}); };
  const deleteMemo = id => { const m=memos.find(x=>x.id===id); setMemos(p=>p.filter(x=>x.id!==id)); addLog('MEMO','DELETE',`Memo deleted: "${m?.title||id}"`); };

  // ── Analysis
  const getParticipantText = p => {
    const files=(p.files||[]).filter(f=>f.text?.trim()||f.pdfB64);
    if(files.length===0) return '';
    if(files.length===1) return files[0].text||'';
    return files.map((f,i)=>`[Source ${i+1}: ${f.fileName||f.dataType}]\n${f.text||'[PDF file]'}`).join('\n\n---\n\n');
  };

  const buildMessages = (p,cbText,methodText) => {
    const files=(p.files||[]).filter(f=>f.text?.trim()||f.pdfB64);
    const dataTypes=[...new Set(files.map(f=>f.dataType))].join(', ');
    const sourceNote=files.length>1?`\nSOURCES: ${files.length} files (${files.map(f=>f.fileName||f.dataType).join(', ')})`:'';
    const dataText=getParticipantText(p);
    const prompt=`${cbText}\n\nDATA TYPE: ${dataTypes}\nPARTICIPANT: ${p.label}${sourceNote}\n\nPerform the following analyses:\n\n${methodText}\n\n## Code Application Summary\nList each code observed with direct quote and brief rationale: **[CODE NAME]** → *"quote"* → rationale.\n\n--- DATA ---\n${dataText}\n--- END ---`;
    const pdfFiles=files.filter(f=>f.pdfB64);
    if(pdfFiles.length>0){
      return [{role:'user',content:[...pdfFiles.map(f=>({type:'document',source:{type:'base64',media_type:'application/pdf',data:f.pdfB64}})),{type:'text',text:prompt}]}];
    }
    return [{role:'user',content:prompt}];
  };

  const callAPI = (messages, system, maxTokens=4000) => callAnthropic({ messages, system, maxTokens });

  const runAnalysis = async (opts) => {
    const onlyMissing = !!(opts && opts.onlyMissing === true);
    const targets = onlyMissing ? validP.filter(p=>!results[p.id]) : validP;
    if(!targets.length||!selectedMethodologies.length) return;
    setIsAnalyzing(true);setError('');
    if(!onlyMissing){setResults({});setSynthesis('');setStructuredCoding({});setHumanRatings({});setKappaScores({});}
    const total=targets.length+1;setProgress({current:0,total,label:'Starting…'});setActiveTab('results');
    const sys=`You are an expert qualitative research analyst. Work with rigour, quote directly from data, use markdown headers (## ###) for structure.`;
    const cbText=selectedCodebookId==='custom'?`CODEBOOK:\n${customCodebook.text}`:codebookToPrompt(activeCB,extraForCB(selectedCodebookId));
    const methodText=methodologyPrompt(selectedMethodologies);
    const newResults=onlyMissing?{...results}:{};
    const failures=[];
    let stopReason='';
    setAnalysisMeta({
      tool:TOOL_VERSION, model:modelsInUse().join('; '), promptVersion:PROMPT_VERSION, runAt:new Date().toISOString(),
      codebookName: selectedCodebookId==='custom' ? (customCodebook.fileName||'Custom codebook') : (activeCB?.name||activeCB?.short||selectedCodebookId),
      codebookCodeCount: selectedCodebookId==='custom' ? (customCodebook.codes||[]).length : (activeCB?.codes||[]).length + (extraForCB(selectedCodebookId)||[]).length,
      codebookHash: hashString(cbText),
      methodologies:[...selectedMethodologies], participantCount:validP.length,
      analysisTemperature:'API default', extractionTemperature:EXTRACTION_TEMPERATURE,
      researcher: researcherName||null,
    });
    // Analyse each participant; a failure on one preserves the others
    for(let i=0;i<targets.length;i++){
      const p=targets[i];
      setProgress({current:i+1,total,label:`Analysing ${p.label}… (${i+1}/${targets.length})`});
      try {
        newResults[p.id]=await callAPI(buildMessages(p,cbText,methodText),sys);
        setResults({...newResults});
        if(!activeResultTab||Object.keys(newResults).length===1)setActiveResultTab(p.id);
        addLog('ANALYSIS','RUN',`Analysis completed for ${p.label}`,{participant:p.label,methodologies:selectedMethodologies.join(', '),codebook:activeCB?.short||'custom',sources:(p.files||[]).filter(f=>f.text||f.pdfB64).length});
      } catch(e) {
        failures.push({label:p.label,error:e.message});
        addLog('ANALYSIS','FAILED',`Analysis failed for ${p.label}: ${e.message}`,{participant:p.label,error:e.message});
        // A bad key or an exhausted quota will fail every remaining participant the same way, so stop here.
        if(/quota|API key|authenticat|not found for your key|No API key/i.test(e.message)){ stopReason=e.message; break; }
      }
    }
    setAnalysisMeta(m=>m?{...m,model:modelsInUse().join('; ')}:m);
    // Synthesis only if at least 2 participants succeeded
    const ok=validP.filter(p=>newResults[p.id]);
    if(ok.length>=2){
      try {
        setProgress({current:total,total,label:'Synthesising…'});
        const summaries=ok.map(p=>`## ${p.label}\n${(newResults[p.id]||'').slice(0,1200)}…`).join('\n\n---\n\n');
        const synth=await callAPI([{role:'user',content:`${cbText}\n\n## Cross-Participant Thematic Synthesis\nConvergences, divergences, outliers across participants.\n\n## Pattern Summary by Code\nMost frequent codes across participants.\n\n## Key Insights and Implications\nMost important findings and research implications.\n\n---\n${summaries}`}],sys);
        setSynthesis(synth);
        addLog('ANALYSIS','SYNTHESIS',`Cross-participant synthesis completed for ${ok.length} participant${ok.length!==1?'s':''}`,{participants:ok.map(p=>p.label).join(', '),methodologies:selectedMethodologies.join(', ')});
      } catch(e) {
        addLog('ANALYSIS','FAILED',`Synthesis failed: ${e.message}`,{error:e.message});
      }
    }
    // Report outcome
    if(failures.length){
      const first=String(failures[0].error).replace(/\.$/,'');
      setError(stopReason
        ? `Analysis stopped early: ${first}. Results so far are kept. Fix the problem, then use "Analyse remaining" on the Participants tab to continue without redoing finished participants.`
        : `Completed with ${failures.length} failure${failures.length!==1?'s':''} (${failures.map(f=>f.label).join(', ')}). First error: ${first}. Finished analyses are kept: use "Analyse remaining" on the Participants tab to try the others again.`);
    }
    if(ok.length){
      setReflexivityPrompt({
        message: `Analysis complete for ${ok.length} participant${ok.length!==1?'s':''}. What patterns surprised you? Any assumptions worth flagging before you interpret further?`,
        attachment: { type:'session', id:'session', label:'Overall Session / Project' }
      });
    }
    setIsAnalyzing(false);setProgress({current:0,total:0,label:''});
  };

  const extractStructuredCodes = async () => {
    const vp=participants.filter(p=>results[p.id]);if(!vp.length) return;
    setExtractingIR(true);setError('');
    const cbText=selectedCodebookId==='custom'?customCodebook.text:codebookToPrompt(activeCB,extraForCB(selectedCodebookId));
    const ns={};
    try {
      for(const p of vp){
        try {
          const raw = await callAnthropic({maxTokens:2000,temperature:EXTRACTION_TEMPERATURE,messages:[{role:'user',content:`${cbText}\n\nDATA:\n${getParticipantText(p)}\n\nReturn ONLY a JSON array (no fences):\n[{"segment":"exact quote","codeId":"id","codeName":"name","rationale":"brief"},...]\n8-15 segments.`}]});
          ns[p.id] = parseJSONResilient(raw);
        } catch { ns[p.id] = []; }
      }
      setStructuredCoding(ns);const ir={};vp.forEach(p=>{ir[p.id]={};});setHumanRatings(ir);setActiveTab('interrater');
    } catch(e){setError('Extraction error: '+e.message);}
    setExtractingIR(false);
  };

  // Codes available for rating, and a name lookup that also knows codes seen in the AI extraction.
  const irCodes = (activeCB?.codes||[]).concat(extraForCB(selectedCodebookId)||[]);
  const irNameOf = id => {
    const c = irCodes.find(x=>String(x.id)===String(id));
    if (c) return c.name;
    for (const pid of Object.keys(structuredCoding)) { const m=(structuredCoding[pid]||[]).find(x=>String(x.codeId)===String(id)); if (m) return m.codeName; }
    return String(id);
  };
  // Only segments the researcher has actually rated enter the calculation.
  const ratedPairs = pid => {
    const segs=structuredCoding[pid]||[]; const ratings=humanRatings[pid]||{};
    const ai=[], hm=[];
    segs.forEach((sg,i)=>{ const r=ratings[i]; if (r!==undefined && r!=='') { ai.push(String(sg.codeId)); hm.push(String(r)); } });
    return { ai, hm, total: segs.length };
  };
  const calcKappa = pid => {
    const pLabel=participants.find(x=>x.id===pid)?.label||pid;
    const { ai, hm, total } = ratedPairs(pid);
    if (!ai.length) { setError(`Rate at least one segment for ${pLabel} before calculating κ.`); return; }
    setError('');
    const st = kappaStats(ai, hm);
    setKappaScores(p=>({...p,[pid]:st.kappa}));
    setKappaStatsMap(p=>({...p,[pid]:{...st,total}}));
    const ki=kappaLabel(st.kappa);
    addLog('INTERRATER','KAPPA',`κ = ${st.kappa.toFixed(3)} for ${pLabel} (${ki.label}), ${st.n} of ${total} segments rated`,{participant:pLabel,kappa:Number(st.kappa.toFixed(3)),ci_low:Number(st.ciLow.toFixed(3)),ci_high:Number(st.ciHigh.toFixed(3)),percent_agreement:Number((st.po*100).toFixed(1)),segments_rated:st.n,segments_total:total,blind_rating:blindMode});
  };
  const calcPooledKappa = () => {
    const allAi=[], allHm=[]; const perP={}; let totalSegs=0;
    participants.filter(p=>structuredCoding[p.id]).forEach(p=>{
      const { ai, hm, total } = ratedPairs(p.id); totalSegs+=total;
      if (ai.length) { const st=kappaStats(ai,hm); perP[p.id]={...st,total}; allAi.push(...ai); allHm.push(...hm); }
    });
    if (!allAi.length) { setError('Rate at least one segment before calculating κ.'); return; }
    setError('');
    const pooled = { ...kappaStats(allAi, allHm), total: totalSegs };
    setKappaStatsMap(p=>({...p,...perP,pooled}));
    setKappaScores(p=>{ const n={...p}; Object.keys(perP).forEach(id=>{n[id]=perP[id].kappa;}); return n; });
    addLog('INTERRATER','KAPPA_POOLED',`Pooled κ = ${pooled.kappa.toFixed(3)} (${kappaLabel(pooled.kappa).label}) over ${pooled.n} rated segments from ${Object.keys(perP).length} participants`,{kappa:Number(pooled.kappa.toFixed(3)),ci_low:Number(pooled.ciLow.toFixed(3)),ci_high:Number(pooled.ciHigh.toFixed(3)),percent_agreement:Number((pooled.po*100).toFixed(1)),segments_rated:pooled.n,segments_total:totalSegs,blind_rating:blindMode});
  };

  // ── Negative case flagging
  const extractNegativeCases = async pid => {
    setLoadingNegCase(p=>({...p,[pid]:true}));
    const p = participants.find(x=>x.id===pid);
    const cbText = selectedCodebookId==='custom' ? `CODEBOOK:\n${customCodebook.text}` : codebookToPrompt(activeCB,extraForCB(selectedCodebookId));
    try {
      const text = await callAnthropic({maxTokens:1500,system:'You are an expert qualitative analyst specialising in rigorous negative case analysis.',messages:[{role:'user',content:`${cbText}\n\nDATA — ${p.label}:\n${getParticipantText(p)}\n\nIdentify 3–6 NEGATIVE CASES or DEVIANT SEGMENTS — data segments that:\n- Do not fit cleanly into any existing code\n- Contradict or complicate prevailing patterns\n- Are surprising, ambiguous, or theoretically challenging\n- Represent exceptions to what the codebook would predict\n\nFor each: quote the segment directly, explain why it resists coding, and suggest what it might mean theoretically. Number each case clearly.`}]});
      setNegativeCases(p=>({...p,[pid]:text}));
      addLog('CODING','NEGATIVE_CASES',`Negative cases flagged for ${p.label}`,{participant:p.label});
    } catch(e) { setError('Negative case extraction failed: '+e.message); }
    setLoadingNegCase(p=>({...p,[pid]:false}));
  };

  // ── Extract coding segments for a participant (AI first pass)
  const extractCodingSegs = async pid => {
    setExtractingSegs(p=>({...p,[pid]:true}));
    const p = participants.find(x=>x.id===pid);
    const text = getParticipantText(p);
    const cbText = selectedCodebookId==='custom' ? `CODEBOOK:\n${customCodebook.text}` : codebookToPrompt(activeCB, extraForCB(selectedCodebookId));
    try {
      const raw = await callAnthropic({maxTokens:3500,temperature:EXTRACTION_TEMPERATURE,messages:[{role:'user',content:`${cbText}\n\nDATA — ${p.label}:\n${text}\n\nExtract 12–20 meaningful coded segments. Return ONLY a JSON array:\n[{"text":"exact verbatim quote","codeId":"id","codeName":"name","themeId":"theme id","themeName":"theme name","rationale":"1 sentence","confidence":0.85,"confidenceReason":"direct match / inferential / ambiguous"  }]\n\nConfidence: 0.9-1.0 direct unambiguous · 0.7-0.9 clear with minor ambiguity · 0.5-0.7 plausible but could fit other codes · 0.3-0.5 inferential stretch · 0.0-0.3 very uncertain`}]});
      const parsed = parseJSONResilient(raw);
      if(!Array.isArray(parsed)) throw new Error('Expected a list of segments');
      const segs = locateSegments(text, parsed.map((s,i)=>({
        id:`seg_${pid}_${i}_${Date.now()}`,
        text:s.text||'',
        codes:[{codeId:String(s.codeId),codeName:s.codeName,themeId:s.themeId,themeName:s.themeName}],
        rationale:s.rationale,
        confidence: typeof s.confidence==='number' ? Math.min(1,Math.max(0,s.confidence)) : 0.75,
        confidenceReason: s.confidenceReason||'',
        addedBy:'ai',confirmed:false,rejected:false,memo:'',start:-1,end:-1
      })));
      setCodingSegments(prev=>({...prev,[pid]:segs}));
      setParticipantView(prev=>({...prev,[pid]:'coding'}));
      // Audit log
      const highConf = segs.filter(s=>s.confidence>=CONF_HIGH).length;
      const lowConf  = segs.filter(s=>s.confidence<CONF_MED).length;
      const verifiedN = segs.filter(s=>s.verified).length;
      addLog('CODING','EXTRACT',`AI extracted ${segs.length} segments for ${p.label}: ${verifiedN} quotes verified in the transcript, ${highConf} high confidence, ${lowConf} low confidence`,{participant:p.label,total:segs.length,quotes_verified:verifiedN,quotes_not_found:segs.length-verifiedN,high_confidence:highConf,moderate_confidence:segs.length-highConf-lowConf,low_confidence:lowConf,codebook:activeCB?.short||'custom',model:modelsInUse().join('; '),temperature:usesDefaultSampling(modelsInUse().join('; '))?'provider default':EXTRACTION_TEMPERATURE});
    } catch(e) { setError('Segment extraction failed: '+e.message); }
    setExtractingSegs(p=>({...p,[pid]:false}));
  };

  const addManualSeg = (pid, seg) => {
    setCodingSegments(p=>({...p,[pid]:[...(p[pid]||[]),seg]}));
    const pLabel = participants.find(x=>x.id===pid)?.label||pid;
    addLog('CODING','MANUAL_ADD',`Manual segment added for ${pLabel}: "${seg.text?.slice(0,50)}…"`,{participant:pLabel,code:seg.codes?.[0]?.codeName,confidence:'human'});
  };
  const updateSeg = (pid, id, changes) => {
    setCodingSegments(p=>({...p,[pid]:(p[pid]||[]).map(s=>s.id===id?{...s,...changes}:s)}));
    const pLabel=participants.find(x=>x.id===pid)?.label||pid;
    const seg=(codingSegments[pid]||[]).find(s=>s.id===id);
    if(changes.confirmed) addLog('CODING','CONFIRM',`Segment confirmed for ${pLabel}: "${seg?.text?.slice(0,50)}…"`,{participant:pLabel,code:seg?.codes?.[0]?.codeName,confidence:seg?.confidence});
    if(changes.rejected)  addLog('CODING','REJECT', `Segment rejected for ${pLabel}: "${seg?.text?.slice(0,50)}…"`,{participant:pLabel,code:seg?.codes?.[0]?.codeName,reason:'researcher disagreement'});
  };
  const removeSeg = (pid, id) => {
    const seg=(codingSegments[pid]||[]).find(s=>s.id===id);
    setCodingSegments(p=>({...p,[pid]:(p[pid]||[]).filter(s=>s.id!==id)}));
    const pLabel=participants.find(x=>x.id===pid)?.label||pid;
    addLog('CODING','REMOVE',`Segment removed for ${pLabel}`,{participant:pLabel,code:seg?.codes?.[0]?.codeName});
  };


  // ── CODE DISCOVERY ────────────────────────────────────────────────────────
  // Suggest emergent codes for one participant ('pid') or cross-participant ('cross')
  const suggestEmergentCodes = async key => {
    setLoadingSuggestions(p=>({...p,[key]:true}));
    const cbText = selectedCodebookId==='custom'
      ? `CODEBOOK:\n${customCodebook.text}`
      : codebookToPrompt(activeCB, extraForCB(selectedCodebookId));
    const isCross = key==='cross';
    const dataText = isCross
      ? validP.map(p=>`## ${p.label}\n${getParticipantText(p)}`).join('\n\n---\n\n')
      : getParticipantText(participants.find(x=>x.id===key));
    const context = isCross
      ? `cross-participant data from ${validP.length} participants`
      : `data from participant ${participants.find(x=>x.id===key)?.label}`;
    try {
      const raw = await callAnthropic({maxTokens:2500,system:'You are an expert qualitative researcher skilled in abductive analysis and emergent theme identification.',messages:[{role:'user',content:`${cbText}\n\nHere is ${context}:\n${dataText.slice(0,8000)}\n\nIdentify 4–8 patterns, concepts, or themes that appear meaningfully in this data but are NOT captured by the existing codebook. These should be genuinely emergent — patterns the current framework misses.\n\nReturn ONLY a JSON array:\n[{"name":"Code name (3-5 words)","definition":"What this captures (1-2 sentences)","example":"Exact verbatim quote illustrating this code","suggestedThemeId":"closest existing theme id or null","suggestedThemeName":"closest existing theme name or new theme name","rationale":"Why this pattern matters for the research (1 sentence)"}]`}]});
      const suggestions = parseJSONResilient(raw);
      if(!Array.isArray(suggestions)||!suggestions.length) throw new Error('No emergent patterns identified');
      setEmergentSuggestions(p=>({...p,[key]:suggestions}));
      const pLabel = isCross ? 'cross-participant' : participants.find(x=>x.id===key)?.label;
      addLog('CODEBOOK','SUGGEST',`${suggestions.length} emergent codes suggested for ${pLabel}`,{key,count:suggestions.length,names:suggestions.map(s=>s.name).join(', ')});
    } catch(e) { setError('Could not generate suggestions: '+e.message); }
    setLoadingSuggestions(p=>({...p,[key]:false}));
  };

  // Add a suggestion to the active codebook
  const addSuggestedCode = (suggestion) => {
    const theme = activeCB?.themes?.find(t=>t.id===suggestion.suggestedThemeId) || activeCB?.themes?.[0];
    const newCode = {
      id: `ec_${Date.now()}`,
      name: suggestion.name,
      def: suggestion.definition,
      example: suggestion.example||'',
      theme: theme?.id || activeCB?.themes?.[0]?.id || 't1',
      _codebook: selectedCodebookId,
      _emergent: true,
    };
    setUserAddedCodes(p=>[...p,newCode]);
    addLog('CODEBOOK','ADD_EMERGENT',`Emergent code added: "${suggestion.name}"`,{theme:theme?.name,definition:suggestion.definition});
  };

  // Dismiss one suggestion from a panel
  const dismissSuggestion = (key, idx) => {
    setEmergentSuggestions(p=>({...p,[key]:(p[key]||[]).filter((_,i)=>i!==idx)}));
  };

  // Generate a full inductive codebook from all participant data
  const generateInductiveCodebook = async () => {
    setGeneratingInductive(true);
    const allData = validP.map(p=>`## Participant: ${p.label}\n${getParticipantText(p)}`).join('\n\n---\n\n');
    const methods = selectedMethodologies.map(id=>METHODOLOGIES.find(m=>m.id===id)?.name).join(', ');
    try {
      const raw = await callAnthropic({maxTokens:4000,system:'You are an expert qualitative researcher performing grounded theory open coding and axial coding to generate an inductive codebook.',messages:[{role:'user',content:`You are generating an inductive codebook from qualitative research data. The researcher is studying leadership, serious leisure, recovery, and AI-driven organisational transformation using these methodologies: ${methods}.\n\nParticipant data:\n${allData.slice(0,10000)}\n\nPerform open coding followed by axial coding to identify themes and codes that emerge purely from the data.\n\nReturn ONLY valid JSON:\n{"title":"Inductive Codebook — [brief study description]","themes":[{"id":"t1","name":"Theme name","description":"1-2 sentence theme description","color":"#1A5C9E","bg":"#D4E8F9"}],"codes":[{"id":"1","theme":"t1","name":"Code name","def":"1-2 sentence definition","example":"exact quote from data","frequency":"high|medium|low"}]}\n\nGenerate 5-7 themes with 4-7 codes each. Choose distinct, meaningful colors per theme. All codes must cite exact quotes from the data.`}]});
      const cb = parseJSONResilient(raw);
      if(!(cb.codes||[]).length) throw new Error('No codes were generated — try again');
      setInductiveCodebook(cb);
      addLog('CODEBOOK','INDUCTIVE',`Inductive codebook generated: "${cb.title}"`,{themes:cb.themes?.length,codes:cb.codes?.length,participants:validP.length});
    } catch(e) { setError('Could not generate inductive codebook: '+e.message); }
    setGeneratingInductive(false);
  };

  // Save inductive codebook as the active custom codebook
  const useInductiveAsActive = (cb) => {
    const formatted = codebookToPrompt({...cb, themes:cb.themes||[], codes:cb.codes||[], description:cb.title, name:cb.title, short:cb.title?.slice(0,20)});
    setCustomCodebook({text:formatted, fileName:'inductive-codebook.txt', themes:cb.themes||[], codes:cb.codes||[]});
    setSelectedCodebookId('custom');
    setInductiveCodebook(null);
    addLog('CODEBOOK','USE_INDUCTIVE',`Inductive codebook adopted as active: "${cb.title}"`,{themes:cb.themes?.length,codes:cb.codes?.length});
  };

  // Download inductive codebook as HTML
  const downloadInductiveHTML = (cb) => {
    const html=`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${cb.title}</title><style>body{font-family:Georgia,serif;max-width:800px;margin:2rem auto;color:#1c1c1c;line-height:1.6}h1{color:#1a3a2e}h2{color:#4A3DAF;border-bottom:2px solid #ede9fe;padding-bottom:4px}h3{color:#374151}.code{border-left:3px solid #c4b5fd;padding:8px 12px;margin:8px 0;background:#f5f3ff}.def{font-style:italic}.quote{color:#6b6b6b;font-size:0.9em}</style></head><body><h1>${cb.title}</h1><p>Generated by QRP · ${new Date().toLocaleDateString('en-GB')}</p>${(cb.themes||[]).map(t=>`<h2>${t.name}</h2><p>${t.description||''}</p>${(cb.codes||[]).filter(c=>c.theme===t.id).map(c=>`<div class="code"><h3>${c.name} <small style="color:#9b9b9b;font-weight:400">[${c.frequency||''}]</small></h3><p class="def">${c.def}</p>${c.example?`<p class="quote">"${c.example}"</p>`:''}</div>`).join('')}`).join('')}</body></html>`;
    const blob=new Blob([html],{type:'text/html'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='inductive-codebook.html';a.click();URL.revokeObjectURL(url);
  };

  // ── CSV / Excel export
  const exportCSV = () => {
    const wb = XLSX.utils.book_new();

    // Sheet 1: AI-coded segments with confidence
    const segRows = [['Participant','Source Files','Segment (Quote)','Code ID','Code Name','Confidence','Confidence Level','Confidence Reason','Rationale','Added By','Confirmed','Quote Check','Methodologies','Export Date']];
    participants.forEach(p=>{
      (codingSegments[p.id]||[]).filter(s=>!s.rejected).forEach(s=>{
        const conf = s.confidence??1;
        segRows.push([p.label,(p.files||[]).map(f=>f.fileName).filter(Boolean).join('; '),s.text,s.codes?.[0]?.codeId||'',s.codes?.[0]?.codeName||'',conf,confLabel(conf),s.confidenceReason||'',s.rationale||'',s.addedBy==='human'?'Human':'AI',s.confirmed?'Yes':'Pending',s.verified===false?'Not verified':'Verified',selectedMethodologies.map(id=>METHODOLOGIES.find(m=>m.id===id)?.abbr).join(', '),new Date().toLocaleDateString('en-GB')]);
      });
    });
    if(segRows.length>1) XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(segRows),'Coded Segments');

    // Sheet 2: Memos
    const memoRows = [['Title','Type','Attached To','Date Created','Content']];
    memos.forEach(m=>memoRows.push([m.title,m.type,m.attachment?.label||'Session',new Date(m.createdAt).toLocaleDateString('en-GB'),m.content]));
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(memoRows),'Memos');

    // Sheet 3: Participant overview
    const pRows = [['Participant','Sources','Data Types','Total Chars','Has Analysis','κ Score','High Conf Segs','Low Conf Segs','Methodologies']];
    participants.forEach(p=>{
      const files=(p.files||[]).filter(f=>f.text||f.pdfB64);
      const k=kappaScores[p.id];
      const segs=(codingSegments[p.id]||[]).filter(s=>!s.rejected);
      pRows.push([p.label,files.length,[...new Set(files.map(f=>f.dataType))].join('; '),files.reduce((s,f)=>s+(f.text?.length||0),0),results[p.id]?'Yes':'No',k!=null?Number(k.toFixed(3)):'Not calculated',segs.filter(s=>(s.confidence??1)>=CONF_HIGH).length,segs.filter(s=>(s.confidence??1)<CONF_MED).length,selectedMethodologies.map(id=>METHODOLOGIES.find(m=>m.id===id)?.name).join('; ')]);
    });
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(pRows),'Participant Overview');

    // Sheet 4: Negative cases
    const ncKeys=Object.keys(negativeCases);
    if(ncKeys.length>0){const ncRows=[['Participant','Negative Cases']];ncKeys.forEach(pid=>{const p=participants.find(x=>x.id===pid);ncRows.push([p?.label||pid,negativeCases[pid]]);});XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(ncRows),'Negative Cases');}

    // Provenance and reliability sheets
    const mt = analysisMeta;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Item','Value'],['Tool',TOOL_VERSION],['Model',mt?.model||modelsInUse().join('; ')],['Provider',providerOf(mt?.model||modelsInUse().join('; '))],['Prompt set',mt?.promptVersion||PROMPT_VERSION],['Analysis run',mt?.runAt||'not recorded'],['Codebook',mt?.codebookName||''],['Codebook codes',mt?.codebookCodeCount??''],['Codebook fingerprint',mt?.codebookHash||''],['Methodologies',(mt?.methodologies||selectedMethodologies).join(', ')],['Analysis temperature',mt?.analysisTemperature||'API default'],['Extraction sampling',usesDefaultSampling(mt?.model||modelsInUse().join('; '))?'provider default (temperature not set)':'temperature '+(mt?.extractionTemperature??EXTRACTION_TEMPERATURE)],['Researcher',mt?.researcher||researcherName||''],['Exported',new Date().toISOString()]]),'Provenance');
    const relRows=[['Participant','Kappa','CI low','CI high','Raw agreement %','Segments rated','Segments total']];
    Object.entries(kappaStatsMap).forEach(([id,st])=>{ if(!st) return; relRows.push([id==='pooled'?'POOLED':(participants.find(x=>x.id===id)?.label||id),Number(st.kappa.toFixed(3)),Number(st.ciLow.toFixed(3)),Number(st.ciHigh.toFixed(3)),Number((st.po*100).toFixed(1)),st.n,st.total]); });
    if(relRows.length>1) XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(relRows),'Reliability');

    // Sheet 5: Audit trail
    if(auditLog.length>0){
      const alRows=[['Timestamp','Category','Action','Description','Details','Researcher']];
      auditLog.forEach(e=>alRows.push([new Date(e.timestamp).toLocaleString('en-GB'),e.category,e.action,e.description,JSON.stringify(e.details||{}),e.researcher||'']));
      XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(alRows),'Audit Trail');
    }

    const fname=`${(projectName||'qrp').replace(/[^a-z0-9]/gi,'_')}-analysis.xlsx`;
    XLSX.writeFile(wb,fname);
    addLog('EXPORT','CSV',`Excel export: "${fname}"`,{sheets:wb.SheetNames.join(', ')});
  };

  const exportWord = () => {
    const html=generateWordDoc({participants,results,synthesis,activeCB,selectedMethodologies,memos,projectName,auditLog});
    const blob=new Blob(['\ufeff',html],{type:'application/msword'});
    const url=URL.createObjectURL(blob);const a=document.createElement('a');
    a.href=url;a.download=`${(projectName||'analysis').replace(/[^a-z0-9]/gi,'_')}.doc`;a.click();URL.revokeObjectURL(url);
    addLog('EXPORT','WORD',`Word report exported: "${projectName||'analysis'}"`,{participants:participants.filter(p=>results[p.id]).length,memos:memos.length,audit_entries:auditLog.length});
  };

  const getChartData = pid => {
    const text=results[pid]||'';const cb=selectedCodebookId==='custom'?null:activeCB;if(!cb) return [];
    const counts={};cb.codes.forEach(c=>{const m=(text.match(new RegExp(c.name.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi'))||[]).length;if(m>0)counts[c.name]=(counts[c.name]||0)+m;});
    return Object.entries(counts).sort((a,b)=>b[1]-a[1]).slice(0,12).map(([name,count])=>({name:name.length>22?name.slice(0,20)+'…':name,count}));
  };

  // ── METHODS STATEMENT ─────────────────────────────────────────────────────
  const buildMethodsStatement = () => {
    const m = analysisMeta;
    const modelText = m?.model || modelsInUse().join('; ');
    const samplingSentence = usesDefaultSampling(modelText) ? `Extraction of coded segments also used the provider's default sampling settings, because the provider advises against changing temperature for this model family, so repeated extractions can differ.` : `Extraction of coded segments used temperature ${m?.extractionTemperature ?? EXTRACTION_TEMPERATURE} to keep it as repeatable as possible.`;
    const fmt = iso => new Date(iso).toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' });
    const withData = participants.filter(p => (p.files || []).some(f => f.text?.trim() || f.pdfB64));
    const sources = withData.reduce((n, p) => n + (p.files || []).filter(f => f.text?.trim() || f.pdfB64).length, 0);
    const types = [...new Set(withData.flatMap(p => (p.files || []).map(f => f.dataType)))].filter(Boolean);
    const methodNames = (m?.methodologies || selectedMethodologies).map(id => METHODOLOGIES.find(x => x.id === id)?.name).filter(Boolean);
    const segsAll = participants.flatMap(p => codingSegments[p.id] || []);
    const ai = segsAll.filter(s => s.addedBy === 'ai');
    const human = segsAll.filter(s => s.addedBy === 'human');
    const verified = ai.filter(s => s.verified !== false).length;
    const confirmed = segsAll.filter(s => s.confirmed && !s.rejected).length;
    const rejected = segsAll.filter(s => s.rejected).length;
    const hi = ai.filter(s => (s.confidence ?? 0) >= CONF_HIGH).length;
    const lo = ai.filter(s => s.confidence != null && s.confidence < CONF_MED).length;
    const pk = kappaStatsMap.pooled;
    const lastK = [...auditLog].reverse().find(e => e.category === 'INTERRATER');
    const cal = calibrationStats(participants, codingSegments);
    const deid = auditLog.filter(e => e.action === 'DEIDENTIFY');
    const sum = k => deid.reduce((n, e) => n + (e.details?.[k] || 0), 0);
    const reflex = memos.filter(x => x.type === 'reflexivity').length;
    const L = [];
    L.push('# Methods statement (auto-generated draft)');
    L.push(`Generated ${fmt(new Date().toISOString())} by ${TOOL_VERSION}${researcherName ? ' for ' + researcherName : ''}. This text is built from the tool's own records. Check every figure against your exported data and edit the wording before using it.`);
    L.push('## Analytical procedure');
    L.push(`Data from ${withData.length} participant${withData.length !== 1 ? 's' : ''} (${sources} source file${sources !== 1 ? 's' : ''}${types.length ? '; ' + types.join(', ').toLowerCase() : ''}) were analysed against the ${m?.codebookName || activeCB?.name || 'selected'} codebook (${m?.codebookCodeCount ?? irCodes.length} codes; codebook fingerprint ${m?.codebookHash || hashString(selectedCodebookId === 'custom' ? (customCodebook.text || '') : JSON.stringify(irCodes.map(c => [c.id, c.name, c.def])))}) using ${methodNames.length ? methodNames.join(', ') : 'the selected methodologies'}. ${m ? `The last full analysis was run on ${fmt(m.runAt)}. ` : 'No full analysis run is recorded in this project. '}Analyses were generated with ${modelText} through the ${providerOf(modelText)} API (prompt set ${m?.promptVersion || PROMPT_VERSION}). Interpretive analyses used the API's default sampling settings, so re-running them can produce different wording. ${samplingSentence}`);
    L.push('## Coding and verification');
    L.push(ai.length || human.length
      ? `The model proposed ${ai.length} coded segment${ai.length !== 1 ? 's' : ''} and the researcher added ${human.length} manually. ${ai.length ? `${verified} of ${ai.length} AI quotations (${Math.round(verified / ai.length * 100)}%) were matched word for word in the source text; quotations that could not be matched were kept out of counts and reports unless the researcher confirmed them. ` : ''}In total ${confirmed} segment${confirmed !== 1 ? 's were' : ' was'} confirmed and ${rejected} rejected by the researcher. ${ai.length ? `AI confidence was high (${Math.round(CONF_HIGH * 100)}% or above) for ${hi} segment${hi !== 1 ? 's' : ''} and low (below ${Math.round(CONF_MED * 100)}%) for ${lo}.` : ''}`
      : 'Segment-level coding has not been carried out in this project yet.');
    L.push('## Reliability');
    L.push(pk
      ? `Cohen's kappa was calculated between the AI's codes and the researcher's codes on ${pk.n} of ${pk.total} extracted segments (${lastK?.details?.blind_rating === true ? 'the AI code was hidden while rating' : lastK?.details?.blind_rating === false ? 'the AI code was visible while rating, which can inflate agreement' : 'whether the AI code was hidden while rating was not recorded'}). Pooled κ = ${pk.kappa.toFixed(2)} (95% CI ${pk.ciLow.toFixed(2)} to ${pk.ciHigh.toFixed(2)}), with ${(pk.po * 100).toFixed(0)}% raw agreement, which is ${kappaLabel(pk.kappa).label.toLowerCase()} on the Landis and Koch benchmarks. Segments the researcher did not rate were excluded.`
      : 'Inter-rater reliability has not been calculated yet.');
    if (cal) L.push(`Of ${cal.n} AI segments the researcher reviewed, ${cal.agreePct}% were confirmed. The expected calibration error between the AI's stated confidence and the observed agreement was ${cal.ece.toFixed(3)} (lower is better).`);
    L.push('## Reflexivity and audit');
    L.push(`${memos.length} analytical memo${memos.length !== 1 ? 's were' : ' was'} written${reflex ? `, ${reflex} of them reflexivity memo${reflex !== 1 ? 's' : ''}` : ''}. ${auditLog.length} events are recorded in the audit trail${auditLog.length ? ` (${fmt(auditLog[0].timestamp)} to ${fmt(auditLog[auditLog.length - 1].timestamp)})` : ''}, covering analysis runs, coding decisions, codebook changes, reliability checks and exports.`);
    L.push('## Data protection');
    L.push(deid.length
      ? `De-identification was applied within the tool on ${fmt(deid[0].timestamp)}, replacing ${sum('names')} names, ${sum('email')} email addresses, ${sum('phone')} phone numbers and ${sum('url')} web addresses. Automatic replacement does not guarantee that every identifier was removed.`
      : `No de-identification was applied within the tool. Transcripts were sent to the ${providerOf(modelText)} API as uploaded.`);
    L.push('## Limitations to acknowledge');
    L.push('AI-assisted coding is not deterministic, and its output depends on the model version and prompts recorded above. Agreement statistics describe agreement with one researcher and should not be read as proof that the codes are valid.');
    return L.join('\n\n') + '\n';
  };
  const exportMethods = () => {
    const url = URL.createObjectURL(new Blob([buildMethodsStatement()], { type: 'text/markdown' }));
    const a = document.createElement('a'); a.href = url;
    a.download = `${(projectName || 'qrp').replace(/[^a-z0-9]/gi, '_')}-methods-statement.md`; a.click(); URL.revokeObjectURL(url);
    addLog('EXPORT', 'METHODS', 'Methods statement exported', { participants: participants.length, has_kappa: !!kappaStatsMap.pooled });
  };

  // ── DE-IDENTIFICATION ─────────────────────────────────────────────────────
  const applyDeidentification = opts => {
    const total = { names: 0, email: 0, phone: 0, url: 0 };
    const nameOnly = { names: opts.names, email: false, phone: false, url: false };
    const next = participants.map(p => ({
      ...p,
      label: deidentifyText(p.label || '', nameOnly).text,
      files: (p.files || []).map(f => {
        const fileName = f.fileName ? deidentifyText(f.fileName, nameOnly).text : f.fileName;
        if (!f.text) return { ...f, fileName };
        const r = deidentifyText(f.text, opts);
        Object.keys(total).forEach(k => { total[k] += r.counts[k]; });
        return { ...f, fileName, text: r.text };
      }),
    }));
    setParticipants(next);
    if (opts.names.length) setPseudonymKey(prev => [...prev, ...opts.names.filter(r => !prev.some(x => x.original === r.find.trim())).map(r => ({ original: r.find.trim(), pseudonym: r.replace.trim() }))]);
    addLog('SESSION', 'DEIDENTIFY', `De-identification applied: ${total.names} names, ${total.email} emails, ${total.phone} phone numbers, ${total.url} web addresses replaced`, { ...total, name_rules: opts.names.length });
    return total;
  };
  const downloadPseudonymKey = () => {
    const blob = new Blob([JSON.stringify({ note: 'Keep this file separate from your project file and data. It links pseudonyms to real names.', createdAt: new Date().toISOString(), key: pseudonymKey }, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob); const a = document.createElement('a');
    a.href = url; a.download = 'pseudonym-key.json'; a.click(); URL.revokeObjectURL(url);
    addLog('SESSION', 'KEY_EXPORT', 'Pseudonym key downloaded', { entries: pseudonymKey.length });
  };

  // ── PROJECT SAVE / LOAD ───────────────────────────────────────────────────
  const saveProject = () => {
    const name = projectName.trim() || `QRP Project ${new Date().toLocaleDateString('en-GB')}`;
    const project = {
      version: '1.0',
      savedAt: new Date().toISOString(),
      projectName: name,
      selectedCodebookId,
      selectedMethodologies,
      customCodebook,
      codeEdits,
      codeDeletes,
      userAddedCodes,
      participants: participants.map(p => ({
        ...p,
        files: (p.files||[]).map(f => ({ ...f, pdfB64: undefined })) // strip large binary
      })),
      results,
      synthesis,
      structuredCoding,
      humanRatings,
      kappaScores,
      codingSegments,
      negativeCases,
      memos,
      auditLog: auditLog.slice(-300), // save most recent 300 entries
      analysisMeta,
      kappaStatsMap,
      researcherName,
    };
    const blob = new Blob([JSON.stringify(project, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${name.replace(/[^a-z0-9]/gi, '_').toLowerCase()}.qrp.json`;
    a.click();
    URL.revokeObjectURL(url);
    addLog('SESSION','SAVE',`Project saved: "${name}"`,{participants:participants.length,memos:memos.length,audit_entries:auditLog.length});
  };

  const loadProject = async (file) => {
    if (!file) return;
    try {
      const text = await file.text();
      const p = JSON.parse(text);
      if (!p.version || !p.savedAt) throw new Error('File does not appear to be a QRP project.');
      if (p.projectName)        setProjectName(p.projectName);
      if (p.selectedCodebookId) setSelectedCodebookId(p.selectedCodebookId);
      if (p.selectedMethodologies) setSelectedMethodologies(p.selectedMethodologies);
      if (p.customCodebook)     setCustomCodebook(p.customCodebook);
      if (p.codeEdits)          setCodeEdits(p.codeEdits);
      if (p.codeDeletes)        setCodeDeletes(p.codeDeletes);
      if (p.userAddedCodes)     setUserAddedCodes(p.userAddedCodes);
      if (p.participants)       setParticipants(p.participants);
      if (p.results)            setResults(p.results);
      if (p.synthesis)          setSynthesis(p.synthesis);
      if (p.structuredCoding)   setStructuredCoding(p.structuredCoding);
      if (p.humanRatings)       setHumanRatings(p.humanRatings);
      if (p.kappaScores)        setKappaScores(p.kappaScores);
      if (p.codingSegments)     setCodingSegments(p.codingSegments);
      if (p.negativeCases)      setNegativeCases(p.negativeCases);
      if (p.memos)              setMemos(p.memos);
      if (p.analysisMeta)       setAnalysisMeta(p.analysisMeta);
      if (p.kappaStatsMap)      setKappaStatsMap(p.kappaStatsMap);
      if (p.researcherName)     setResearcherName(p.researcherName);
      if (p.auditLog)           setAuditLog(prev=>[...p.auditLog,{id:`L${Date.now()}`,timestamp:new Date().toISOString(),category:'SESSION',action:'LOAD',description:`Project loaded: "${p.projectName||'unnamed'}"`,details:{saved_at:p.savedAt,entries_restored:p.auditLog?.length||0}}]);
      if (Object.keys(p.results||{}).length) setActiveResultTab(Object.keys(p.results)[0]);
      setActiveTab('results');
    } catch(e) {
      setError('Could not load project: ' + e.message);
    }
  };

  // ── UI ────────────────────────────────────────────────────────────────────
  const C = { bg:'#f0ede8', surface:'#fff', primary:'#1a3a2e', accent:'#b8892a', text:'#1c1c1c', muted:'#6b6b6b', border:'#e0dbd3' };
  const Tab = ({id,label,badge}) => (
    <button onClick={()=>setActiveTab(id)} style={{padding:'0.65rem 1.1rem',border:'none',borderBottom:activeTab===id?`2px solid ${C.primary}`:'2px solid transparent',background:'transparent',color:activeTab===id?C.primary:C.muted,fontWeight:activeTab===id?500:400,fontSize:'0.88rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",whiteSpace:'nowrap'}}>
      {label}{badge!=null&&badge>0?<span style={{marginLeft:'0.4rem',background:activeTab===id?C.primary:'#9ca3af',color:'#fff',borderRadius:10,padding:'1px 7px',fontSize:'0.72rem'}}>{badge}</span>:null}
    </button>
  );

  return (
    <div style={{minHeight:'100vh',background:C.bg,fontFamily:"'DM Sans',sans-serif",color:C.text}}>
      <style>{STYLES}</style>

      {/* Inductive Codebook Modal */}
      {modalOpen&&modalCB&&(
        <CodebookModal
          codebook={modalCB}
          extra={getResolvedCodes(modalCodebookId,extraForCB(modalCodebookId))}
          resolvedCodes={getResolvedCodes(modalCodebookId,modalCB.codes||[])}
          onAddCode={addCode}
          onEditCode={(codeId,fields)=>editCode(modalCodebookId,codeId,fields)}
          onDeleteCode={codeId=>deleteCode(modalCodebookId,codeId)}
          onClose={()=>setModalOpen(false)}
          onDownload={()=>downloadCB(modalCodebookId)}
          customText={modalCodebookId==='custom'?customCodebook.text:null}
          onAIParse={aiParseCustom}
          isParsing={isParsing}
          parseError={parseError}
        />
      )}

      {/* Header */}
      <div style={{background:C.primary,padding:'1.25rem 2rem',color:'#fff'}}>
        <div style={{maxWidth:960,margin:'0 auto',display:'flex',justifyContent:'space-between',alignItems:'center',gap:'1rem'}}>
          <div>
            <h1 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.6rem',fontWeight:600,margin:0}}>Qualitative Research Platform</h1>
            <p style={{margin:'0.15rem 0 0',fontSize:'0.8rem',opacity:0.7}}>Multi-participant · Multi-methodology · Persistent session</p>
          </div>
          <div style={{display:'flex',alignItems:'center',gap:'0.6rem',flexWrap:'wrap'}}>
            {/* Project name */}
            <input
              value={projectName}
              onChange={e=>setProjectName(e.target.value)}
              placeholder="Project name…"
              style={{background:'rgba(255,255,255,0.12)',border:'1px solid rgba(255,255,255,0.25)',borderRadius:7,padding:'0.35rem 0.7rem',fontSize:'0.8rem',color:'#fff',outline:'none',width:160,fontFamily:"'DM Sans',sans-serif"}}
            />
            <input
              value={researcherName}
              onChange={e=>setResearcherName(e.target.value)}
              placeholder="Researcher…"
              title="Recorded against every audit trail entry"
              style={{background:'rgba(255,255,255,0.12)',border:'1px solid rgba(255,255,255,0.25)',borderRadius:7,padding:'0.35rem 0.7rem',fontSize:'0.8rem',color:'#fff',outline:'none',width:130,fontFamily:"'DM Sans',sans-serif"}}
            />
            {/* Save / Load */}
            <button onClick={saveProject} title="Download project as .json file" style={{background:'rgba(255,255,255,0.15)',border:'1px solid rgba(255,255,255,0.3)',color:'#fff',borderRadius:7,padding:'0.35rem 0.75rem',fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",whiteSpace:'nowrap'}}>💾 Save</button>
            <label title="Load a previously saved .qrp.json project" style={{background:'rgba(255,255,255,0.1)',border:'1px solid rgba(255,255,255,0.25)',color:'rgba(255,255,255,0.85)',borderRadius:7,padding:'0.35rem 0.75rem',fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",whiteSpace:'nowrap'}}>
              📂 Load
              <input ref={projectFileRef} type="file" accept=".json,.qrp.json" style={{display:'none'}} onChange={e=>{loadProject(e.target.files[0]);e.target.value='';}}/>
            </label>
            {saveStatus==='saving'&&<span style={{fontSize:'0.72rem',opacity:0.7,animation:'pulse 1s infinite'}}>Saving…</span>}
            {saveStatus==='saved'&&<span style={{fontSize:'0.72rem',opacity:0.7}}>✓ Saved</span>}
            <div style={{display:'flex',gap:'0.4rem',flexWrap:'wrap'}}>
              {selectedMethodologies.map(id=>{const m=METHODOLOGIES.find(x=>x.id===id);return <span key={id} style={{background:'rgba(255,255,255,0.15)',border:'1px solid rgba(255,255,255,0.25)',borderRadius:20,padding:'2px 9px',fontSize:'0.72rem'}}>{m?.abbr}</span>;})}
            </div>
          </div>
        </div>
      </div>

      {/* Inductive Codebook Modal */}
      {inductiveCodebook&&(
        <InductiveCodebookModal
          codebook={inductiveCodebook}
          onUseAsActive={()=>useInductiveAsActive(inductiveCodebook)}
          onAddCode={(code,theme)=>addSuggestedCode({name:code.name,definition:code.def,example:code.example,suggestedThemeId:theme?.id,suggestedThemeName:theme?.name})}
          onDownload={()=>downloadInductiveHTML(inductiveCodebook)}
          onClose={()=>setInductiveCodebook(null)}
        />
      )}
      <div style={{background:C.surface,borderBottom:`1px solid ${C.border}`,position:'sticky',top:0,zIndex:10,boxShadow:'0 1px 4px rgba(0,0,0,0.04)'}}>
        <div style={{maxWidth:960,margin:'0 auto',display:'flex',overflowX:'auto'}}>
          <Tab id="setup" label="⚙ Setup"/>
          <Tab id="participants" label="👥 Participants" badge={participants.length}/>
          <Tab id="results" label="📊 Results" badge={hasResults?Object.keys(results).length:0}/>
          <Tab id="interrater" label="κ Inter-rater"/>
          <Tab id="memos" label="📝 Memos" badge={memos.length}/>
          <Tab id="audit" label="🗂 Audit" badge={auditLog.length>0?auditLog.length:0}/>
        </div>
      </div>

      <div style={{maxWidth:960,margin:'0 auto',padding:'1.5rem 1rem'}}>

        {/* ─── SETUP ─── */}
        {activeTab==='setup'&&(
          <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'1.25rem',animation:'fadeIn 0.3s ease'}}>
            <div style={{background:C.surface,borderRadius:12,padding:'1.75rem',border:`1px solid ${C.border}`,boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
              <h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.4rem',fontWeight:600,color:C.primary,margin:'0 0 0.35rem'}}>Codebook</h2>
              <p style={{color:C.muted,fontSize:'0.83rem',margin:'0 0 1rem',lineHeight:1.5}}>Select a built-in codebook or upload your own. Click <strong>View</strong> to browse, edit, or expand.</p>
              {validP.length>0&&(
                <div style={{background:'#f0f5f2',border:'1px solid #a8d9c5',borderRadius:8,padding:'0.7rem 0.9rem',marginBottom:'1rem',display:'flex',justifyContent:'space-between',alignItems:'center',gap:'0.75rem',flexWrap:'wrap'}}>
                  <p style={{fontSize:'0.78rem',color:'#0A6B52',margin:0}}><strong>Data loaded.</strong> Generate a codebook inductively from your participants.</p>
                  <button onClick={generateInductiveCodebook} disabled={generatingInductive} style={{background:'#386510',color:'#fff',border:'none',borderRadius:7,padding:'0.4rem 0.85rem',fontSize:'0.78rem',cursor:generatingInductive?'not-allowed':'pointer',fontFamily:"'DM Sans',sans-serif",opacity:generatingInductive?0.6:1,flexShrink:0}}>
                    {generatingInductive?'⟳ Generating…':'📐 Generate inductive codebook'}
                  </button>
                </div>
              )}
              <div style={{display:'flex',flexDirection:'column',gap:'0.5rem',marginBottom:'1.25rem'}}>
                {CODEBOOKS.map(cb=>(
                  <div key={cb.id} style={{border:`1.5px solid ${selectedCodebookId===cb.id?C.primary:C.border}`,borderRadius:9,background:selectedCodebookId===cb.id?'#f0f5f2':'#fdfcfb',overflow:'hidden',transition:'all 0.15s'}}>
                    <label style={{display:'flex',alignItems:'center',gap:'0.75rem',padding:'0.75rem',cursor:'pointer'}}>
                      <input type="radio" name="cb" checked={selectedCodebookId===cb.id} onChange={()=>setSelectedCodebookId(cb.id)}/>
                      <div style={{flex:1}}><div style={{fontWeight:500,fontSize:'0.87rem'}}>{cb.name}</div><div style={{fontSize:'0.76rem',color:C.muted,marginTop:1}}>{cb.themes.length} themes · {cb.codes.length+extraForCB(cb.id).length} codes</div></div>
                      {cb.isDefault&&<span style={{fontSize:'0.68rem',background:'#e8f0ec',color:C.primary,padding:'2px 8px',borderRadius:10}}>Default</span>}
                    </label>
                    <div style={{borderTop:`1px solid ${C.border}`,display:'flex',background:'#fafafa'}}>
                      <button onClick={()=>openModal(cb.id)} style={{flex:1,padding:'0.4rem',border:'none',background:'transparent',color:C.primary,fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",borderRight:`1px solid ${C.border}`}}>👁 View</button>
                      <button onClick={()=>downloadCB(cb.id)} style={{flex:1,padding:'0.4rem',border:'none',background:'transparent',color:C.muted,fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif",borderRight:`1px solid ${C.border}`}}>↓ Download</button>
                      <button onClick={()=>{setSelectedCodebookId(cb.id);openModal(cb.id);}} style={{flex:1,padding:'0.4rem',border:'none',background:'transparent',color:C.accent,fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>+ Expand</button>
                    </div>
                  </div>
                ))}
                <div style={{border:`1.5px solid ${selectedCodebookId==='custom'?C.accent:C.border}`,borderRadius:9,background:selectedCodebookId==='custom'?'#fdf8f0':'#fdfcfb',overflow:'hidden',transition:'all 0.15s'}}>
                  <label style={{display:'flex',alignItems:'center',gap:'0.75rem',padding:'0.75rem',cursor:'pointer'}}>
                    <input type="radio" name="cb" checked={selectedCodebookId==='custom'} onChange={()=>setSelectedCodebookId('custom')}/>
                    <div style={{flex:1}}><div style={{fontWeight:500,fontSize:'0.87rem'}}>Custom codebook</div><div style={{fontSize:'0.76rem',color:C.muted,marginTop:1}}>PDF, Word, Excel, CSV, or paste text</div></div>
                  </label>
                  {selectedCodebookId==='custom'&&(
                    <div style={{padding:'0 0.9rem 0.9rem',borderTop:`1px solid ${C.border}`}}>
                      <input ref={customFileRef} type="file" accept=".pdf,.docx,.xlsx,.xls,.csv,.txt,.html" style={{display:'none'}} onChange={e=>handleCustomFile(e.target.files[0])}/>
                      <button onClick={()=>customFileRef.current.click()} style={{width:'100%',padding:'0.5rem',border:`1px solid ${C.border}`,borderRadius:7,background:'#fdfcfb',color:C.muted,fontSize:'0.8rem',cursor:'pointer',marginTop:'0.65rem',fontFamily:"'DM Sans',sans-serif"}}>{customFileLoading?'Reading…':customCodebook.fileName?`✓ ${customCodebook.fileName}`:'📎 Upload codebook file'}</button>
                      <textarea value={customCodebook.text} onChange={e=>setCustomCodebook(p=>({...p,text:e.target.value}))} placeholder="Or paste your codebook here…" style={{width:'100%',minHeight:80,padding:'0.6rem',border:`1px solid ${C.border}`,borderRadius:7,fontSize:'0.8rem',fontFamily:"'DM Sans',sans-serif",resize:'vertical',outline:'none',boxSizing:'border-box',marginTop:'0.5rem'}}/>
                      {customCodebook.text&&<button onClick={()=>openModal('custom')} style={{width:'100%',padding:'0.45rem',border:`1px solid ${C.accent}`,borderRadius:7,background:'#fdf8f0',color:C.accent,fontSize:'0.8rem',cursor:'pointer',marginTop:'0.5rem',fontFamily:"'DM Sans',sans-serif"}}>👁 View / AI Parse & Structure</button>}
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Inductive codebook generator — shown when data is loaded */}
            {validP.length>0&&(
              <div style={{background:'#f5f3ff',border:'1px solid #c4b5fd',borderRadius:12,padding:'1.25rem',gridColumn:'1/-1',display:'flex',justifyContent:'space-between',alignItems:'center',gap:'1rem',flexWrap:'wrap'}}>
                <div>
                  <h3 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.15rem',color:'#4A3DAF',margin:0}}>✨ Generate inductive codebook from your data</h3>
                  <p style={{fontSize:'0.8rem',color:'#6b6b6b',margin:'0.2rem 0 0'}}>Grounded theory open coding · {validP.length} participant{validP.length!==1?'s':''} loaded · themes and codes emerge purely from the data, no prior framework</p>
                </div>
                <button onClick={generateInductiveCodebook} disabled={generatingInductive} style={{background:generatingInductive?'#9b9b9b':'#4A3DAF',color:'#fff',border:'none',borderRadius:8,padding:'0.65rem 1.25rem',fontSize:'0.88rem',fontWeight:500,cursor:generatingInductive?'not-allowed':'pointer',fontFamily:"'DM Sans',sans-serif",flexShrink:0}}>
                  {generatingInductive?'⟳ Generating…':'Generate inductive codebook'}
                </button>
              </div>
            )}
            <div style={{background:C.surface,borderRadius:12,padding:'1.75rem',border:`1px solid ${C.border}`,boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
              <h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.4rem',fontWeight:600,color:C.primary,margin:'0 0 0.35rem'}}>Methodology</h2>
              <p style={{color:C.muted,fontSize:'0.83rem',margin:'0 0 1.25rem',lineHeight:1.5}}>Select one or more analytical frameworks. All selected methodologies run in parallel on each participant.</p>
              <div style={{display:'flex',flexDirection:'column',gap:'0.5rem',marginBottom:'1rem'}}>
                {METHODOLOGIES.map(m=>{const on=selectedMethodologies.includes(m.id);return(
                  <div key={m.id} onClick={()=>setSelectedMethodologies(p=>p.includes(m.id)?p.filter(x=>x!==m.id):[...p,m.id])} style={{display:'flex',alignItems:'center',gap:'0.9rem',padding:'0.65rem 0.9rem',border:`1.5px solid ${on?m.color:C.border}`,borderRadius:9,cursor:'pointer',background:on?'#f8f8ff':'#fdfcfb',transition:'all 0.15s'}}>
                    <div style={{width:18,height:18,borderRadius:4,border:`2px solid ${on?m.color:C.border}`,background:on?m.color:'transparent',flexShrink:0,display:'flex',alignItems:'center',justifyContent:'center',color:'#fff',fontSize:'0.68rem',transition:'all 0.15s'}}>{on&&'✓'}</div>
                    <span style={{fontWeight:500,fontSize:'0.85rem',color:on?m.color:C.text,minWidth:42}}>{m.abbr}</span>
                    <span style={{fontSize:'0.77rem',color:C.muted}}>{m.desc}</span>
                  </div>
                );})}
              </div>
              <div style={{padding:'0.75rem',background:'#f0f5f2',borderRadius:8,fontSize:'0.8rem',color:C.primary}}><strong>{selectedMethodologies.length} method{selectedMethodologies.length!==1?'s':''} selected.</strong>{' '}{selectedMethodologies.length>1?'All lenses run simultaneously.':'Single framework analysis.'}</div>
            </div>
          </div>
        )}

        {/* ─── PARTICIPANTS ─── */}
        {activeTab==='participants'&&(
          <div style={{animation:'fadeIn 0.3s ease'}}>
            <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:'1rem'}}>
              <div><h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.5rem',fontWeight:600,color:C.primary,margin:0}}>Participants</h2><p style={{color:C.muted,fontSize:'0.83rem',margin:'0.2rem 0 0'}}>Add one at a time or drop multiple files at once. Each participant supports multiple files.</p></div>
              <button onClick={()=>setParticipants(p=>[...p,{id:`p${Date.now()}`,label:`P${String(p.length+1).padStart(2,'0')}`,files:[{id:'f0',fileName:'',dataType:'Interview transcript',text:'',pdfB64:''}]}])} style={{background:C.primary,color:'#fff',border:'none',borderRadius:8,padding:'0.65rem 1.1rem',fontSize:'0.88rem',fontWeight:500,cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>+ Add participant</button>
            </div>

            {/* Upload zone — handles files OR folder structure */}
            <div
              onDragOver={e=>{e.preventDefault();setBulkDragOver(true);}}
              onDragLeave={()=>setBulkDragOver(false)}
              onDrop={async e=>{
                e.preventDefault(); setBulkDragOver(false);
                const items = Array.from(e.dataTransfer.items||[]);
                const dirItem = items.find(i=>i.webkitGetAsEntry?.()?.isDirectory);
                if (dirItem) {
                  // Folder dropped — traverse its structure
                  const entry = dirItem.webkitGetAsEntry();
                  setFolderProcessing('Reading folder structure…');
                  const allFiles = await getAllFilesFromEntry(entry, entry.name);
                  await processStructuredFiles(allFiles);
                } else {
                  handleBulkDrop(e.dataTransfer.files);
                }
              }}
              style={{border:`2px dashed ${bulkDragOver?'#b8892a':'#d4cfc7'}`,borderRadius:12,padding:'1.5rem',background:bulkDragOver?'#fdf8f0':'#fafaf8',marginBottom:'1.25rem',transition:'all 0.2s'}}
            >
              <input ref={bulkUploadRef} type="file" multiple accept=".docx,.txt,.pdf,.csv" style={{display:'none'}} onChange={e=>{handleBulkDrop(e.target.files);e.target.value='';}}/>
              <input ref={folderInputRef} type="file" webkitdirectory="" multiple style={{display:'none'}} onChange={e=>{handleFolderInput(e.target.files);e.target.value='';}}/>

              {folderProcessing ? (
                <div style={{textAlign:'center',padding:'0.5rem 0'}}>
                  <div style={{width:24,height:24,border:'3px solid #e0dbd3',borderTopColor:'#1a3a2e',borderRadius:'50%',animation:'spin 0.8s linear infinite',margin:'0 auto 0.6rem'}}/>
                  <p style={{margin:0,fontSize:'0.85rem',color:'#6b6b6b'}}>{folderProcessing}</p>
                </div>
              ) : (
                <div style={{display:'grid',gridTemplateColumns:'1fr 1px 1fr',gap:'1rem',alignItems:'center'}}>
                  {/* Folder structure mode */}
                  <div style={{textAlign:'center'}}>
                    <div style={{fontSize:'1.6rem',marginBottom:'0.35rem'}}>📁</div>
                    <p style={{margin:'0 0 0.25rem',fontWeight:500,fontSize:'0.88rem',color:bulkDragOver?'#b8892a':C.text}}>Drop a folder</p>
                    <p style={{margin:'0 0 0.6rem',fontSize:'0.75rem',color:C.muted}}>Subfolders → participants<br/>Files inside → sources</p>
                    <button onClick={()=>folderInputRef.current?.click()} style={{background:C.primary,color:'#fff',border:'none',borderRadius:7,padding:'0.45rem 0.9rem',fontSize:'0.78rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Select folder</button>
                  </div>
                  {/* Divider */}
                  <div style={{height:'80px',background:'#e0dbd3'}}/>
                  {/* Individual files mode */}
                  <div style={{textAlign:'center'}}>
                    <div style={{fontSize:'1.6rem',marginBottom:'0.35rem'}}>📄</div>
                    <p style={{margin:'0 0 0.25rem',fontWeight:500,fontSize:'0.88rem',color:C.text}}>Drop files</p>
                    <p style={{margin:'0 0 0.6rem',fontSize:'0.75rem',color:C.muted}}>One file → one participant<br/>.docx · .txt · .pdf · .csv</p>
                    <button onClick={()=>bulkUploadRef.current?.click()} style={{background:'transparent',border:`1px solid ${C.border}`,borderRadius:7,padding:'0.45rem 0.9rem',fontSize:'0.78rem',cursor:'pointer',color:C.muted,fontFamily:"'DM Sans',sans-serif"}}>Select files</button>
                  </div>
                </div>
              )}
            </div>

            <PrivacyPanel participants={participants} hasResults={hasResults} onApply={applyDeidentification} keyCount={pseudonymKey.length} onDownloadKey={downloadPseudonymKey}/>

            {/* Participant cards */}
            {participants.map((p,pi)=>{
              const pFileInputRefs = {};
              const totalChars=(p.files||[]).reduce((s,f)=>s+(f.text?.length||0),0);
              const fileCount=(p.files||[]).filter(f=>f.text?.trim()||f.pdfB64).length;
              return(
                <div key={p.id} style={{background:C.surface,borderRadius:12,border:`1px solid ${C.border}`,marginBottom:'1rem',overflow:'hidden',boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
                  {/* Participant header */}
                  <div style={{display:'grid',gridTemplateColumns:'1fr auto',gap:'0.75rem',padding:'1rem 1.25rem 0.85rem',alignItems:'center',borderBottom:`1px solid ${C.border}`,background:'#fafaf8'}}>
                    <div style={{display:'flex',alignItems:'center',gap:'0.75rem'}}>
                      <div style={{width:32,height:32,borderRadius:'50%',background:C.primary,color:'#fff',fontWeight:700,fontSize:'0.8rem',display:'flex',alignItems:'center',justifyContent:'center',flexShrink:0}}>{pi+1}</div>
                      <input value={p.label} onChange={e=>setParticipants(x=>x.map(q=>q.id===p.id?{...q,label:e.target.value}:q))} style={{fontWeight:600,fontSize:'0.95rem',border:'none',outline:'none',background:'transparent',fontFamily:"'DM Sans',sans-serif",color:C.primary,flex:1}} placeholder="Participant label…"/>
                      {fileCount>0&&<span style={{fontSize:'0.73rem',color:C.muted,flexShrink:0}}>{fileCount} source{fileCount!==1?'s':''} · {(totalChars/1000).toFixed(1)}k chars</span>}
                    </div>
                    <button onClick={()=>participants.length>1&&setParticipants(x=>x.filter(q=>q.id!==p.id))} disabled={participants.length===1} style={{background:'#fdf0f0',border:'1px solid #f0c0c0',borderRadius:7,padding:'0.4rem 0.7rem',color:'#8b1a1a',cursor:participants.length===1?'not-allowed':'pointer',opacity:participants.length===1?0.4:1,fontSize:'0.82rem'}}>✕ Remove</button>
                  </div>

                  {/* File list */}
                  <div style={{padding:'0.85rem 1.25rem'}}>
                    {(p.files||[]).map((f,fi)=>(
                      <div key={f.id} style={{border:`1px solid ${C.border}`,borderRadius:9,marginBottom:'0.65rem',overflow:'hidden'}}>
                        {/* File header */}
                        <div style={{display:'grid',gridTemplateColumns:'1fr 1fr auto',gap:'0.5rem',padding:'0.6rem 0.75rem',background:'#f8f8f8',alignItems:'center'}}>
                          <input value={f.fileName||''} onChange={e=>updateParticipantFile(p.id,f.id,{fileName:e.target.value})} placeholder={`Source ${fi+1} label…`} style={{fontSize:'0.82rem',border:'none',outline:'none',background:'transparent',fontFamily:"'DM Sans',sans-serif",color:C.text,fontWeight:500}}/>
                          <select value={f.dataType} onChange={e=>updateParticipantFile(p.id,f.id,{dataType:e.target.value})} style={{fontSize:'0.78rem',border:`1px solid ${C.border}`,borderRadius:6,padding:'3px 6px',fontFamily:"'DM Sans',sans-serif",background:'#fff',outline:'none',cursor:'pointer'}}>
                            {DATA_TYPES.map(t=><option key={t}>{t}</option>)}
                          </select>
                          <div style={{display:'flex',gap:'0.3rem'}}>
                            {f.pdfB64&&<span style={{fontSize:'0.7rem',color:C.accent,padding:'2px 6px',background:'#fdf8f0',borderRadius:5,border:`1px solid ${C.accent}44`}}>PDF ✓</span>}
                            {(p.files||[]).length>1&&<button onClick={()=>removeParticipantFile(p.id,f.id)} style={{background:'transparent',border:'1px solid #f0c0c0',borderRadius:5,padding:'2px 7px',color:'#8b1a1a',cursor:'pointer',fontSize:'0.7rem'}}>✕</button>}
                          </div>
                        </div>
                        {/* Text area */}
                        <textarea
                          value={f.text||''}
                          onChange={e=>updateParticipantFile(p.id,f.id,{text:e.target.value})}
                          placeholder={`Paste ${f.dataType||'data'} here…`}
                          style={{width:'100%',minHeight:110,padding:'0.65rem 0.75rem',border:'none',borderTop:`1px solid ${C.border}`,fontSize:'0.84rem',fontFamily:"'DM Sans',sans-serif",resize:'vertical',outline:'none',lineHeight:1.65,boxSizing:'border-box',display:'block'}}
                        />
                      </div>
                    ))}

                    {/* Add source buttons */}
                    <div style={{display:'flex',gap:'0.5rem',flexWrap:'wrap'}}>
                      <button onClick={()=>{updateParticipantFile;setParticipants(x=>x.map(q=>q.id===p.id?{...q,files:[...(q.files||[]),{id:`f${Date.now()}`,fileName:'',dataType:'Interview transcript',text:'',pdfB64:''}]}:q));}} style={{background:'transparent',border:`1px solid ${C.border}`,borderRadius:7,padding:'0.4rem 0.85rem',fontSize:'0.78rem',color:C.muted,cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>+ Add text source</button>
                      <label style={{background:'transparent',border:`1px solid ${C.border}`,borderRadius:7,padding:'0.4rem 0.85rem',fontSize:'0.78rem',color:C.muted,cursor:'pointer',fontFamily:"'DM Sans',sans-serif",display:'inline-block'}}>
                        📎 Upload file(s)
                        <input type="file" multiple accept=".docx,.txt,.pdf,.csv" style={{display:'none'}} onChange={e=>{Array.from(e.target.files).forEach(file=>addFileToParticipant(p.id,file));e.target.value='';}}/>
                      </label>
                    </div>
                  </div>
                </div>
              );
            })}

            <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginTop:'1.25rem'}}>
              <span style={{fontSize:'0.83rem',color:C.muted}}>{validP.length}/{participants.length} ready · {selectedMethodologies.length} methodolog{selectedMethodologies.length===1?'y':'ies'} · {activeCB.short}</span>
              <div style={{display:'flex',gap:'0.5rem',alignItems:'center',flexWrap:'wrap',justifyContent:'flex-end'}}>{validP.some(p=>results[p.id])&&validP.some(p=>!results[p.id])&&<button onClick={()=>runAnalysis({onlyMissing:true})} disabled={isAnalyzing||!selectedMethodologies.length} style={{background:'transparent',color:C.primary,border:`1px solid ${C.primary}`,borderRadius:8,padding:'0.7rem 1.2rem',fontSize:'0.88rem',fontWeight:500,cursor:isAnalyzing?'not-allowed':'pointer',fontFamily:"'DM Sans',sans-serif"}}>Analyse remaining ({validP.filter(p=>!results[p.id]).length})</button>}<button onClick={()=>runAnalysis()} disabled={isAnalyzing||!validP.length||!selectedMethodologies.length} style={{background:C.accent,color:'#fff',border:'none',borderRadius:8,padding:'0.75rem 2rem',fontSize:'0.92rem',fontWeight:500,cursor:(!validP.length||!selectedMethodologies.length||isAnalyzing)?'not-allowed':'pointer',opacity:(!validP.length||!selectedMethodologies.length)?0.45:1,fontFamily:"'DM Sans',sans-serif"}}>{isAnalyzing?'Analysing…':`Run Analysis (${validP.length} participant${validP.length!==1?'s':''})`}</button></div>
            </div>
          </div>
        )}

        {/* ─── RESULTS ─── */}
        {activeTab==='results'&&(
          <div style={{animation:'fadeIn 0.3s ease'}}>
            {isAnalyzing&&<div style={{background:C.surface,borderRadius:12,padding:'2.5rem',border:`1px solid ${C.border}`,textAlign:'center',marginBottom:'1.25rem'}}><div style={{width:32,height:32,border:`3px solid ${C.border}`,borderTopColor:C.primary,borderRadius:'50%',animation:'spin 0.8s linear infinite',margin:'0 auto 1rem'}}/><p style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.3rem',color:C.primary,margin:0}}>{progress.label}</p><div style={{background:C.border,borderRadius:4,height:5,margin:'1rem auto 0',maxWidth:300}}><div style={{background:C.primary,height:'100%',borderRadius:4,width:`${progress.total?(progress.current/progress.total)*100:0}%`,transition:'width 0.4s'}}/></div><p style={{color:C.muted,fontSize:'0.8rem',margin:'0.4rem 0 0'}}>{progress.current}/{progress.total}</p></div>}
            {error&&<div style={{background:'#fdf0f0',border:'1px solid #f0c0c0',borderRadius:8,padding:'0.75rem 1rem',color:'#8b1a1a',fontSize:'0.85rem',marginBottom:'1rem'}}>{error}</div>}
            {/* Reflexivity prompt */}
            {reflexivityPrompt && !isAnalyzing && (
              <div style={{background:'#eef7f3',border:'1px solid #a8d9c5',borderRadius:10,padding:'1rem 1.25rem',marginBottom:'1.25rem',display:'flex',justifyContent:'space-between',alignItems:'center',gap:'1rem',flexWrap:'wrap',animation:'fadeIn 0.3s ease'}}>
                <div style={{flex:1}}>
                  <p style={{margin:0,fontWeight:500,color:'#0A6B52',fontSize:'0.88rem'}}>💭 Good moment for a reflexivity memo</p>
                  <p style={{margin:'0.2rem 0 0',fontSize:'0.82rem',color:'#6b6b6b'}}>{reflexivityPrompt.message}</p>
                </div>
                <div style={{display:'flex',gap:'0.5rem',flexShrink:0}}>
                  <button onClick={()=>{setPendingMemo({type:'reflexivity',attachment:reflexivityPrompt.attachment});setActiveTab('memos');setReflexivityPrompt(null);}} style={{background:'#0A6B52',color:'#fff',border:'none',borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Write memo</button>
                  <button onClick={()=>setReflexivityPrompt(null)} style={{background:'transparent',color:'#6b6b6b',border:'1px solid #d4cfc7',borderRadius:7,padding:'0.45rem 0.7rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Dismiss</button>
                </div>
              </div>
            )}
            {/* Export bar */}
            {hasResults && !isAnalyzing && (
              <div style={{display:'flex',justifyContent:'flex-end',gap:'0.5rem',marginBottom:'1rem'}}>
                <button onClick={exportMethods} style={{background:'transparent',color:C.primary,border:`1px solid ${C.primary}`,borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Methods statement</button>
                <button onClick={exportCSV} style={{background:'transparent',color:'#0A6B52',border:'1px solid #0A6B52',borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Export Excel / CSV</button>
                <button onClick={exportWord} style={{background:C.primary,color:'#fff',border:'none',borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Export Word</button>
              </div>
            )}{!hasResults&&!isAnalyzing&&<div style={{background:C.surface,borderRadius:12,padding:'3rem',textAlign:'center',border:`1px solid ${C.border}`,color:C.muted}}><p style={{fontSize:'1rem',margin:0}}>No results yet.</p><p style={{fontSize:'0.83rem',margin:'0.4rem 0 1.25rem'}}>Add participants and run analysis.</p><button onClick={()=>setActiveTab('participants')} style={{background:C.primary,color:'#fff',border:'none',borderRadius:8,padding:'0.65rem 1.2rem',fontSize:'0.88rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Go to Participants →</button></div>}
            {hasResults&&(
              <>
                <div style={{display:'flex',background:C.surface,borderRadius:10,border:`1px solid ${C.border}`,overflow:'hidden',marginBottom:'1.25rem',flexWrap:'wrap'}}>
                  {participants.filter(p=>results[p.id]).map(p=><button key={p.id} onClick={()=>setActiveResultTab(p.id)} style={{flex:'1 0 auto',padding:'0.65rem 1rem',border:'none',borderRight:`1px solid ${C.border}`,background:activeResultTab===p.id?'#f0f5f2':'transparent',color:activeResultTab===p.id?C.primary:C.muted,fontWeight:activeResultTab===p.id?500:400,fontSize:'0.82rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>{p.label}</button>)}
                  <button onClick={()=>setActiveResultTab('synthesis')} style={{flex:'1 0 auto',padding:'0.65rem 1rem',border:'none',borderRight:`1px solid ${C.border}`,background:activeResultTab==='synthesis'?'#f0ede8':'transparent',color:activeResultTab==='synthesis'?C.accent:C.muted,fontWeight:activeResultTab==='synthesis'?500:400,fontSize:'0.82rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>◈ Synthesis</button>
                  <button onClick={()=>setActiveResultTab('charts')} style={{flex:'1 0 auto',padding:'0.65rem 1rem',border:'none',background:activeResultTab==='charts'?'#f0ede8':'transparent',color:activeResultTab==='charts'?'#4A3DAF':C.muted,fontWeight:activeResultTab==='charts'?500:400,fontSize:'0.82rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>📈 Charts</button>
                </div>
                {activeResultTab!=='synthesis'&&activeResultTab!=='charts'&&results[activeResultTab]&&(()=>{
                  const p=participants.find(x=>x.id===activeResultTab);const chartData=getChartData(activeResultTab);
                  return(<div>
                    <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:'1rem'}}>
                      <div><h3 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.35rem',color:C.primary,margin:0}}>{p?.label}</h3><p style={{color:C.muted,fontSize:'0.78rem',margin:'0.1rem 0 0'}}>{(p?.files||[]).map(f=>f.dataType).filter((v,i,a)=>a.indexOf(v)===i).join(' · ')||'Data'} · {(p?.files||[]).filter(f=>f.text||f.pdfB64).length} source{(p?.files||[]).filter(f=>f.text||f.pdfB64).length!==1?'s':''}</p></div>
                      <div style={{display:'flex',gap:'0.4rem',flexWrap:'wrap'}}>
                        {/* View toggle */}
                        <div style={{display:'flex',border:`1px solid ${C.border}`,borderRadius:7,overflow:'hidden'}}>
                          <button onClick={()=>setParticipantView(pv=>({...pv,[p.id]:'analysis'}))} style={{padding:'0.4rem 0.7rem',border:'none',background:(participantView[p.id]||'analysis')==='analysis'?C.primary:'transparent',color:(participantView[p.id]||'analysis')==='analysis'?'#fff':C.muted,fontSize:'0.75rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>📄 Analysis</button>
                          <button onClick={()=>{ if(!codingSegments[p.id]) extractCodingSegs(p.id); else setParticipantView(pv=>({...pv,[p.id]:'coding'})); }} style={{padding:'0.4rem 0.7rem',border:'none',borderLeft:`1px solid ${C.border}`,background:participantView[p.id]==='coding'?'#1A5C9E':'transparent',color:participantView[p.id]==='coding'?'#fff':C.muted,fontSize:'0.75rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>
                            {extractingSegs[p.id]?'⟳ Extracting…':'📍 Coding'}
                          </button>
                        </div>
                        <button onClick={()=>suggestEmergentCodes(p.id)} disabled={loadingSuggestions[p.id]} style={{background:loadingSuggestions[p.id]?'transparent':'#f5f3ff',color:loadingSuggestions[p.id]?C.muted:'#4A3DAF',border:'1px solid #c4b5fd',borderRadius:7,padding:'0.4rem 0.8rem',fontSize:'0.75rem',cursor:loadingSuggestions[p.id]?'not-allowed':'pointer',fontFamily:"'DM Sans',sans-serif"}}>
                          {loadingSuggestions[p.id]?'⟳ Analysing…':'✨ Suggest codes'}
                        </button>
                      </div>
                    </div>
                    {/* Analysis view */}
                    {(participantView[activeResultTab]||'analysis')==='analysis' && (
                      <>
                        {chartData.length>0&&<div style={{background:C.surface,borderRadius:12,padding:'1.25rem',border:`1px solid ${C.border}`,marginBottom:'1.25rem'}}><p style={{fontSize:'0.72rem',fontWeight:500,color:C.muted,textTransform:'uppercase',letterSpacing:'0.07em',margin:'0 0 0.85rem'}}>Code frequency</p><ResponsiveContainer width="100%" height={155}><BarChart data={chartData} layout="vertical" margin={{left:85,right:20}}><XAxis type="number" tick={{fontSize:11}}/><YAxis type="category" dataKey="name" tick={{fontSize:11}} width={85}/><Tooltip contentStyle={{fontSize:12}}/><Bar dataKey="count" radius={[0,4,4,0]}>{chartData.map((_,i)=><Cell key={i} fill={`hsl(${160+i*12},45%,${35+i*2}%)`}/>)}</Bar></BarChart></ResponsiveContainer></div>}
                        <div style={{background:C.surface,borderRadius:12,padding:'1.5rem',border:`1px solid ${C.border}`,fontSize:'0.88rem',color:'#2c2c2c',lineHeight:1.7}}><MD text={results[activeResultTab]}/></div>
                        {/* Negative cases */}
                        <div style={{marginTop:'0.85rem'}}>
                          {negativeCases[activeResultTab]?(<div style={{background:'#fffbf0',border:'1px solid #e8c97a',borderRadius:10,padding:'1.25rem'}}><div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:'0.75rem'}}><h4 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.1rem',color:'#b8892a',margin:0}}>⚑ Negative Cases &amp; Deviant Segments</h4><button onClick={()=>setNegativeCases(p=>({...p,[activeResultTab]:undefined}))} style={{background:'transparent',border:'1px solid #e8c97a',borderRadius:6,padding:'2px 8px',fontSize:'0.72rem',color:'#b8892a',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Clear</button></div><div style={{fontSize:'0.88rem',lineHeight:1.7}}><MD text={negativeCases[activeResultTab]}/></div></div>
                          ):(<button onClick={()=>extractNegativeCases(activeResultTab)} disabled={!!loadingNegCase[activeResultTab]} style={{background:'transparent',border:'1px solid #e8c97a',borderRadius:7,padding:'0.5rem 1rem',fontSize:'0.82rem',color:'#b8892a',cursor:loadingNegCase[activeResultTab]?'not-allowed':'pointer',fontFamily:"'DM Sans',sans-serif",opacity:loadingNegCase[activeResultTab]?0.6:1}}>{loadingNegCase[activeResultTab]?'⟳ Flagging negative cases…':'⚑ Flag negative cases'}</button>)}
                        </div>
                      </>
                    )}
                    {/* Coding view */}
                    {participantView[activeResultTab]==='coding' && codingSegments[activeResultTab] && (
                      <div style={{background:C.surface,borderRadius:12,padding:'1.25rem',border:`1px solid ${C.border}`}}>
                        <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:'1rem'}}>
                          <h4 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.1rem',color:C.primary,margin:0}}>Segment-Level Coding</h4>
                          <button onClick={()=>extractCodingSegs(activeResultTab)} disabled={extractingSegs[activeResultTab]} style={{background:'transparent',border:`1px solid ${C.border}`,borderRadius:7,padding:'0.4rem 0.8rem',fontSize:'0.78rem',color:C.muted,cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>
                            {extractingSegs[activeResultTab]?'⟳ Re-extracting…':'⟳ Re-extract'}
                          </button>
                        </div>
                        <CodingView
                          participant={p}
                          fullText={getParticipantText(p)}
                          segments={codingSegments[activeResultTab]}
                          themes={activeCB?.themes||[]}
                          codes={(activeCB?.codes||[]).concat(extraForCB(selectedCodebookId))}
                          onAdd={seg=>addManualSeg(activeResultTab,seg)}
                          onUpdate={(id,changes)=>updateSeg(activeResultTab,id,changes)}
                          onRemove={id=>removeSeg(activeResultTab,id)}
                        />
                      </div>
                    )}
                    {/* Emergent suggestions */}
                    {emergentSuggestions[activeResultTab]&&(
                      <SuggestedCodesPanel
                        suggestions={emergentSuggestions[activeResultTab]}
                        themes={activeCB?.themes||[]}
                        onAdd={s=>{addSuggestedCode(s);}}
                        onAddAll={()=>(emergentSuggestions[activeResultTab]||[]).forEach(s=>addSuggestedCode(s))}
                        onDismiss={i=>dismissSuggestion(activeResultTab,i)}
                      />
                    )}

                  </div>);
                })()}
                {activeResultTab==='synthesis'&&(
                  <div>
                    {synthesis?<div style={{background:C.surface,borderRadius:12,padding:'1.75rem',border:`1px solid ${C.border}`}}>
                      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:'1.25rem'}}>
                        <h3 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.35rem',color:C.primary,margin:0}}>Cross-Participant Synthesis</h3>
                        <button onClick={exportWord} style={{background:C.primary,color:'#fff',border:'none',borderRadius:7,padding:'0.45rem 0.85rem',fontSize:'0.8rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>↓ Export Word Report</button>
                      </div>
                      <div style={{fontSize:'0.88rem',lineHeight:1.7}}><MD text={synthesis}/></div>
                      {!extractingIR&&!Object.keys(structuredCoding).length&&<div style={{marginTop:'1.5rem',paddingTop:'1rem',borderTop:`1px solid ${C.border}`}}><p style={{fontSize:'0.83rem',color:C.muted,margin:'0 0 0.75rem'}}>Ready for inter-rater reliability?</p><button onClick={extractStructuredCodes} style={{background:C.accent,color:'#fff',border:'none',borderRadius:8,padding:'0.65rem 1.4rem',fontSize:'0.88rem',fontWeight:500,cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Extract coded segments for κ →</button></div>}
                      {/* Cross-participant emergent suggestions */}
                      <div style={{marginTop:'1.25rem',paddingTop:'1rem',borderTop:`1px solid ${C.border}`,display:'flex',alignItems:'center',justifyContent:'space-between',flexWrap:'wrap',gap:'0.75rem'}}>
                        <div>
                          <p style={{fontSize:'0.83rem',fontWeight:500,color:'#4A3DAF',margin:0}}>✨ Cross-participant emergent patterns</p>
                          <p style={{fontSize:'0.75rem',color:C.muted,margin:'0.15rem 0 0'}}>What does the AI notice across all participants that isn't in the codebook?</p>
                        </div>
                        <button onClick={()=>suggestEmergentCodes('cross')} disabled={loadingSuggestions['cross']} style={{background:loadingSuggestions['cross']?'transparent':'#f5f3ff',color:loadingSuggestions['cross']?C.muted:'#4A3DAF',border:'1px solid #c4b5fd',borderRadius:7,padding:'0.45rem 0.9rem',fontSize:'0.8rem',cursor:loadingSuggestions['cross']?'not-allowed':'pointer',fontFamily:"'DM Sans',sans-serif"}}>
                          {loadingSuggestions['cross']?'⟳ Analysing all data…':'✨ Suggest cross-participant codes'}
                        </button>
                      </div>
                      {emergentSuggestions['cross']&&(
                        <SuggestedCodesPanel
                          suggestions={emergentSuggestions['cross']}
                          themes={activeCB?.themes||[]}
                          onAdd={s=>addSuggestedCode(s)}
                          onAddAll={()=>(emergentSuggestions['cross']||[]).forEach(s=>addSuggestedCode(s))}
                          onDismiss={i=>dismissSuggestion('cross',i)}
                        />
                      )}
                      {extractingIR&&<p style={{color:C.muted,fontSize:'0.83rem',marginTop:'1rem'}}>Extracting structured codes…</p>}


                    </div>:<div style={{background:C.surface,borderRadius:12,padding:'2.5rem',textAlign:'center',color:C.muted,border:`1px solid ${C.border}`}}><p>Synthesis is generated after all participants are analysed.{isAnalyzing?' In progress…':''}</p></div>}
                  </div>
                )}
                {activeResultTab==='charts'&&(
                  <VisualisationPanel
                    participants={participants.filter(p=>results[p.id])}
                    codingSegments={codingSegments}
                    activeCB={activeCB}
                    allParticipants={participants}
                  />
                )}
              </>
            )}
          </div>
        )}

        {/* ─── INTER-RATER ─── */}
        {activeTab==='interrater'&&(
          <div style={{animation:'fadeIn 0.3s ease'}}>
            <div style={{background:C.surface,borderRadius:12,padding:'1.5rem',border:`1px solid ${C.border}`,marginBottom:'1.25rem'}}>
              <h2 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.4rem',fontWeight:600,color:C.primary,margin:'0 0 0.35rem'}}>Inter-rater Reliability, Cohen's κ</h2>
              <p style={{color:C.muted,fontSize:'0.83rem',margin:0,lineHeight:1.6}}>Choose the code you would apply to each segment, then calculate κ. Only segments you have rated are counted, so unreviewed segments never inflate agreement. Benchmarks (Landis and Koch): above 0.80 almost perfect, 0.61 to 0.80 substantial, 0.41 to 0.60 moderate, below 0.41 fair or poor.</p>
              <label style={{display:'flex',alignItems:'flex-start',gap:'0.5rem',marginTop:'0.85rem',fontSize:'0.83rem',cursor:'pointer',lineHeight:1.5}}>
                <input type="checkbox" checked={blindMode} onChange={e=>setBlindMode(e.target.checked)} style={{marginTop:3}}/>
                <span><strong>Blind rating</strong> (recommended): the AI's code stays hidden until you have chosen your own, so you do not anchor on it.</span>
              </label>
            </div>
            {!Object.keys(structuredCoding).length?<div style={{background:C.surface,borderRadius:12,padding:'2.5rem',textAlign:'center',color:C.muted,border:`1px solid ${C.border}`}}><p style={{fontSize:'1rem',margin:0}}>No structured coding yet.</p><p style={{fontSize:'0.83rem',margin:'0.4rem 0 1.25rem'}}>Run analysis first, then click "Extract coded segments" from the Synthesis tab.</p><button onClick={()=>setActiveTab('results')} style={{background:C.primary,color:'#fff',border:'none',borderRadius:8,padding:'0.65rem 1.1rem',fontSize:'0.88rem',cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Go to Results →</button></div>
            :<>
              {(()=>{
                const ps=kappaStatsMap.pooled; const pk=ps?kappaLabel(ps.kappa):null;
                const conf=ps?Object.entries(ps.confusions||{}).sort((a,b)=>b[1]-a[1]).slice(0,4).map(([key,v])=>{const [a,h]=key.split('>');return `${irNameOf(a)} → ${irNameOf(h)} (${v})`;}):[];
                return(
                  <div style={{background:C.surface,borderRadius:12,padding:'1.25rem 1.5rem',border:`1px solid ${C.border}`,marginBottom:'1.25rem',display:'flex',justifyContent:'space-between',alignItems:'center',gap:'1rem',flexWrap:'wrap'}}>
                    <div style={{flex:1,minWidth:240}}>
                      <div style={{fontWeight:500,color:C.primary,fontSize:'0.95rem'}}>Pooled agreement across all participants</div>
                      {ps?<>
                        <div style={{fontSize:'0.85rem',color:C.muted,marginTop:'0.3rem',lineHeight:1.6}}>κ = <strong style={{color:pk.color}}>{ps.kappa.toFixed(3)}</strong> (95% CI {ps.ciLow.toFixed(2)} to {ps.ciHigh.toFixed(2)}), {pk.label.toLowerCase()} agreement, {(ps.po*100).toFixed(0)}% raw agreement, {ps.n} of {ps.total} segments rated</div>
                        {conf.length>0&&<div style={{fontSize:'0.77rem',color:C.muted,marginTop:'0.3rem'}}>Most frequent disagreements (AI → you): {conf.join(', ')}</div>}
                      </>:<div style={{fontSize:'0.83rem',color:C.muted,marginTop:'0.3rem'}}>Rate segments below, then calculate. The pooled figure is the one to report in your methods chapter.</div>}
                    </div>
                    <button onClick={calcPooledKappa} style={{background:C.accent,color:'#fff',border:'none',borderRadius:8,padding:'0.6rem 1.15rem',fontSize:'0.86rem',fontWeight:500,cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Calculate all and pooled κ</button>
                  </div>
                );
              })()}
              {participants.filter(p=>structuredCoding[p.id]).map(p=>{
                const segs=structuredCoding[p.id]||[]; const ratings=humanRatings[p.id]||{};
                const st=kappaStatsMap[p.id]; const k=kappaScores[p.id]; const ki=kappaLabel(k);
                const ratedN=segs.filter((_,i)=>ratings[i]!==undefined&&ratings[i]!=='').length;
                return(<div key={p.id} style={{background:C.surface,borderRadius:12,padding:'1.5rem',border:`1px solid ${C.border}`,marginBottom:'1.25rem'}}>
                  <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:'1rem',marginBottom:'0.75rem',flexWrap:'wrap'}}>
                    <div>
                      <h3 style={{fontFamily:"'Cormorant Garamond',serif",fontSize:'1.25rem',fontWeight:600,color:C.primary,margin:0}}>{p.label}</h3>
                      <p style={{fontSize:'0.78rem',color:C.muted,margin:'0.2rem 0 0',lineHeight:1.5}}>{ratedN} of {segs.length} segments rated{ratedN<segs.length?'. Unrated segments are left out of κ.':'.'}{ratedN>0&&ratedN<20?' With fewer than 20 rated segments the interval is wide, so treat κ as indicative.':''}</p>
                    </div>
                    {k!==undefined&&k!==null&&<div style={{textAlign:'right'}}>
                      <div style={{fontSize:'1.5rem',fontWeight:700,color:ki.color,fontFamily:"'Cormorant Garamond',serif"}}>κ = {k.toFixed(3)}</div>
                      <div style={{fontSize:'0.75rem',color:ki.color}}>{ki.label} agreement{st?`, 95% CI ${st.ciLow.toFixed(2)} to ${st.ciHigh.toFixed(2)}`:''}</div>
                      {st?<div style={{fontSize:'0.72rem',color:C.muted}}>{(st.po*100).toFixed(0)}% raw agreement on {st.n} rated</div>:<div style={{fontSize:'0.72rem',color:'#b45309'}}>Recalculate for interval and rated count</div>}
                    </div>}
                  </div>
                  <div style={{overflowX:'auto'}}>
                    <table style={{width:'100%',borderCollapse:'collapse',fontSize:'0.81rem'}}>
                      <thead><tr>{['#','Segment','AI code','Your code'].map(h=><th key={h} style={{background:'#1f2d3d',color:'#fff',padding:'0.5rem 0.7rem',textAlign:'left',fontWeight:600,fontSize:'0.73rem'}}>{h}</th>)}</tr></thead>
                      <tbody>{segs.map((s,i)=>{
                        const hr=ratings[i]; const rated=hr!==undefined&&hr!=='';
                        const agreed=rated&&String(hr)===String(s.codeId);
                        const hidden=blindMode&&!rated;
                        const setRating=v=>setHumanRatings(prev=>({...prev,[p.id]:{...(prev[p.id]||{}),[i]:v}}));
                        return(<tr key={i} style={{background:i%2===0?'#fafafa':'#fff',borderBottom:`1px solid ${C.border}`}}>
                          <td style={{padding:'0.5rem 0.7rem',color:C.muted,width:28}}>{i+1}</td>
                          <td style={{padding:'0.5rem 0.7rem',fontStyle:'italic',color:'#4a5568',maxWidth:250}}>"{s.segment}"</td>
                          <td style={{padding:'0.5rem 0.7rem',fontWeight:500,color:hidden?C.muted:C.primary,whiteSpace:'nowrap'}}>{hidden?'hidden until you rate':s.codeName}</td>
                          <td style={{padding:'0.5rem 0.7rem'}}><div style={{display:'flex',gap:'0.4rem',flexWrap:'wrap',alignItems:'center'}}>
                            {!blindMode&&<button onClick={()=>setRating(String(s.codeId))} style={{padding:'2px 9px',borderRadius:5,border:`1px solid ${agreed?'#15803d':C.border}`,background:agreed?'#f0fdf4':'transparent',color:agreed?'#15803d':C.muted,fontSize:'0.73rem',cursor:'pointer'}}>✓ Agree</button>}
                            <select value={rated?String(hr):''} onChange={e=>setRating(e.target.value)} style={{padding:'2px 5px',border:`1px solid ${C.border}`,borderRadius:5,fontSize:'0.73rem',fontFamily:"'DM Sans',sans-serif",background:rated?(agreed?'#f0fdf4':'#fff7ed'):'transparent',outline:'none',cursor:'pointer',maxWidth:220}}>
                              <option value="">Choose code…</option>
                              {rated&&!irCodes.some(c=>String(c.id)===String(hr))&&<option value={String(hr)}>{irNameOf(hr)}</option>}
                              {irCodes.map(c=><option key={c.id} value={String(c.id)}>[{c.id}] {c.name}</option>)}
                            </select>
                            {rated&&<span style={{fontSize:'0.7rem',color:agreed?'#15803d':'#b45309'}}>{agreed?'agrees':'differs'}</span>}
                          </div></td>
                        </tr>);
                      })}</tbody>
                    </table>
                  </div>
                  <div style={{marginTop:'1rem',display:'flex',justifyContent:'flex-end'}}><button onClick={()=>calcKappa(p.id)} style={{background:C.primary,color:'#fff',border:'none',borderRadius:8,padding:'0.6rem 1.25rem',fontSize:'0.88rem',fontWeight:500,cursor:'pointer',fontFamily:"'DM Sans',sans-serif"}}>Calculate κ for {p.label}</button></div>
                </div>);
              })}
            </>}
          </div>
        )}

        {/* ─── MEMOS ─── */}
        {activeTab==='memos'&&(
          <MemoPanel
            memos={memos}
            participants={participants}
            activeCB={activeCB}
            onAdd={addMemo}
            onEdit={editMemo}
            onDelete={deleteMemo}
            pendingMemo={pendingMemo}
            onClearPending={()=>setPendingMemo(null)}
          />
        )}

        {/* ─── AUDIT ─── */}
        {activeTab==='audit'&&(
          <AuditTrail
            entries={auditLog}
            onExportCSV={()=>{
              const wb=XLSX.utils.book_new();
              const rows=[['Timestamp','Category','Action','Description','Details','Researcher']];
              auditLog.forEach(e=>rows.push([new Date(e.timestamp).toLocaleString('en-GB'),e.category,e.action,e.description,JSON.stringify(e.details||{}),e.researcher||'']));
              XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),'Audit Trail');
              XLSX.writeFile(wb,`${(projectName||'qrp').replace(/[^a-z0-9]/gi,'_')}-audit.xlsx`);
            }}
            onClear={()=>setAuditLog([])}
          />
        )}
        {error&&activeTab!=='results'&&<div style={{background:'#fdf0f0',border:'1px solid #f0c0c0',borderRadius:8,padding:'0.75rem 1rem',color:'#8b1a1a',fontSize:'0.85rem',marginTop:'1rem'}}>{error}</div>}
      </div>
    </div>
  );
}
