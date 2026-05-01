import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

// ─── Brand tokens (Analysis Prime) ────────────────────────────────────────────
const T = {
  navy:    "#002B5C",
  blue:    "#0070D2",
  blueD:   "#0058A8",
  blueL:   "#EFF5FF",
  gold:    "#F0A500",
  goldL:   "#FFF8E7",
  bg:      "#F4F6F9",
  white:   "#FFFFFF",
  border:  "#D8E2F0",
  txt:     "#1A2B4A",
  txt2:    "#5A6E8A",
  txt3:    "#8A9BB0",
  success: "#0A7C42",
  successL:"#F0FDF4",
  pink:    "#C03070",
  pinkL:   "#FFF0F7",
  cyan:    "#0891B2",
  cyanL:   "#F0FDFB",
};

// ─── Date format options ───────────────────────────────────────────────────────
const DATE_FORMATS = [
  { value:"YYYY-MM",    label:"YYYY-MM       (2024-03)" },
  { value:"MM/YYYY",    label:"MM/YYYY       (03/2024)" },
  { value:"Mon YYYY",   label:"Mon YYYY      (Mar 2024)" },
  { value:"YYYY/MM/DD", label:"YYYY/MM/DD    (2024/03/01)" },
  { value:"MM/DD/YYYY", label:"MM/DD/YYYY    (03/01/2024)" },
  { value:"DD/MM/YYYY", label:"DD/MM/YYYY    (01/03/2024)" },
  { value:"DD.MM.YYYY", label:"DD.MM.YYYY    (01.03.2024)" },
  { value:"YYYYMM",     label:"YYYYMM        (202403)" },
];

const CY = new Date().getFullYear();

// ─── General parameters ────────────────────────────────────────────────────────
const PARAMS_DEF = [
  { key:"rows",             label:"Number of Rows",         type:"number", default:500,       min:1,    max:5000 },
  { key:"format",           label:"Output Format",           type:"select", default:"xlsx",    options:["xlsx","csv","json","table"] },
  { key:"dateGranularity",  label:"Date Granularity",        type:"select", default:"Month",   options:["Year","Quarter","Month","Week"] },
  { key:"dateFormat",       label:"Date Format",             type:"select", default:"YYYY-MM", options:DATE_FORMATS.map(d=>d.value), optionLabels:DATE_FORMATS.map(d=>d.label) },
  { key:"dateHorizonStart", label:"Horizon Start (YYYY)",    type:"number", default:CY-2,      min:2000, max:2099 },
  { key:"dateHorizonEnd",   label:"Horizon End (YYYY)",      type:"number", default:CY,        min:2000, max:2099 },
  { key:"locale",           label:"Locale / Currency",       type:"select", default:"en-US",   options:["en-US","en-GB","fr-FR","de-DE","ja-JP","es-ES"] },
  { key:"seed",             label:"Seed",                    type:"text",   default:"",        placeholder:"optional, e.g. 42",
    tooltip:"Locks the random generator to a fixed starting point. Same seed + settings = identical dataset every time. Great for reproducible demos and team collaboration." },
  { key:"nullRate",         label:"Null Rate (%)",           type:"number", default:0,         min:0,    max:50,
    tooltip:"Percentage of non-mandatory fields randomly set to null per row. 0% = complete data. 5–15% = realistic gaps. 20–50% = sparse/poor-quality data. Mandatory dims are never nulled." },
  { key:"includeId",        label:"Include ID column",       type:"toggle", default:false },
  { key:"includeLocation",  label:"Include Location dim",    type:"toggle", default:false },
];

const LOCALE_CCY = { "en-US":"USD","en-GB":"GBP","fr-FR":"EUR","de-DE":"EUR","ja-JP":"JPY","es-ES":"EUR" };
const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

// ─── Fixed dimension pools ─────────────────────────────────────────────────────
const FIXED_DIMS = {
  account: [
    {id:"4000",desc:"Revenue"},{id:"4100",desc:"Service Revenue"},{id:"4200",desc:"Product Revenue"},
    {id:"4300",desc:"Other Income"},{id:"5000",desc:"COGS"},{id:"5100",desc:"Direct Labor"},
    {id:"5200",desc:"Materials"},{id:"5300",desc:"Overhead"},{id:"6000",desc:"OpEx"},
    {id:"6100",desc:"Salaries"},{id:"6200",desc:"Marketing"},{id:"6300",desc:"R&D"},
    {id:"6400",desc:"G&A"},{id:"7000",desc:"Non-Operating"},{id:"7100",desc:"Depreciation"},
    {id:"7200",desc:"Amortization"},{id:"8000",desc:"Interest Expense"},{id:"8100",desc:"Tax Expense"},
    {id:"9000",desc:"Net Income"},
  ],
  profit_center: [
    {id:"PC-100",desc:"North America"},{id:"PC-200",desc:"EMEA"},{id:"PC-300",desc:"APAC"},
    {id:"PC-400",desc:"LATAM"},{id:"PC-500",desc:"Enterprise"},{id:"PC-600",desc:"SMB"},
    {id:"PC-700",desc:"Consumer"},{id:"PC-800",desc:"Government"},
  ],
  cost_center: [
    {id:"CC-1010",desc:"Engineering"},{id:"CC-1020",desc:"Product"},{id:"CC-1030",desc:"Design"},
    {id:"CC-2010",desc:"Sales"},{id:"CC-2020",desc:"Marketing"},{id:"CC-2030",desc:"Partnerships"},
    {id:"CC-3010",desc:"Finance"},{id:"CC-3020",desc:"Legal"},{id:"CC-3030",desc:"HR"},
    {id:"CC-4010",desc:"IT"},{id:"CC-4020",desc:"Facilities"},{id:"CC-4030",desc:"Security"},
    {id:"CC-5010",desc:"Operations"},{id:"CC-5020",desc:"Supply Chain"},{id:"CC-5030",desc:"Customer Success"},
  ],
  version: [
    {id:"public.Actual",desc:"Actuals"},
    {id:"public.Budget",desc:"Budget"},
    {id:"public.Forecast",desc:"Forecast"},
  ],
};

// ─── Location pool ─────────────────────────────────────────────────────────────
const LOCATIONS = [
  {city:"New York",state_province:"New York",country:"United States"},
  {city:"Los Angeles",state_province:"California",country:"United States"},
  {city:"Chicago",state_province:"Illinois",country:"United States"},
  {city:"Houston",state_province:"Texas",country:"United States"},
  {city:"San Francisco",state_province:"California",country:"United States"},
  {city:"Seattle",state_province:"Washington",country:"United States"},
  {city:"Boston",state_province:"Massachusetts",country:"United States"},
  {city:"Atlanta",state_province:"Georgia",country:"United States"},
  {city:"Dallas",state_province:"Texas",country:"United States"},
  {city:"Miami",state_province:"Florida",country:"United States"},
  {city:"Austin",state_province:"Texas",country:"United States"},
  {city:"Denver",state_province:"Colorado",country:"United States"},
  {city:"Minneapolis",state_province:"Minnesota",country:"United States"},
  {city:"Portland",state_province:"Oregon",country:"United States"},
  {city:"Phoenix",state_province:"Arizona",country:"United States"},
  {city:"Philadelphia",state_province:"Pennsylvania",country:"United States"},
  {city:"San Diego",state_province:"California",country:"United States"},
  {city:"San Antonio",state_province:"Texas",country:"United States"},
  {city:"Toronto",state_province:"Ontario",country:"Canada"},
  {city:"Vancouver",state_province:"British Columbia",country:"Canada"},
  {city:"Montreal",state_province:"Quebec",country:"Canada"},
  {city:"Calgary",state_province:"Alberta",country:"Canada"},
  {city:"Ottawa",state_province:"Ontario",country:"Canada"},
  {city:"London",state_province:"England",country:"United Kingdom"},
  {city:"Manchester",state_province:"England",country:"United Kingdom"},
  {city:"Birmingham",state_province:"England",country:"United Kingdom"},
  {city:"Edinburgh",state_province:"Scotland",country:"United Kingdom"},
  {city:"Cardiff",state_province:"Wales",country:"United Kingdom"},
  {city:"Berlin",state_province:"Berlin",country:"Germany"},
  {city:"Munich",state_province:"Bavaria",country:"Germany"},
  {city:"Hamburg",state_province:"Hamburg",country:"Germany"},
  {city:"Frankfurt",state_province:"Hesse",country:"Germany"},
  {city:"Cologne",state_province:"North Rhine-Westphalia",country:"Germany"},
  {city:"Paris",state_province:"Île-de-France",country:"France"},
  {city:"Lyon",state_province:"Auvergne-Rhône-Alpes",country:"France"},
  {city:"Marseille",state_province:"Provence-Alpes-Côte d'Azur",country:"France"},
  {city:"Tokyo",state_province:"Tokyo",country:"Japan"},
  {city:"Osaka",state_province:"Osaka",country:"Japan"},
  {city:"Yokohama",state_province:"Kanagawa",country:"Japan"},
  {city:"Nagoya",state_province:"Aichi",country:"Japan"},
  {city:"Sydney",state_province:"New South Wales",country:"Australia"},
  {city:"Melbourne",state_province:"Victoria",country:"Australia"},
  {city:"Brisbane",state_province:"Queensland",country:"Australia"},
  {city:"Perth",state_province:"Western Australia",country:"Australia"},
  {city:"Singapore",state_province:"Central Region",country:"Singapore"},
  {city:"Hong Kong",state_province:"Hong Kong Island",country:"Hong Kong"},
  {city:"Seoul",state_province:"Seoul",country:"South Korea"},
  {city:"Mumbai",state_province:"Maharashtra",country:"India"},
  {city:"Bangalore",state_province:"Karnataka",country:"India"},
  {city:"Shanghai",state_province:"Shanghai",country:"China"},
  {city:"Beijing",state_province:"Beijing",country:"China"},
  {city:"São Paulo",state_province:"São Paulo",country:"Brazil"},
  {city:"Mexico City",state_province:"Mexico City",country:"Mexico"},
  {city:"Buenos Aires",state_province:"Buenos Aires",country:"Argentina"},
  {city:"Bogotá",state_province:"Bogotá D.C.",country:"Colombia"},
  {city:"Santiago",state_province:"Santiago Metropolitan",country:"Chile"},
  {city:"Dubai",state_province:"Dubai",country:"United Arab Emirates"},
  {city:"Riyadh",state_province:"Riyadh",country:"Saudi Arabia"},
  {city:"Johannesburg",state_province:"Gauteng",country:"South Africa"},
  {city:"Nairobi",state_province:"Nairobi County",country:"Kenya"},
];

// ─── Master data hierarchy definitions ────────────────────────────────────────
const MASTER_DATA_DEFS = {
  account: {
    label:"Chart of Accounts", icon:"📒", color:T.gold,
    description:"4-level: Total → Category → Sub-category → Account",
    generate: () => {
      const tree = [
        {id:"TOTAL",  desc:"Total",           parent_id:null,    level:1,level_name:"Total",       account_type:"Summary"},
        {id:"4000",   desc:"Revenue",          parent_id:"TOTAL", level:2,level_name:"Category",    account_type:"Income"},
        {id:"5000",   desc:"COGS",             parent_id:"TOTAL", level:2,level_name:"Category",    account_type:"Expense"},
        {id:"6000",   desc:"OpEx",             parent_id:"TOTAL", level:2,level_name:"Category",    account_type:"Expense"},
        {id:"7000",   desc:"Non-Operating",    parent_id:"TOTAL", level:2,level_name:"Category",    account_type:"Expense"},
        {id:"9000",   desc:"Net Income",       parent_id:"TOTAL", level:2,level_name:"Category",    account_type:"Summary"},
        {id:"4100",   desc:"Service Revenue",  parent_id:"4000",  level:3,level_name:"Sub-category",account_type:"Income"},
        {id:"4200",   desc:"Product Revenue",  parent_id:"4000",  level:3,level_name:"Sub-category",account_type:"Income"},
        {id:"4300",   desc:"Other Income",     parent_id:"4000",  level:3,level_name:"Sub-category",account_type:"Income"},
        {id:"5100",   desc:"Direct Labor",     parent_id:"5000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"5200",   desc:"Materials",        parent_id:"5000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"5300",   desc:"Overhead",         parent_id:"5000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"6100",   desc:"Salaries",         parent_id:"6000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"6200",   desc:"Marketing",        parent_id:"6000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"6300",   desc:"R&D",              parent_id:"6000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"6400",   desc:"G&A",              parent_id:"6000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"7100",   desc:"Depreciation",     parent_id:"7000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"7200",   desc:"Amortization",     parent_id:"7000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"8000",   desc:"Interest Expense", parent_id:"7000",  level:3,level_name:"Sub-category",account_type:"Expense"},
        {id:"8100",   desc:"Tax Expense",      parent_id:"7000",  level:3,level_name:"Sub-category",account_type:"Expense"},
      ];
      return tree.map((r,i)=>({row_id:i+1,...r,is_leaf:!tree.some(x=>x.parent_id===r.id),is_active:true}));
    },
  },
  profit_center: {
    label:"Profit Center", icon:"🏢", color:T.blue,
    description:"3-level: Global → Division → Region/Segment",
    generate: () => {
      const rows = [
        {id:"GBL",    desc:"Global",        parent_id:null,     level:1,level_name:"Global",  region:"All"},
        {id:"PC-GEO", desc:"Geographic",    parent_id:"GBL",    level:2,level_name:"Division",region:"All"},
        {id:"PC-SEG", desc:"Segment",       parent_id:"GBL",    level:2,level_name:"Division",region:"All"},
        {id:"PC-100", desc:"North America", parent_id:"PC-GEO", level:3,level_name:"Region",  region:"Americas"},
        {id:"PC-200", desc:"EMEA",          parent_id:"PC-GEO", level:3,level_name:"Region",  region:"EMEA"},
        {id:"PC-300", desc:"APAC",          parent_id:"PC-GEO", level:3,level_name:"Region",  region:"APAC"},
        {id:"PC-400", desc:"LATAM",         parent_id:"PC-GEO", level:3,level_name:"Region",  region:"Americas"},
        {id:"PC-500", desc:"Enterprise",    parent_id:"PC-SEG", level:3,level_name:"Segment", region:"All"},
        {id:"PC-600", desc:"SMB",           parent_id:"PC-SEG", level:3,level_name:"Segment", region:"All"},
        {id:"PC-700", desc:"Consumer",      parent_id:"PC-SEG", level:3,level_name:"Segment", region:"All"},
        {id:"PC-800", desc:"Government",    parent_id:"PC-SEG", level:3,level_name:"Segment", region:"All"},
      ];
      return rows.map((r,i)=>({row_id:i+1,...r,is_leaf:!rows.some(x=>x.parent_id===r.id),is_active:true}));
    },
  },
  cost_center: {
    label:"Cost Center", icon:"💼", color:T.success,
    description:"4-level: Corporate → Division → Department → Team",
    generate: () => {
      const rows = [
        {id:"CORP",     desc:"Corporate",             parent_id:null,      level:1,level_name:"Corporate", department_head:"CEO"},
        {id:"DIV-ENG",  desc:"Engineering & Product", parent_id:"CORP",    level:2,level_name:"Division",  department_head:"CTO"},
        {id:"DIV-GTM",  desc:"Go To Market",          parent_id:"CORP",    level:2,level_name:"Division",  department_head:"CRO"},
        {id:"DIV-G&A",  desc:"General & Admin",       parent_id:"CORP",    level:2,level_name:"Division",  department_head:"COO"},
        {id:"DIV-OPS",  desc:"Operations",            parent_id:"CORP",    level:2,level_name:"Division",  department_head:"COO"},
        {id:"CC-1010",  desc:"Engineering",           parent_id:"DIV-ENG", level:3,level_name:"Department",department_head:"VP Engineering"},
        {id:"CC-1020",  desc:"Product",               parent_id:"DIV-ENG", level:3,level_name:"Department",department_head:"VP Product"},
        {id:"CC-1030",  desc:"Design",                parent_id:"DIV-ENG", level:3,level_name:"Department",department_head:"VP Design"},
        {id:"CC-2010",  desc:"Sales",                 parent_id:"DIV-GTM", level:3,level_name:"Department",department_head:"VP Sales"},
        {id:"CC-2020",  desc:"Marketing",             parent_id:"DIV-GTM", level:3,level_name:"Department",department_head:"VP Marketing"},
        {id:"CC-2030",  desc:"Partnerships",          parent_id:"DIV-GTM", level:3,level_name:"Department",department_head:"VP Partnerships"},
        {id:"CC-3010",  desc:"Finance",               parent_id:"DIV-G&A", level:3,level_name:"Department",department_head:"CFO"},
        {id:"CC-3020",  desc:"Legal",                 parent_id:"DIV-G&A", level:3,level_name:"Department",department_head:"General Counsel"},
        {id:"CC-3030",  desc:"HR",                    parent_id:"DIV-G&A", level:3,level_name:"Department",department_head:"CHRO"},
        {id:"CC-4010",  desc:"IT",                    parent_id:"DIV-G&A", level:3,level_name:"Department",department_head:"CIO"},
        {id:"CC-4020",  desc:"Facilities",            parent_id:"DIV-G&A", level:3,level_name:"Department",department_head:"Facilities Director"},
        {id:"CC-4030",  desc:"Security",              parent_id:"DIV-G&A", level:3,level_name:"Department",department_head:"CISO"},
        {id:"CC-5010",  desc:"Operations",            parent_id:"DIV-OPS", level:3,level_name:"Department",department_head:"VP Operations"},
        {id:"CC-5020",  desc:"Supply Chain",          parent_id:"DIV-OPS", level:3,level_name:"Department",department_head:"VP Supply Chain"},
        {id:"CC-5030",  desc:"Customer Success",      parent_id:"DIV-OPS", level:3,level_name:"Department",department_head:"VP Customer Success"},
        {id:"CC-1010A", desc:"Backend Engineering",   parent_id:"CC-1010", level:4,level_name:"Team",       department_head:"Eng Manager"},
        {id:"CC-1010B", desc:"Frontend Engineering",  parent_id:"CC-1010", level:4,level_name:"Team",       department_head:"Eng Manager"},
        {id:"CC-1020A", desc:"Product Management",    parent_id:"CC-1020", level:4,level_name:"Team",       department_head:"Product Director"},
        {id:"CC-1020B", desc:"Product Design",        parent_id:"CC-1020", level:4,level_name:"Team",       department_head:"Design Director"},
        {id:"CC-2010A", desc:"Enterprise Sales",      parent_id:"CC-2010", level:4,level_name:"Team",       department_head:"Sales Director"},
        {id:"CC-2010B", desc:"SMB Sales",             parent_id:"CC-2010", level:4,level_name:"Team",       department_head:"Sales Director"},
        {id:"CC-2020A", desc:"Demand Generation",     parent_id:"CC-2020", level:4,level_name:"Team",       department_head:"Marketing Director"},
        {id:"CC-2020B", desc:"Brand & Content",       parent_id:"CC-2020", level:4,level_name:"Team",       department_head:"Marketing Director"},
      ];
      return rows.map((r,i)=>({row_id:i+1,...r,is_leaf:!rows.some(x=>x.parent_id===r.id),is_active:true}));
    },
  },
  version: {
    label:"Version / Scenario", icon:"📋", color:"#7C3AED",
    description:"Flat list with version type, scenario, and lock status",
    generate: () => [
      {row_id:1,id:"public.Actual",  desc:"Actuals", version_type:"Actual",  scenario:"Base",is_locked:true, is_default:true, display_order:1},
      {row_id:2,id:"public.Budget",  desc:"Budget",  version_type:"Plan",    scenario:"Base",is_locked:true, is_default:false,display_order:2},
      {row_id:3,id:"public.Forecast",desc:"Forecast",version_type:"Forecast",scenario:"Base",is_locked:false,is_default:false,display_order:3},
    ],
  },
  location: {
    label:"Location", icon:"📍", color:T.cyan,
    description:"4-level: World → Country → State/Province → City",
    generate: () => {
      const world = {id:"WORLD",desc:"World",parent_id:null,level:1,level_name:"World"};
      const countries=[],states=[],cities=[];
      const seenC=new Set(),seenS=new Set();
      LOCATIONS.forEach((loc,i)=>{
        const cId=`CTY-${loc.country.replace(/[\s']/g,"-").slice(0,10).toUpperCase()}`;
        if(!seenC.has(loc.country)){seenC.add(loc.country);countries.push({id:cId,desc:loc.country,parent_id:"WORLD",level:2,level_name:"Country"});}
        const sKey=`${loc.country}|${loc.state_province}`;
        const sId=`ST-${loc.state_province.replace(/[\s']/g,"-").slice(0,10).toUpperCase()}-${countries.findIndex(c=>c.desc===loc.country)+1}`;
        if(!seenS.has(sKey)){seenS.add(sKey);states.push({id:sId,desc:loc.state_province,parent_id:cId,level:3,level_name:"State/Province",country:loc.country});}
        const st=states.find(s=>s.desc===loc.state_province&&s.country===loc.country);
        cities.push({id:`CITY-${String(i+1).padStart(3,"0")}`,desc:loc.city,parent_id:st?.id||"",level:4,level_name:"City",state_province:loc.state_province,country:loc.country});
      });
      return [world,...countries,...states,...cities].map((r,i)=>({row_id:i+1,...r,is_active:true}));
    },
  },
};

// ─── Use case suggestions ──────────────────────────────────────────────────────
const USE_CASES = ["P&L reporting","Budget vs Actual","Sales performance","Cost analysis","Headcount planning","Revenue forecasting","OPEX tracking","Project financials","SaaS metrics","Retail analytics"];

// ─── Date formatter ────────────────────────────────────────────────────────────
function formatDate(year,month,fmt){
  const mm=String(month).padStart(2,"0"),dd="01",mon=MONTHS[month-1];
  switch(fmt){
    case"YYYY-MM":    return`${year}-${mm}`;
    case"MM/YYYY":    return`${mm}/${year}`;
    case"Mon YYYY":   return`${mon} ${year}`;
    case"YYYY/MM/DD": return`${year}/${mm}/${dd}`;
    case"MM/DD/YYYY": return`${mm}/${dd}/${year}`;
    case"DD/MM/YYYY": return`${dd}/${mm}/${year}`;
    case"DD.MM.YYYY": return`${dd}.${mm}.${year}`;
    case"YYYYMM":     return`${year}${mm}`;
    default:          return`${year}-${mm}`;
  }
}

// ─── Date horizon builder ──────────────────────────────────────────────────────
function buildHorizon(sy,ey,gran,fmt){
  const spine=[];
  const s=Math.min(sy,ey),e=Math.max(sy,ey);
  if(gran==="Year"){
    for(let y=s;y<=e;y++) spine.push({fiscal_year:y,period:String(y),period_label:String(y),quarter:null});
  } else if(gran==="Quarter"){
    for(let y=s;y<=e;y++) for(let q=1;q<=4;q++) spine.push({fiscal_year:y,period:`Q${q} ${y}`,period_label:`Q${q} ${y}`,quarter:`Q${q} ${y}`});
  } else if(gran==="Month"){
    for(let y=s;y<=e;y++) for(let m=1;m<=12;m++) spine.push({fiscal_year:y,period:formatDate(y,m,fmt),period_label:`${MONTHS[m-1]} ${y}`,quarter:`Q${Math.ceil(m/3)} ${y}`});
  } else if(gran==="Week"){
    for(let y=s;y<=e;y++) for(let w=1;w<=52;w++){const ws=String(w).padStart(2,"0");spine.push({fiscal_year:y,period:`${y}-W${ws}`,period_label:`Week ${ws}, ${y}`,quarter:`Q${Math.ceil(w/13)} ${y}`});}
  }
  return spine;
}

// ─── PRNG (seeded LCG) ────────────────────────────────────────────────────────
function mkRand(seed){
  let s=typeof seed==="number"?seed:12345;
  const r=()=>{s=(s*1664525+1013904223)&0xffffffff;return(s>>>0)/0xffffffff;};
  // OPT: integer math rounding — avoids toFixed/parseFloat (~40% faster per float)
  r.flt=(a,b,d=2)=>{const f=10**d;return Math.round((r()*(b-a)+a)*f)/f;};
  r.int=(a,b)=>Math.floor(r()*(b-a+1))+a;
  r.pick=arr=>arr[Math.floor(r()*arr.length)];
  r.maybe=(v,rate)=>(rate>0&&r()*100<rate)?null:v;
  return r;
}

// ─── Core data generator (returns plan object for row-by-row building) ─────────
function makeGeneratorPlan(useCase,params,customDims){
  const count   = Math.min(parseInt(params.rows)||500,5000);
  const nullRate= parseFloat(params.nullRate)||0;
  const seedVal = params.seed?parseInt(params.seed):Math.floor(Math.random()*99999);
  const rng     = mkRand(seedVal);
  const currency= LOCALE_CCY[params.locale]||"USD";
  const dateFmt = params.dateFormat||"YYYY-MM";
  const gran    = params.dateGranularity||"Month";
  const sy      = parseInt(params.dateHorizonStart)||(CY-2);
  const ey      = parseInt(params.dateHorizonEnd)||CY;
  const spine   = buildHorizon(sy,ey,gran,dateFmt);
  const spineLen= spine.length;

  // OPT: pre-process custom dims once (avoid split/trim/regex inside hot loop)
  const prepDims = customDims
    .filter(d=>d.name.trim()&&d.values.trim())
    .map(d=>({
      key:  d.name.trim().toLowerCase().replace(/\s+/g,"_"),
      vals: d.values.split(",").map(v=>v.trim()).filter(Boolean),
      split:d.values.split(",").map(v=>v.trim()).some(v=>/^[\w-]+\s+.+$/.test(v)),
    }));

  // OPT: hoist all flags out of the hot loop
  const withId  = !!params.includeId;
  const withLoc = !!params.includeLocation;
  const withQ   = gran!=="Year";
  const doNull  = nullRate>0;

  // OPT: resolve use-case branch once, not per row
  const uc=useCase.toLowerCase();
  const UCB=
    (uc.includes("p&l")||uc.includes("revenue")||uc.includes("budget")||uc.includes("forecast")||uc.includes("opex")||uc.includes("cost")||uc.includes("financial"))?"financial":
    (uc.includes("sales")||uc.includes("saas")||uc.includes("retail"))?"sales":
    (uc.includes("headcount")||uc.includes("hr")||uc.includes("people")||uc.includes("employee"))?"headcount":
    uc.includes("project")?"project":"generic";

  const buildRow=(i)=>{
    const p=spine[Math.floor(rng()*spineLen)];
    const row={};
    if(withId) row.id=i+1;
    // Time dims
    row.fiscal_year=p.fiscal_year; row.period=p.period; row.period_label=p.period_label;
    if(withQ) row.quarter=p.quarter;
    // Fixed dims — always _id + _desc split
    const ac=rng.pick(FIXED_DIMS.account);     row.account_id=ac.id;       row.account_desc=ac.desc;
    const pc=rng.pick(FIXED_DIMS.profit_center);row.profit_center_id=pc.id; row.profit_center_desc=pc.desc;
    const cc=rng.pick(FIXED_DIMS.cost_center);  row.cost_center_id=cc.id;   row.cost_center_desc=cc.desc;
    const ve=rng.pick(FIXED_DIMS.version);      row.version_id=ve.id;       row.version_desc=ve.desc;
    row.currency=currency;
    // Optional location
    if(withLoc){const l=rng.pick(LOCATIONS);row.city=l.city;row.state_province=l.state_province;row.country=l.country;}
    // Custom dims (pre-processed, no string ops per row)
    for(const d of prepDims){
      const chosen=doNull?rng.maybe(rng.pick(d.vals),nullRate):rng.pick(d.vals);
      if(d.split&&chosen){
        const si=chosen.indexOf(" ");
        if(si>0){row[`${d.key}_id`]=chosen.slice(0,si);row[`${d.key}_desc`]=chosen.slice(si+1);}
        else row[d.key]=chosen;
      } else row[d.key]=chosen;
    }
    // Use-case fields (branch pre-resolved)
    if(UCB==="financial"){
      row.amount           =doNull?rng.maybe(rng.flt(-500000,2000000),nullRate):rng.flt(-500000,2000000);
      row.ytd_amount       =doNull?rng.maybe(rng.flt(-1000000,5000000),nullRate):rng.flt(-1000000,5000000);
      row.prior_year_amount=doNull?rng.maybe(rng.flt(-500000,2000000),nullRate):rng.flt(-500000,2000000);
      row.variance         =doNull?rng.maybe(rng.flt(-200000,200000),nullRate):rng.flt(-200000,200000);
      row.variance_pct     =doNull?rng.maybe(rng.flt(-50,50,1),nullRate):rng.flt(-50,50,1);
      row.notes            =doNull?rng.maybe(rng.pick(["On track","Over budget","Under review","Approved","Pending"]),nullRate):rng.pick(["On track","Over budget","Under review","Approved","Pending"]);
    } else if(UCB==="sales"){
      row.product        =doNull?rng.maybe(rng.pick(["Pro Plan","Enterprise Plan","Starter Plan","Add-on: Storage","Add-on: Support","Hardware Bundle","Consulting"]),nullRate):rng.pick(["Pro Plan","Enterprise Plan","Starter Plan","Add-on: Storage","Add-on: Support","Hardware Bundle","Consulting"]);
      row.region         =doNull?rng.maybe(rng.pick(["Northeast","Southeast","Midwest","West","International"]),nullRate):rng.pick(["Northeast","Southeast","Midwest","West","International"]);
      row.revenue        =doNull?rng.maybe(rng.flt(0,500000),nullRate):rng.flt(0,500000);
      row.units_sold     =doNull?rng.maybe(rng.int(0,5000),nullRate):rng.int(0,5000);
      row.avg_deal_size  =doNull?rng.maybe(rng.flt(500,50000),nullRate):rng.flt(500,50000);
      row.new_customers  =doNull?rng.maybe(rng.int(0,200),nullRate):rng.int(0,200);
      row.churn_pct      =doNull?rng.maybe(rng.flt(0,10),nullRate):rng.flt(0,10);
      row.quota          =doNull?rng.maybe(rng.flt(100000,600000),nullRate):rng.flt(100000,600000);
      row.attainment_pct =doNull?rng.maybe(rng.flt(50,140,1),nullRate):rng.flt(50,140,1);
    } else if(UCB==="headcount"){
      row.department  =doNull?rng.maybe(rng.pick(["Engineering","Product","Design","Sales","Marketing","Finance","Legal","Operations"]),nullRate):rng.pick(["Engineering","Product","Design","Sales","Marketing","Finance","Legal","Operations"]);
      row.level       =doNull?rng.maybe(rng.pick(["IC1","IC2","IC3","IC4","M1","M2","Director","VP","C-Level"]),nullRate):rng.pick(["IC1","IC2","IC3","IC4","M1","M2","Director","VP","C-Level"]);
      row.headcount   =doNull?rng.maybe(rng.int(1,300),nullRate):rng.int(1,300);
      row.hires       =doNull?rng.maybe(rng.int(0,30),nullRate):rng.int(0,30);
      row.attrition   =doNull?rng.maybe(rng.int(0,15),nullRate):rng.int(0,15);
      row.open_reqs   =doNull?rng.maybe(rng.int(0,50),nullRate):rng.int(0,50);
      row.avg_salary  =doNull?rng.maybe(rng.flt(60000,350000,0),nullRate):rng.flt(60000,350000,0);
      row.total_comp  =doNull?rng.maybe(rng.flt(500000,20000000),nullRate):rng.flt(500000,20000000);
    } else if(UCB==="project"){
      row.project_name    =doNull?rng.maybe(rng.pick(["Platform Migration","New Product Launch","Market Expansion","Compliance Initiative","Digital Transformation","Cost Reduction"]),nullRate):rng.pick(["Platform Migration","New Product Launch","Market Expansion","Compliance Initiative","Digital Transformation","Cost Reduction"]);
      row.project_id      =`PRJ-${rng.int(1000,9999)}`;
      row.status          =doNull?rng.maybe(rng.pick(["On Track","At Risk","Behind Schedule","Completed","On Hold"]),nullRate):rng.pick(["On Track","At Risk","Behind Schedule","Completed","On Hold"]);
      row.budget          =doNull?rng.maybe(rng.flt(50000,5000000),nullRate):rng.flt(50000,5000000);
      row.actuals         =doNull?rng.maybe(rng.flt(0,5000000),nullRate):rng.flt(0,5000000);
      row.remaining_budget=doNull?rng.maybe(rng.flt(0,3000000),nullRate):rng.flt(0,3000000);
      row.completion_pct  =doNull?rng.maybe(rng.flt(0,100,1),nullRate):rng.flt(0,100,1);
      row.milestones_hit  =doNull?rng.maybe(rng.int(0,12),nullRate):rng.int(0,12);
    } else {
      row.amount       =doNull?rng.maybe(rng.flt(-200000,1000000),nullRate):rng.flt(-200000,1000000);
      row.budget_amount=doNull?rng.maybe(rng.flt(0,1000000),nullRate):rng.flt(0,1000000);
      row.variance     =doNull?rng.maybe(rng.flt(-100000,100000),nullRate):rng.flt(-100000,100000);
      row.category     =doNull?rng.maybe(rng.pick(["Revenue","COGS","OpEx","CapEx","Headcount","Other"]),nullRate):rng.pick(["Revenue","COGS","OpEx","CapEx","Headcount","Other"]);
      row.sub_category =doNull?rng.maybe(rng.pick(["Direct","Indirect","Allocated","Unallocated"]),nullRate):rng.pick(["Direct","Indirect","Allocated","Unallocated"]);
      row.status       =doNull?rng.maybe(rng.pick(["Actual","Estimated","Preliminary","Final"]),nullRate):rng.pick(["Actual","Estimated","Preliminary","Final"]);
    }
    return row;
  };

  return {count,buildRow};
}

// ─── CSV renderer (OPT: push-based loop, pre-allocated cells array) ───────────
function toCSV(data){
  if(!data.length) return "";
  const h=Object.keys(data[0]),hLen=h.length,parts=[h.join(",")];
  for(let r=0;r<data.length;r++){
    const row=data[r],cells=new Array(hLen);
    for(let c=0;c<hLen;c++){
      const v=row[h[c]];
      if(v==null) cells[c]="";
      else if(typeof v==="string"&&(v.includes(",")||v.includes('"'))) cells[c]=`"${v.replace(/"/g,'""')}"`;
      else cells[c]=String(v);
    }
    parts.push(cells.join(","));
  }
  return parts.join("\n");
}

// ─── Download via window.top navigation (bypasses iframe sandbox CSP) ─────────
// Binary (XLSX) downloads are not possible from sandboxed iframes.
// Instead we: 1) try window.top.location for CSV, 2) fall back to clipboard.
function downloadCSV(csvStr, filename) {
  const encoded = encodeURIComponent(csvStr);
  const uri = `data:text/csv;charset=utf-8,${encoded}`;
  try {
    // Navigate the top-level page — works from inside published iframes
    if (window.top && window.top !== window) {
      window.top.location.href = uri;
      return "download";
    }
    // Same-origin: try anchor click
    const a = document.createElement("a");
    a.href = uri; a.download = filename; a.style.display = "none";
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    return "download";
  } catch(e) {
    // Last resort: copy to clipboard
    try { navigator.clipboard.writeText(csvStr); return "clipboard"; } catch(_) {}
    return "failed";
  }
}

// XLSX export — generates workbook in-memory, then downloads each sheet as CSV
// because binary file downloads are blocked in sandboxed iframe contexts.
function exportXLSX(data, filename, useCase, params) {
  // Build XLSX in memory (still useful for the in-conversation preview download)
  try {
    const wb = XLSX.utils.book_new();
    const headers = Object.keys(data[0]);
    const ws = XLSX.utils.json_to_sheet(data, {header: headers});
    ws["!cols"] = headers.map(h => ({wch: Math.max(h.length+2, 15)}));
    ws["!freeze"] = {xSplit:0, ySplit:1};
    XLSX.utils.book_append_sheet(wb, ws, "Data");
    const meta = [
      ["DataForge Export"],[""],
      ["Use Case", useCase],
      ["Generated", new Date().toISOString().slice(0,19).replace("T"," ")],
      ["Rows", data.length],
      ["Granularity", params.dateGranularity],
      ["Horizon", `${params.dateHorizonStart}–${params.dateHorizonEnd}`],
      ["Date Format", params.dateFormat],[""],
      ["Fixed Dimensions (split into _id + _desc)",""],
      ...Object.entries(FIXED_DIMS).flatMap(([dim,vals])=>[
        [`${dim}_id`, vals.map(v=>v.id).join(" | ")],
        [`${dim}_desc`, vals.map(v=>v.desc).join(" | ")],["",""],
      ]),
    ];
    const wm = XLSX.utils.aoa_to_sheet(meta);
    wm["!cols"] = [{wch:24},{wch:90}];
    XLSX.utils.book_append_sheet(wb, wm, "Metadata");
    const buf = XLSX.write(wb, {bookType:"xlsx", type:"base64"});
    // Try data URI anchor download
    const a = document.createElement("a");
    a.href = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${buf}`;
    a.download = filename; a.style.display = "none";
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  } catch(e) {
    // Fallback: download as CSV via window.top navigation
    const csvFilename = filename.replace(".xlsx", ".csv");
    downloadCSV(toCSV(data), csvFilename);
  }
}
const ID_COLS  =["account_id","profit_center_id","cost_center_id","version_id"];
const DSC_COLS =["account_desc","profit_center_desc","cost_center_desc","version_desc"];
const TIME_COLS=["fiscal_year","period","period_label","quarter"];
const LOC_COLS =["city","state_province","country"];
const isFixed  =h=>ID_COLS.includes(h)||DSC_COLS.includes(h);
const isTime   =h=>TIME_COLS.includes(h);
const isLoc    =h=>LOC_COLS.includes(h);
const colColor =(h,custom=[])=>
  ID_COLS.includes(h)?T.gold:DSC_COLS.includes(h)?"#F0C040":
  TIME_COLS.includes(h)?T.success:LOC_COLS.includes(h)?T.cyan:
  custom.includes(h)?T.pink:T.blue;

// ─── Tooltip ──────────────────────────────────────────────────────────────────
function Tooltip({text,children}){
  const [vis,setVis]=useState(false);
  const ref=useRef(null);
  const [pos,setPos]=useState({top:0,left:0});
  const show=()=>{
    if(ref.current){const r=ref.current.getBoundingClientRect();setPos({top:r.top-8,left:Math.max(8,r.left)});}
    setVis(true);
  };
  return(
    <>
      <span ref={ref} onMouseEnter={show} onMouseLeave={()=>setVis(false)} style={{cursor:"help",display:"inline-flex",alignItems:"center"}}>
        {children}
      </span>
      {vis&&(
        <div style={{position:"fixed",zIndex:9999,top:pos.top,left:pos.left,transform:"translateY(-100%)",
          background:T.navy,color:"#E8F0FA",fontSize:11,lineHeight:1.6,padding:"8px 12px",borderRadius:8,
          boxShadow:"0 4px 20px rgba(0,43,92,0.3)",border:`1px solid #1A4A80`,maxWidth:240,pointerEvents:"none"}}>
          {text}
          <div style={{position:"absolute",bottom:-6,left:12,width:0,height:0,borderLeft:"6px solid transparent",borderRight:"6px solid transparent",borderTop:`6px solid ${T.navy}`}}/>
        </div>
      )}
    </>
  );
}

// ─── Data Preview (first 10 rows) ─────────────────────────────────────────────
function DataPreview({data,customCols,locEnabled}){
  if(!data||!data.length) return null;
  const headers=Object.keys(data[0]);
  const rows=data.slice(0,10);
  const legend=[
    {c:T.gold,l:"dim _id"},{c:"#F0C040",l:"dim _desc"},{c:T.success,l:"time"},
    ...(locEnabled?[{c:T.cyan,l:"location"}]:[]),
    ...(customCols.length?[{c:T.pink,l:"custom"}]:[]),
    {c:T.blue,l:"measure"},
  ];
  return(
    <div style={{marginBottom:16}}>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:8}}>
        <div style={{display:"flex",alignItems:"center",gap:8}}>
          <span style={{fontSize:10,fontWeight:700,color:T.navy,letterSpacing:"0.8px",textTransform:"uppercase"}}>▤ Data Preview</span>
          <span style={{fontSize:10,color:T.txt3,background:T.border,borderRadius:100,padding:"1px 8px"}}>{Math.min(10,data.length)} of {data.length.toLocaleString()} rows</span>
        </div>
        <div style={{display:"flex",gap:10,flexWrap:"wrap"}}>
          {legend.map(({c,l})=>(
            <div key={l} style={{display:"flex",alignItems:"center",gap:3}}>
              <div style={{width:7,height:7,borderRadius:"50%",background:c}}/>
              <span style={{fontSize:9,color:T.txt3}}>{l}</span>
            </div>
          ))}
        </div>
      </div>
      <div style={{overflowX:"auto",borderRadius:8,border:`1px solid ${T.border}`,background:T.white}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:11,fontFamily:"'DM Mono',monospace",whiteSpace:"nowrap"}}>
          <thead>
            <tr style={{background:T.bg}}>
              {headers.map(h=>(
                <th key={h} style={{padding:"7px 12px",textAlign:"left",color:colColor(h,customCols),
                  fontWeight:700,fontSize:10,letterSpacing:"0.3px",
                  borderBottom:`2px solid ${T.border}`,borderRight:`1px solid ${T.border}`}}>
                  {ID_COLS.includes(h)?"★ ":DSC_COLS.includes(h)?"★ ":TIME_COLS.includes(h)?"⏱ ":LOC_COLS.includes(h)?"📍 ":customCols.includes(h)?"◆ ":""}{h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((row,i)=>(
              <tr key={i} style={{background:i%2===0?T.white:T.bg}}>
                {headers.map(h=>{
                  const v=row[h];const isNull=v==null;const isNum=typeof v==="number";
                  return(
                    <td key={h} style={{padding:"5px 12px",
                      color:isNull?T.border:isNum?"#5B21B6":colColor(h,customCols),
                      borderBottom:`1px solid ${T.border}`,borderRight:`1px solid ${T.border}`,
                      fontStyle:isNull?"italic":"normal",fontSize:11}}>
                      {isNull?"null":String(v)}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ─── Custom Dimension Builder ─────────────────────────────────────────────────
function DimBuilder({dims,onChange}){
  const add=()=>onChange([...dims,{id:Date.now(),name:"",values:""}]);
  const remove=id=>onChange(dims.filter(d=>d.id!==id));
  const update=(id,f,v)=>onChange(dims.map(d=>d.id===id?{...d,[f]:v}:d));
  return(
    <div>
      {dims.map(d=>(
        <div key={d.id} style={{background:T.bg,border:`1px solid ${T.pink}30`,borderRadius:8,padding:"10px 12px",marginBottom:8}}>
          <div style={{display:"flex",gap:8,alignItems:"flex-start"}}>
            <div style={{flex:1}}>
              <label style={{fontSize:10,color:T.txt2,display:"block",marginBottom:3}}>Dimension name</label>
              <input value={d.name} onChange={e=>update(d.id,"name",e.target.value)}
                placeholder="e.g. entity, channel" style={inp}/>
            </div>
            <div style={{flex:2}}>
              <label style={{fontSize:10,color:T.txt2,display:"block",marginBottom:3}}>Values (comma-separated)</label>
              <input value={d.values} onChange={e=>update(d.id,"values",e.target.value)}
                placeholder='e.g. E001 Retail, E002 Wholesale' style={inp}/>
              <div style={{fontSize:9,color:T.txt3,marginTop:3}}>💡 Use "ID Description" format to auto-split into _id and _desc columns</div>
            </div>
            <button onClick={()=>remove(d.id)}
              style={{marginTop:18,background:"transparent",border:`1px solid ${T.border}`,
                color:T.txt3,borderRadius:5,padding:"3px 8px",cursor:"pointer",fontSize:11}}>✕</button>
          </div>
        </div>
      ))}
      <button onClick={add} style={{width:"100%",padding:"8px",background:T.white,
        border:`1px dashed ${T.pink}60`,borderRadius:8,color:T.pink,fontSize:12,
        cursor:"pointer",fontWeight:600,transition:"all 0.15s"}}
        onMouseEnter={e=>{e.target.style.background=T.pinkL;}}
        onMouseLeave={e=>{e.target.style.background=T.white;}}>
        + Add Custom Dimension
      </button>
    </div>
  );
}

// ─── Paginated full table ──────────────────────────────────────────────────────
function DataTable({data,customCols}){
  const [page,setPage]=useState(0);const PG=100;
  if(!data.length) return null;
  const headers=Object.keys(data[0]);const total=Math.ceil(data.length/PG);
  const slice=data.slice(page*PG,(page+1)*PG);
  return(
    <div>
      <div style={{overflowX:"auto",maxHeight:400,overflowY:"auto",borderRadius:8,border:`1px solid ${T.border}`}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:11,fontFamily:"'DM Mono',monospace"}}>
          <thead>
            <tr style={{background:T.bg,position:"sticky",top:0,zIndex:1}}>
              {headers.map(h=>(
                <th key={h} style={{padding:"7px 10px",textAlign:"left",color:colColor(h,customCols),
                  fontWeight:700,fontSize:10,borderBottom:`2px solid ${T.border}`,whiteSpace:"nowrap"}}>
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {slice.map((row,i)=>(
              <tr key={i} style={{background:i%2===0?T.white:T.bg}}>
                {headers.map(h=>(
                  <td key={h} style={{padding:"4px 10px",color:row[h]==null?T.border:colColor(h,customCols),
                    borderBottom:`1px solid ${T.border}`,whiteSpace:"nowrap",fontSize:11}}>
                    {row[h]==null?"null":String(row[h])}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {total>1&&(
        <div style={{display:"flex",alignItems:"center",gap:10,marginTop:8,fontSize:11,color:T.txt2}}>
          <button onClick={()=>setPage(p=>Math.max(0,p-1))} disabled={page===0} style={pgBtn}>←</button>
          <span>Page {page+1} / {total} · {data.length.toLocaleString()} rows</span>
          <button onClick={()=>setPage(p=>Math.min(total-1,p+1))} disabled={page===total-1} style={pgBtn}>→</button>
        </div>
      )}
    </div>
  );
}

// ─── Master Data Panel ────────────────────────────────────────────────────────
function MasterDataPanel({generated,locEnabled,format,params}){
  const [open,setOpen]=useState(false);
  const [mdData,setMdData]=useState(null);
  const [activeTab,setActiveTab]=useState("account");
  const [copied,setCopied]=useState(false);
  const [exportTab,setExportTab]=useState(null);

  const tabs=Object.keys(MASTER_DATA_DEFS).filter(k=>k!=="location"||locEnabled);

  const generate=()=>{
    const result={};
    tabs.forEach(k=>{result[k]=MASTER_DATA_DEFS[k].generate();});
    setMdData(result);
    setActiveTab(tabs[0]);
  };

  // Produce export content for a given tab in the selected format
  const getExportContent=(key)=>{
    if(!mdData||!mdData[key]) return "";
    const data=mdData[key];
    if(format==="json") return JSON.stringify(data,null,2);
    return toCSV(data); // csv, xlsx, table all export as CSV (xlsx binary not possible in sandbox)
  };

  // Build a combined workbook of all tabs for XLSX — uses the clipboard/modal approach
  const getAllContent=()=>{
    if(!mdData) return "";
    if(format==="json"){
      // All tabs as a single JSON object
      const result={};
      tabs.forEach(k=>{result[MASTER_DATA_DEFS[k].label]=mdData[k];});
      return JSON.stringify(result,null,2);
    }
    // CSV: concatenate all tabs separated by headers
    return tabs.map(k=>{
      const def=MASTER_DATA_DEFS[k];
      return `# ${def.label}\n${toCSV(mdData[k])}`;
    }).join("\n\n");
  };

  const copyContent=(content)=>{
    navigator.clipboard.writeText(content)
      .then(()=>{setCopied(true);setTimeout(()=>setCopied(false),2000);});
  };

  // For XLSX: attempt download via exportXLSX, fall back to CSV copy
  const tryXLSXDownload=(key)=>{
    if(!mdData||!mdData[key]) return false;
    try{
      const wb=XLSX.utils.book_new();
      if(key==="all"){
        tabs.forEach(k=>{
          const d=mdData[k];const def=MASTER_DATA_DEFS[k];
          const ws=XLSX.utils.json_to_sheet(d,{header:Object.keys(d[0])});
          ws["!cols"]=Object.keys(d[0]).map(h=>({wch:Math.max(h.length+2,16)}));
          XLSX.utils.book_append_sheet(wb,ws,def.label.slice(0,31));
        });
      } else {
        const d=mdData[key];const def=MASTER_DATA_DEFS[key];
        const ws=XLSX.utils.json_to_sheet(d,{header:Object.keys(d[0])});
        ws["!cols"]=Object.keys(d[0]).map(h=>({wch:Math.max(h.length+2,16)}));
        XLSX.utils.book_append_sheet(wb,ws,def.label.slice(0,31));
      }
      const buf=XLSX.write(wb,{bookType:"xlsx",type:"base64"});
      const a=document.createElement("a");
      const fname=key==="all"?"dataforge-master-data-all.xlsx":`dataforge-${MASTER_DATA_DEFS[key]?.label.toLowerCase().replace(/\s+/g,"-")}.xlsx`;
      a.href=`data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${buf}`;
      a.download=fname;a.style.display="none";
      document.body.appendChild(a);a.click();document.body.removeChild(a);
      return true;
    }catch(e){return false;}
  };

  const formatLabel = format==="xlsx"?"XLSX":format==="json"?"JSON":"CSV";
  const formatExt   = format==="xlsx"?".xlsx":format==="json"?".json":".csv";

  return(
    <div style={{marginBottom:16,border:`1px solid ${T.border}`,borderRadius:10,overflow:"hidden",background:T.white}}>

      {/* Export modal */}
      {exportTab&&mdData&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.5)",zIndex:1000,
          display:"flex",alignItems:"center",justifyContent:"center",padding:24}}>
          <div style={{background:T.white,borderRadius:12,width:"100%",maxWidth:700,
            boxShadow:"0 20px 60px rgba(0,0,0,0.3)",overflow:"hidden",maxHeight:"90vh",display:"flex",flexDirection:"column"}}>

            {/* Modal header */}
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",
              padding:"14px 18px",background:T.navy,borderBottom:`3px solid ${T.gold}`,flexShrink:0}}>
              <div>
                <div style={{fontSize:13,fontWeight:700,color:T.white}}>
                  Export Master Data — {formatLabel}
                  {exportTab==="all"?" (All Sheets)":` — ${MASTER_DATA_DEFS[exportTab]?.label}`}
                </div>
                <div style={{fontSize:10,color:"#90A8C8",marginTop:2}}>
                  {exportTab==="all"
                    ?`${tabs.map(k=>mdData[k]?.length||0).reduce((a,b)=>a+b,0)} total rows across ${tabs.length} tables`
                    :`${mdData[exportTab]?.length||0} rows`}
                </div>
              </div>
              <button onClick={()=>{setExportTab(null);setCopied(false);}}
                style={{background:"transparent",border:"1px solid #ffffff30",
                  color:T.white,borderRadius:6,padding:"4px 10px",cursor:"pointer",
                  fontSize:12,fontFamily:"inherit"}}>✕ Close</button>
            </div>

            {/* Tab selector for single tabs */}
            {exportTab!=="all"&&(
              <div style={{display:"flex",gap:4,padding:"10px 18px 0",borderBottom:`1px solid ${T.border}`,flexShrink:0}}>
                {tabs.map(k=>{
                  const def=MASTER_DATA_DEFS[k];const active=exportTab===k;
                  return(
                    <button key={k} onClick={()=>{setExportTab(k);setCopied(false);}}
                      style={{padding:"5px 10px",borderRadius:"6px 6px 0 0",fontSize:11,
                        fontWeight:active?700:400,cursor:"pointer",
                        border:`1px solid ${active?def.color:T.border}`,
                        borderBottom:active?"none":`1px solid ${T.border}`,
                        background:active?T.white:T.bg,color:active?def.color:T.txt2,
                        marginBottom:active?-1:0}}>
                      {def.icon} {def.label}
                    </button>
                  );
                })}
              </div>
            )}

            {/* Action bar */}
            <div style={{display:"flex",gap:8,padding:"10px 18px",
              borderBottom:`1px solid ${T.border}`,alignItems:"center",flexShrink:0,flexWrap:"wrap"}}>
              {/* For XLSX: try actual file download first */}
              {format==="xlsx"&&(
                <button onClick={()=>tryXLSXDownload(exportTab)}
                  style={{...btn,width:"auto",padding:"7px 16px",fontSize:12,
                    background:"linear-gradient(135deg,#14532d,#166534)"}}>
                  ⬇ Download {exportTab==="all"?"All Sheets":""} (.xlsx)
                </button>
              )}
              {/* Copy to clipboard — always works */}
              <button onClick={()=>copyContent(exportTab==="all"?getAllContent():getExportContent(exportTab))}
                style={{...btn,width:"auto",padding:"7px 16px",fontSize:12}}>
                {copied?"✓ Copied!":"📋 Copy "+formatLabel}
              </button>
              <span style={{fontSize:11,color:T.txt3}}>
                {format==="xlsx"
                  ?"If download doesn't work, copy CSV and paste into Excel"
                  :"Paste into your target application"}
              </span>
            </div>

            {/* Content preview */}
            <div style={{padding:18,overflow:"auto",flex:1}}>
              <textarea
                readOnly
                value={exportTab==="all"?getAllContent():getExportContent(exportTab)}
                onClick={e=>e.target.select()}
                style={{width:"100%",height:300,fontFamily:"'DM Mono',monospace",
                  fontSize:11,color:T.navy,background:T.bg,border:`1px solid ${T.border}`,
                  borderRadius:8,padding:12,boxSizing:"border-box",resize:"none",
                  lineHeight:1.6,outline:"none"}}
              />
              <div style={{fontSize:10,color:T.txt3,marginTop:6}}>
                💡 Click the text area to select all, then Ctrl+C / Cmd+C to copy
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Panel header */}
      <div onClick={()=>setOpen(o=>!o)}
        style={{display:"flex",alignItems:"center",justifyContent:"space-between",
          padding:"12px 16px",cursor:"pointer",background:open?T.blueL:T.white,
          borderBottom:open?`1px solid ${T.border}`:"none",transition:"background 0.15s"}}>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          <span style={{fontSize:16}}>🗂</span>
          <div>
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              <span style={{fontSize:13,fontWeight:700,color:T.navy}}>Master Data</span>
              {mdData&&(
                <span style={{fontSize:9,background:T.blueL,border:`1px solid ${T.blue}40`,
                  borderRadius:100,padding:"1px 8px",color:T.blue,fontWeight:600}}>
                  {tabs.length} hierarchies generated
                </span>
              )}
            </div>
            <div style={{fontSize:11,color:T.txt2,marginTop:1}}>
              {mdData
                ?`${tabs.map(k=>mdData[k]?.length||0).reduce((a,b)=>a+b,0)} total rows across ${tabs.length} hierarchy tables`
                :"Click to expand · generate parent–child hierarchies on demand"}
            </div>
          </div>
        </div>
        <span style={{color:T.txt3,fontSize:12,transform:open?"rotate(180deg)":"rotate(0deg)",transition:"transform 0.2s"}}>▼</span>
      </div>

      {open&&(
        <div style={{padding:16}}>
          {!mdData?(
            <div style={{textAlign:"center",padding:"20px 16px"}}>
              <div style={{fontSize:12,color:T.txt2,marginBottom:12,lineHeight:1.6}}>
                Generates parent–child hierarchy tables for{" "}
                <span style={{color:T.blue,fontWeight:600}}>{tabs.length} dimensions</span>.
                Each includes <span style={{color:T.success}}>id · desc · parent_id · level</span> columns
                with full root-to-leaf parent chains.
              </div>
              <button onClick={generate} style={{...btn,padding:"10px 24px",fontSize:13}}>
                🗂 Generate Master Data
              </button>
            </div>
          ):(
            <>
              {/* Tab bar + actions */}
              <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:12,alignItems:"center"}}>
                {tabs.map(k=>{
                  const def=MASTER_DATA_DEFS[k];const active=activeTab===k;
                  return(
                    <button key={k} onClick={()=>setActiveTab(k)}
                      style={{padding:"5px 12px",borderRadius:6,fontSize:11,fontWeight:active?700:400,
                        cursor:"pointer",border:`1px solid ${active?def.color:T.border}`,
                        background:active?def.color+"18":T.white,color:active?def.color:T.txt2,
                        transition:"all 0.15s"}}>
                      {def.icon} {def.label}
                      <span style={{marginLeft:4,fontSize:9,opacity:0.7}}>({mdData[k]?.length})</span>
                    </button>
                  );
                })}
                <div style={{marginLeft:"auto",display:"flex",gap:6}}>
                  <button onClick={()=>copyContent(getExportContent(activeTab))} style={actBtn}>
                    {copied?"✓ Copied":"📋 Copy"}
                  </button>
                  <button onClick={()=>{setCopied(false);setExportTab(activeTab);}}
                    style={{...actBtn,color:T.blue,borderColor:T.blue+"40",background:T.blueL}}>
                    ⬇ This tab ({formatLabel})
                  </button>
                  <button onClick={()=>{setCopied(false);setExportTab("all");}}
                    style={{...actBtn,color:T.success,borderColor:T.success+"40",background:T.successL}}>
                    ⬇ All sheets ({formatLabel})
                  </button>
                  <button onClick={generate} style={actBtn}>↺ Regen</button>
                </div>
              </div>

              {/* Table preview */}
              {mdData[activeTab]&&(
                <div style={{overflowX:"auto",maxHeight:340,overflowY:"auto",borderRadius:8,border:`1px solid ${T.border}`}}>
                  <table style={{width:"100%",borderCollapse:"collapse",fontSize:11,fontFamily:"'DM Mono',monospace"}}>
                    <thead>
                      <tr style={{background:T.bg,position:"sticky",top:0}}>
                        {Object.keys(mdData[activeTab][0]).map(h=>(
                          <th key={h} style={{padding:"6px 10px",textAlign:"left",color:T.blue,fontWeight:700,
                            fontSize:10,borderBottom:`2px solid ${T.border}`,whiteSpace:"nowrap"}}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {mdData[activeTab].map((row,i)=>(
                        <tr key={i} style={{background:i%2===0?T.white:T.bg}}>
                          {Object.keys(row).map(h=>(
                            <td key={h} style={{padding:"4px 10px",color:h==="desc"?T.navy:T.txt2,
                              borderBottom:`1px solid ${T.border}`,whiteSpace:"nowrap",
                              fontWeight:h==="level"&&row[h]===1?700:400}}>
                              {h==="desc"
                                ?"  ".repeat((row.level||1)-1)+(row.is_leaf?"└ ":"├ ")+row[h]
                                :row[h]===null?"—":String(row[h])}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </>
          )}
        </div>
      )}
    </div>
  );
}

// ─── Shared style atoms ────────────────────────────────────────────────────────
const inp={width:"100%",background:T.white,border:`1px solid ${T.border}`,borderRadius:6,
  color:T.txt,padding:"6px 9px",fontSize:12,outline:"none",boxSizing:"border-box",fontFamily:"inherit"};
const btn={background:`linear-gradient(135deg,${T.blue},${T.blueD})`,border:"none",borderRadius:8,
  color:T.white,fontWeight:700,fontSize:12,cursor:"pointer",padding:"10px",
  fontFamily:"inherit",transition:"opacity 0.15s",width:"100%"};
const actBtn={padding:"5px 12px",borderRadius:6,background:T.white,border:`1px solid ${T.border}`,
  color:T.txt2,fontSize:11,cursor:"pointer",fontFamily:"inherit"};
const xlsBtn={padding:"5px 14px",borderRadius:6,background:"linear-gradient(135deg,#14532d,#166534)",
  border:"1px solid #16a34a40",color:"#4ade80",fontSize:11,cursor:"pointer",fontFamily:"inherit",fontWeight:700};
const pgBtn={background:T.white,border:`1px solid ${T.border}`,color:T.txt2,borderRadius:6,
  padding:"3px 10px",cursor:"pointer",fontFamily:"inherit"};

// ─── Main App ─────────────────────────────────────────────────────────────────
export default function App(){
  const [params,setParams]=useState(()=>Object.fromEntries(PARAMS_DEF.map(p=>[p.key,p.default])));
  const [useCase,setUseCase]=useState("");
  const [customDims,setCustomDims]=useState([]);
  const [generated,setGenerated]=useState(null);
  const [loading,setLoading]=useState(false);
  const [stats,setStats]=useState(null);
  const [step,setStep]=useState("params");
  const [aiHint,setAiHint]=useState("");
  const [hintOpen,setHintOpen]=useState(false);
  const [copied,setCopied]=useState(false);
  const outputRef=useRef(null);

  const hp=k=>v=>setParams(p=>({...p,[k]:v}));
  const locEnabled=!!params.includeLocation;
  const customCols=generated
    ?Object.keys(generated[0]).filter(h=>!["id","fiscal_year","period","period_label","quarter","currency"].includes(h)&&!isFixed(h)&&!isTime(h)&&!isLoc(h))
    :[];

  // ─── Generate (synchronous — fast, reliable, no async race conditions) ──────
  const handleGenerate=()=>{
    if(!useCase.trim()) return;
    setLoading(true);
    // One frame so button shows "Generating…" before sync work starts
    setTimeout(()=>{
      try{
        const t0=performance.now();
        const plan=makeGeneratorPlan(useCase,params,customDims);
        // OPT: pre-allocated array + for-loop (faster than Array.from)
        const rows=new Array(plan.count);
        for(let i=0;i<plan.count;i++) rows[i]=plan.buildRow(i);
        const ms=Math.round(performance.now()-t0);
        setStats({count:rows.length,ms,yr:`${params.dateHorizonStart}–${params.dateHorizonEnd}`});
        setGenerated(rows);
        setLoading(false);
        setStep("result");
        setHintOpen(false);
      }catch(err){
        console.error("[DataForge] Generation error:",err);
        setLoading(false);
      }
    },16);
  };

  const handleCancel=()=>setLoading(false);

  const getTextOutput=()=>{
    if(!generated) return "";
    if(params.format==="csv") return toCSV(generated);
    if(params.format==="json") return JSON.stringify(generated,null,2);
    return "";
  };

  const handleCopy=()=>{navigator.clipboard.writeText(getTextOutput()).then(()=>{setCopied(true);setTimeout(()=>setCopied(false),2000);});};

  const doXLSX=()=>exportXLSX(generated,`dataforge-${useCase.slice(0,20).replace(/\s+/g,"-")}-${Date.now()}.xlsx`,useCase,params);

  const handleDownload=()=>{
    if(params.format==="xlsx"){doXLSX();return;}
    const ext=params.format==="csv"?"csv":"json";
    const slug=useCase.slice(0,20).replace(/\s+/g,"-");
    const filename=`dataforge-${slug}-${Date.now()}.${ext}`;
    downloadCSV(getTextOutput(), filename);
  };

  // AI preview
  useEffect(()=>{
    if(!useCase.trim()||useCase.length<4){setAiHint("");return;}
    setAiHint("✦ Thinking...");
    const t=setTimeout(async()=>{
      try{
        const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",
          headers:{"Content-Type":"application/json"},
          body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:500,
            messages:[{role:"user",content:`DataForge sample data: "${useCase}". ${params.rows} rows, ${params.dateGranularity} granularity, ${params.dateHorizonStart}–${params.dateHorizonEnd}. Fixed dims: account, profit_center, cost_center, version (all split _id/_desc). In 2 sentences: what extra fields appear and one practical tip.`}]})});
        const d=await res.json();
        setAiHint(d.content?.find(b=>b.type==="text")?.text||"");
      }catch{setAiHint("AI preview unavailable.");}
    },700);
    return()=>clearTimeout(t);
  },[useCase,params.rows,params.dateGranularity,params.dateHorizonStart,params.dateHorizonEnd]);

  // ─── Styles ─────────────────────────────────────────────────────────────────
  const S={
    root:{minHeight:"100vh",background:T.bg,color:T.txt,fontFamily:"'DM Sans',sans-serif"},
    header:{background:`linear-gradient(135deg,${T.navy} 0%,#003E80 100%)`,borderBottom:`3px solid ${T.gold}`,
      padding:"14px 22px",display:"flex",alignItems:"center",gap:12},
    logo:{width:36,height:36,borderRadius:9,background:`linear-gradient(135deg,${T.gold},#E09000)`,
      display:"flex",alignItems:"center",justifyContent:"center",fontSize:18,flexShrink:0},
    title:{fontSize:18,fontWeight:800,color:T.white,letterSpacing:"-0.5px"},
    sub:{fontSize:10,color:"#90A8C8",marginTop:1},
    body:{display:"flex",height:"calc(100vh - 69px)"},
    sidebar:{width:264,flexShrink:0,background:T.white,borderRight:`1px solid ${T.border}`,
      overflowY:"auto",padding:"16px 14px"},
    main:{flex:1,overflowY:"auto",padding:"18px 22px"},
    sLbl:{fontSize:9,fontWeight:800,letterSpacing:"1.5px",color:T.blue,textTransform:"uppercase",marginBottom:8},
    card:{background:T.white,border:`1px solid ${T.border}`,borderRadius:10,padding:"14px 16px",marginBottom:14},
    ucInp:{width:"100%",background:"transparent",border:"none",color:T.txt,fontSize:16,fontWeight:700,
      outline:"none",fontFamily:"inherit",boxSizing:"border-box",letterSpacing:"-0.3px"},
    aiBox:{marginTop:10,padding:"9px 12px",background:T.blueL,border:`1px solid ${T.blue}20`,
      borderRadius:7,fontSize:11.5,color:T.blue,lineHeight:1.65},
    chips:{display:"flex",flexWrap:"wrap",gap:5,marginTop:10},
    chip:{background:T.bg,border:`1px solid ${T.border}`,borderRadius:100,padding:"3px 10px",
      fontSize:10.5,color:T.txt2,cursor:"pointer",transition:"all 0.15s"},
    alertBox:{background:T.goldL,border:`1px solid ${T.gold}30`,borderRadius:8,
      padding:"10px 14px",marginBottom:12,fontSize:11,color:"#78570A",lineHeight:1.7},
    stats:{display:"flex",gap:8,marginBottom:14,flexWrap:"wrap"},
    statBox:{flex:1,minWidth:90,background:T.white,border:`1px solid ${T.border}`,borderRadius:8,padding:"8px 12px"},
    statLbl:{fontSize:8.5,color:T.txt3,fontWeight:700,letterSpacing:"1.2px",textTransform:"uppercase"},
    statVal:{fontSize:16,fontWeight:800,color:T.navy,marginTop:2},
    badge:{display:"inline-flex",background:T.blueL,border:`1px solid ${T.blue}40`,borderRadius:100,
      padding:"2px 8px",fontSize:10,color:T.blue,fontWeight:600},
    pre:{background:T.navy,border:`1px solid ${T.border}`,borderRadius:8,padding:14,overflowX:"auto",
      fontSize:11,color:"#90CAFF",fontFamily:"'DM Mono',monospace",maxHeight:400,overflowY:"auto",margin:0,lineHeight:1.7},
  };

  const pRow={marginBottom:11};
  const lbl={fontSize:11,color:T.txt2,marginBottom:3,display:"block"};

  return(
    <div style={S.root}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=DM+Mono:wght@400;500&display=swap" rel="stylesheet"/>

      {/* Header */}
      <div style={S.header}>
        <div style={S.logo}>⚡</div>
        <div>
          <div style={S.title}>DataForge</div>
          <div style={S.sub}>Co-working sample data generator · Analysis Prime · up to 5,000 rows</div>
        </div>
      </div>

      <div style={S.body}>
        {/* ── Sidebar ── */}
        <div style={S.sidebar}>
          <div style={S.sLbl}>⚙ Parameters</div>

          {PARAMS_DEF.map(p=>(
            <div key={p.key} style={pRow}>
              {p.type==="toggle"?(
                <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
                  <label style={{...lbl,margin:0}}>{p.label}</label>
                  <div onClick={()=>hp(p.key)(!params[p.key])}
                    style={{width:36,height:20,borderRadius:10,
                      background:params[p.key]?T.blue:"#D1DCE8",cursor:"pointer",
                      position:"relative",transition:"background 0.2s",border:"none"}}>
                    <div style={{position:"absolute",top:2,left:params[p.key]?17:2,
                      width:14,height:14,borderRadius:"50%",background:T.white,
                      boxShadow:"0 1px 3px rgba(0,0,0,0.2)",transition:"left 0.2s"}}/>
                  </div>
                </div>
              ):p.type==="select"?(
                <>
                  <label style={lbl}>
                    {p.label}
                    {p.key==="dateFormat"&&<span style={{color:T.success,marginLeft:4,fontSize:9}}>⏱ period col</span>}
                  </label>
                  <select style={{...inp,cursor:"pointer"}} value={params[p.key]} onChange={e=>hp(p.key)(e.target.value)}>
                    {(p.optionLabels||p.options).map((o,i)=>(
                      <option key={p.options[i]} value={p.options[i]}>{o}</option>
                    ))}
                  </select>
                </>
              ):(
                <>
                  <label style={lbl}>
                    {p.tooltip?(
                      <Tooltip text={p.tooltip}>
                        {p.label} <span style={{color:T.blue,fontSize:10}}>ⓘ</span>
                      </Tooltip>
                    ):p.label}
                    {p.key==="rows"&&<span style={{color:T.blue,marginLeft:4,fontSize:9}}>max 5k</span>}
                  </label>
                  <input style={inp} type={p.type} min={p.min} max={p.max}
                    value={params[p.key]} placeholder={p.placeholder||""}
                    onChange={e=>hp(p.key)(e.target.value)}/>
                </>
              )}
            </div>
          ))}

          <div style={{height:1,background:T.border,margin:"14px 0"}}/>

          {/* Fixed dims summary */}
          <div style={S.sLbl}>★ Fixed Dimensions</div>
          <div style={{marginBottom:8}}>
            {["account","profit_center","cost_center","version"].map(d=>(
              <span key={d}>
                <span style={{display:"inline-flex",background:T.goldL,border:`1px solid ${T.gold}30`,
                  borderRadius:100,padding:"2px 7px",fontSize:9,color:"#92600A",fontWeight:600,
                  marginBottom:3,marginRight:3}}>★ {d}_id</span>
                <span style={{display:"inline-flex",background:"#FFFBEB",border:`1px solid ${T.gold}20`,
                  borderRadius:100,padding:"2px 7px",fontSize:9,color:"#B07820",fontWeight:600,
                  marginBottom:3,marginRight:3}}>★ {d}_desc</span>
              </span>
            ))}
          </div>
          <div style={{fontSize:9.5,color:T.txt3,lineHeight:1.7,marginBottom:10}}>
            Every row outputs two columns per dim: <span style={{color:T.gold}}>_id</span> + <span style={{color:"#B07820"}}>_desc</span>
          </div>

          <div style={{height:1,background:T.border,margin:"12px 0"}}/>

          {/* Date horizon */}
          <div style={S.sLbl}>⏱ Date Horizon</div>
          <div style={{fontSize:9.5,color:T.txt3,lineHeight:1.8}}>
            <span style={{color:T.txt}}>{params.dateHorizonStart}→{params.dateHorizonEnd}</span>
            {" · "}<span style={{color:T.success,fontWeight:600}}>{params.dateGranularity}</span><br/>
            format: <span style={{color:T.success}}>{params.dateFormat}</span>
          </div>

          {locEnabled&&(
            <>
              <div style={{height:1,background:T.border,margin:"12px 0"}}/>
              <div style={S.sLbl}>📍 Location Dim</div>
              <div style={{fontSize:9.5,color:T.txt3}}>city · state_province · country<br/>60 cities, 20+ countries</div>
            </>
          )}
        </div>

        {/* ── Main ── */}
        <div style={S.main}>
          {step==="params"||!generated?(
            <>
              {/* Use case input */}
              <div style={S.card}>
                <div style={{fontSize:9,color:T.blue,fontWeight:800,letterSpacing:"1.3px",marginBottom:8,textTransform:"uppercase"}}>✦ Describe your use case</div>
                <input style={S.ucInp} placeholder="e.g. Budget vs Actual P&L reporting…"
                  value={useCase} onChange={e=>setUseCase(e.target.value)}
                  onKeyDown={e=>e.key==="Enter"&&useCase.trim()&&handleGenerate()} autoFocus/>
                {aiHint&&(
                  <div style={{marginTop:10}}>
                    <button onClick={()=>setHintOpen(o=>!o)}
                      style={{display:"flex",alignItems:"center",gap:5,background:"transparent",
                        border:"none",cursor:"pointer",padding:0,fontFamily:"inherit"}}>
                      <span style={{fontSize:9,fontWeight:700,color:T.blue,letterSpacing:"1px",textTransform:"uppercase"}}>AI Preview</span>
                      <span style={{fontSize:9,color:T.txt3}}>{hintOpen?"▲ hide":"▼ show"}</span>
                    </button>
                    {hintOpen&&<div style={S.aiBox}>{aiHint}</div>}
                  </div>
                )}
                <div style={S.chips}>
                  {USE_CASES.map(s=>(
                    <div key={s} style={S.chip} onClick={()=>setUseCase(s)}
                      onMouseEnter={e=>{e.target.style.background=T.blueL;e.target.style.borderColor=T.blue+"40";e.target.style.color=T.blue;}}
                      onMouseLeave={e=>{e.target.style.background=T.bg;e.target.style.borderColor=T.border;e.target.style.color=T.txt2;}}>
                      {s}
                    </div>
                  ))}
                </div>
              </div>

              {/* Custom dims */}
              <div style={{marginBottom:14}}>
                <div style={{fontSize:9,color:T.pink,fontWeight:800,letterSpacing:"1.3px",marginBottom:10,textTransform:"uppercase"}}>
                  ◆ Custom Dimensions <span style={{color:T.txt3,fontWeight:400,fontSize:9}}>(optional · added to every row)</span>
                </div>
                <DimBuilder dims={customDims} onChange={setCustomDims}/>
              </div>

              {/* Always-on reminder */}
              <div style={S.alertBox}>
                <span style={{color:"#92600A",fontWeight:700}}>Every row always includes: </span>
                account · profit_center · cost_center · version <span style={{color:"#B8860B"}}>(each as _id + _desc)</span>
                {" · "}fiscal_year · <span style={{color:"#4A7A3A"}}>period ({params.dateGranularity} · {params.dateFormat})</span>
                {" · "}period_label{params.dateGranularity!=="Year"?" · quarter":""}
                {locEnabled&&<><span style={{color:"#0E7490"}}> · city · state_province · country</span></>}
                {customDims.filter(d=>d.name.trim()&&d.values.trim()).length>0&&(
                  <><span style={{color:T.pink}}> + custom: {customDims.filter(d=>d.name.trim()).map(d=>d.name).join(" · ")}</span></>
                )}
              </div>

              {/* Generate button */}
              <div style={{display:"flex",gap:8}}>
                <button style={{...btn,opacity:!useCase.trim()||loading?0.45:1,flex:1}}
                  disabled={!useCase.trim()||loading} onClick={handleGenerate}>
                  {loading?`Generating…`:`⚡ Generate ${Number(params.rows).toLocaleString()} Rows`}
                </button>
                {loading&&(
                  <button onClick={handleCancel}
                    style={{padding:"10px 16px",borderRadius:8,background:"#FEF2F2",
                      border:"1px solid #EF444440",color:"#DC2626",fontSize:12,
                      fontWeight:700,cursor:"pointer",fontFamily:"inherit",whiteSpace:"nowrap"}}>
                    ✕ Cancel
                  </button>
                )}
              </div>
            </>
          ):(
            <>
              {/* Stats bar */}
              {stats&&(
                <div style={S.stats}>
                  {[
                    {l:"Rows",v:stats.count.toLocaleString()},
                    {l:"Horizon",v:stats.yr},
                    {l:"Granularity",v:params.dateGranularity},
                    {l:"Format",v:params.format.toUpperCase()},
                    {l:"Generated in",v:`${stats.ms}ms`},
                  ].map(({l,v})=>(
                    <div key={l} style={S.statBox}>
                      <div style={S.statLbl}>{l}</div>
                      <div style={S.statVal}>{v}</div>
                    </div>
                  ))}
                </div>
              )}

              {/* Regen strip */}
              <div style={S.card}>
                <div style={{fontSize:9,color:T.blue,fontWeight:800,letterSpacing:"1.3px",marginBottom:8,textTransform:"uppercase"}}>✦ Change use case & regenerate</div>
                <div style={{display:"flex",gap:8,alignItems:"center"}}>
                  <input style={{...S.ucInp,fontSize:14}} value={useCase}
                    onChange={e=>setUseCase(e.target.value)}
                    onKeyDown={e=>e.key==="Enter"&&useCase.trim()&&handleGenerate()}/>
                  <button style={{...btn,width:"auto",padding:"9px 14px",whiteSpace:"nowrap",
                    flexShrink:0,opacity:!useCase.trim()||loading?0.45:1}}
                    disabled={!useCase.trim()||loading} onClick={handleGenerate}>
                    {loading?"…":"⚡ Regen"}
                  </button>
                  {loading&&(
                    <button onClick={handleCancel}
                      style={{padding:"9px 12px",borderRadius:8,background:"#FEF2F2",
                        border:"1px solid #EF444440",color:"#DC2626",fontSize:11,
                        fontWeight:700,cursor:"pointer",fontFamily:"inherit",whiteSpace:"nowrap",flexShrink:0}}>
                      ✕
                    </button>
                  )}
                  <button style={{...actBtn,whiteSpace:"nowrap"}}
                    onClick={()=>{setStep("params");setGenerated(null);setUseCase("");setStats(null);}}>
                    ← New
                  </button>
                </div>
                {aiHint&&(
                  <div style={{marginTop:8}}>
                    <button onClick={()=>setHintOpen(o=>!o)}
                      style={{display:"flex",alignItems:"center",gap:5,background:"transparent",
                        border:"none",cursor:"pointer",padding:0,fontFamily:"inherit"}}>
                      <span style={{fontSize:9,fontWeight:700,color:T.blue,letterSpacing:"1px",textTransform:"uppercase"}}>AI Preview</span>
                      <span style={{fontSize:9,color:T.txt3}}>{hintOpen?"▲ hide":"▼ show"}</span>
                    </button>
                    {hintOpen&&<div style={S.aiBox}>{aiHint}</div>}
                  </div>
                )}
              </div>

              {/* ── Data Preview (first 10 rows) ── */}
              <DataPreview data={generated} customCols={customCols} locEnabled={locEnabled}/>

              {/* ── Master Data ── */}
              <MasterDataPanel generated={generated} locEnabled={locEnabled} format={params.format} params={params}/>

              {/* Output toolbar */}
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10,flexWrap:"wrap",gap:6}}>
                <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                  <span style={S.badge}>{generated.length.toLocaleString()} rows</span>
                  <span style={{fontSize:11,color:T.txt3}}>"{useCase}"</span>
                  <span style={{fontSize:9,color:"#92600A",background:T.goldL,border:`1px solid ${T.gold}30`,borderRadius:100,padding:"2px 7px"}}>★ 8 dim cols</span>
                  <span style={{fontSize:9,color:T.success,background:T.successL,border:"1px solid #10b98130",borderRadius:100,padding:"2px 7px"}}>⏱ {params.dateGranularity} · {params.dateHorizonStart}–{params.dateHorizonEnd}</span>
                  {locEnabled&&<span style={{fontSize:9,color:T.cyan,background:T.cyanL,border:"1px solid #0891b230",borderRadius:100,padding:"2px 7px"}}>📍 location</span>}
                  {customCols.length>0&&<span style={{fontSize:9,color:T.pink,background:T.pinkL,border:`1px solid ${T.pink}30`,borderRadius:100,padding:"2px 7px"}}>◆ {customCols.length} custom</span>}
                </div>
                <div style={{display:"flex",gap:6,alignItems:"center"}}>
                  {params.format!=="table"&&params.format!=="xlsx"&&(
                    <button style={actBtn} onClick={handleCopy}>{copied?"✓ Copied!":"Copy"}</button>
                  )}
                  {params.format!=="xlsx"&&params.format!=="table"&&(
                    <button style={actBtn} onClick={handleDownload}>↓ .{params.format}</button>
                  )}
                  <button style={xlsBtn} onClick={doXLSX}>⬇ Excel (.xlsx)</button>
                </div>
              </div>

              {/* Output */}
              {params.format==="table"
                ?<DataTable data={generated} customCols={customCols}/>
                :<pre style={S.pre} ref={outputRef}>
                  {getTextOutput().slice(0,80000)}
                  {getTextOutput().length>80000?"\n\n… display truncated — use ⬇ Excel or Download for full data":""}
                </pre>
              }
            </>
          )}
        </div>
      </div>
    </div>
  );
}
