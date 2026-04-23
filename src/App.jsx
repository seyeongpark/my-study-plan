import { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell } from "recharts";

/* ── Storage ── */
const store = {
  async get(key) {
    try { if (window.storage) { const r = await window.storage.get(key); return r?.value ?? null; } } catch {}
    try { return localStorage.getItem("sp:" + key); } catch {}
    return null;
  },
  async set(key, value) {
    try { if (window.storage) { await window.storage.set(key, value); return; } } catch {}
    try { localStorage.setItem("sp:" + key, value); } catch {}
  },
  async list(prefix) {
    try { if (window.storage) { const r = await window.storage.list(prefix); return r?.keys ?? []; } } catch {}
    try {
      const keys = [];
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (k.startsWith("sp:" + prefix)) keys.push(k.replace("sp:", ""));
      }
      return keys;
    } catch {}
    return [];
  },
};

/* ── Date helpers (ALL local timezone) ── */
function toLocalStr(d) {
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;
}
function getWeekId(dateStr) {
  const d = new Date(dateStr + "T12:00:00");
  const day = d.getDay();
  const mon = new Date(d);
  mon.setDate(d.getDate() - ((day + 6) % 7));
  return toLocalStr(mon);
}
function getWeekDates(wid) {
  const mon = new Date(wid + "T12:00:00");
  return DAY_KEYS.map((_, i) => {
    const d = new Date(mon);
    d.setDate(mon.getDate() + i);
    return toLocalStr(d);
  });
}
function shiftWeek(wid, delta) {
  const d = new Date(wid + "T12:00:00");
  d.setDate(d.getDate() + delta);
  return toLocalStr(d);
}
function getWeekLabel(wid) {
  const ds = getWeekDates(wid);
  const s = new Date(ds[0]+"T12:00:00"), e = new Date(ds[6]+"T12:00:00");
  return `${s.getMonth()+1}/${s.getDate()} ~ ${e.getMonth()+1}/${e.getDate()}`;
}
function fmtDate(d) { const o = new Date(d+"T12:00:00"); return `${o.getMonth()+1}/${o.getDate()}`; }

const DAY_KEYS = ["월","화","수","목","금","토","일"];
const DAY_EN = {"월":"Mon","화":"Tue","수":"Wed","목":"Thu","금":"Fri","토":"Sat","일":"Sun"};
const SUBJ_C = {"영어":"#2D7DD2","영어 심화":"#2D7DD2","면접/자소서":"#E8843C","Playwright":"#17B890","코딩테스트":"#9B59B6","자격증":"#F39C12","주간 회고":"#555","부족한 과목":"#555","휴식":"#aaa","완전 휴식":"#aaa"};
const gc = (s) => SUBJ_C[s] || "#666";
let _idc = Date.now();
const uid = () => "i-" + (_idc++);

const now = new Date();
const todayStr = toLocalStr(now);
const curWeekId = getWeekId(todayStr);

/* ── Defaults ── */
const DEFAULT_ROUTINES = {
  "월":{theme:"핵심 역량 DAY",themeColor:"#E8843C",morning:[{id:"mon-m1",subject:"영어",text:"표현 10개 암기 + 쉐도잉 15분"},{id:"mon-m2",subject:"영어",text:"영작 5문장 (업무 관련)"}],evening:[{id:"mon-e1",subject:"면접/자소서",text:"자소서 작성·퇴고 (1시간)"},{id:"mon-e2",subject:"면접/자소서",text:"면접 답변 구조화 연습 (1시간)"},{id:"mon-e3",subject:"Playwright",text:"실습 & 프로젝트 구축 (2시간)"}]},
  "화":{theme:"사고력 DAY",themeColor:"#9B59B6",morning:[{id:"tue-m1",subject:"영어",text:"기술문서 1편 읽기 + 요약 영작"},{id:"tue-m2",subject:"영어",text:"새 표현 10개 암기"}],evening:[{id:"tue-e1",subject:"코딩테스트",text:"알고리즘 학습 & 문제 풀이 (2시간)"},{id:"tue-e2",subject:"영어 심화",text:"비즈니스 이메일 작성 연습 (1시간)"},{id:"tue-e3",subject:"영어 심화",text:"영어 모의면접 or 회의 시뮬레이션 (1시간)"}]},
  "수":{theme:"기술 전문성 DAY",themeColor:"#17B890",morning:[{id:"wed-m1",subject:"영어",text:"표현 10개 암기 + 쉐도잉 15분"},{id:"wed-m2",subject:"영어",text:"영작 5문장"}],evening:[{id:"wed-e1",subject:"Playwright",text:"프로젝트 설계 / 고급 기능 구현 (2시간)"},{id:"wed-e2",subject:"자격증",text:"이론 학습 (1시간)"},{id:"wed-e3",subject:"자격증",text:"기출 풀이 / 오답 정리 (1시간)"}]},
  "목":{theme:"실전 연습 DAY",themeColor:"#E8843C",morning:[{id:"thu-m1",subject:"영어",text:"기술문서 1편 읽기 + 요약 영작"},{id:"thu-m2",subject:"영어",text:"새 표현 10개 암기"}],evening:[{id:"thu-e1",subject:"면접/자소서",text:"모의면접 녹음 + 셀프 피드백 (1시간)"},{id:"thu-e2",subject:"면접/자소서",text:"회사별 맞춤 자소서 준비 (1시간)"},{id:"thu-e3",subject:"코딩테스트",text:"실전 문제 풀이 - 시간 제한 (2시간)"}]},
  "금":{theme:"마무리 DAY",themeColor:"#F39C12",morning:[{id:"fri-m1",subject:"영어",text:"표현 10개 암기 + 쉐도잉 15분"},{id:"fri-m2",subject:"영어",text:"영작 5문장"}],evening:[{id:"fri-e1",subject:"Playwright",text:"테스트 자동화 실습 / 리팩토링 (2시간)"},{id:"fri-e2",subject:"자격증",text:"모의고사 (1시간)"},{id:"fri-e3",subject:"자격증",text:"오답 정리 & 취약 파트 복습 (1시간)"}]},
  "토":{theme:"회고 & 보충 DAY",themeColor:"#555",morning:[{id:"sat-m1",subject:"주간 회고",text:"이번 주 진도 점검 & 다음 주 계획"}],evening:[{id:"sat-e1",subject:"부족한 과목",text:"밀린 분량 따라잡기 or 약한 부분 집중 (2시간)"},{id:"sat-e2",subject:"면접/자소서",text:"자소서 업데이트 / 지원서 제출 (2시간)"}]},
  "일":{theme:"리프레시 DAY",themeColor:"#aaa",morning:[{id:"sun-m1",subject:"휴식",text:"가벼운 영어 콘텐츠 (영화/팟캐스트)"}],evening:[{id:"sun-e1",subject:"완전 휴식",text:"번아웃 방지 — 쉬는 것도 실력!"}]},
};

const DEFAULT_PHASES = [
  {id:1,title:"기반 다지기",months:"1~2개월차",color:"#E8843C",accent:"#FFF3EB",focus:"면접/자소서 초안 + 영어 습관 + Playwright 기초",details:[{subject:"면접/자소서",emoji:"📝",tasks:["자소서 1차 초안 작성 (경력 정리, 핵심 프로젝트 3개 스토리화)","면접 예상 질문 50개 리스트업 & 답변 초안","QA 엔지니어 직무 면접 빈출 질문 정리","매주 1회 자소서 퇴고 & 답변 다듬기"]},{subject:"영어",emoji:"🌐",tasks:["비즈니스 영어 표현 매일 10개 암기","영어 기술 문서 매일 1편 읽기","쉐도잉 15분 (비즈니스 영어 팟캐스트/유튜브)","영작 일기 매일 5문장"]},{subject:"Playwright",emoji:"🎭",tasks:["공식 문서 정독 & 핵심 개념 노트 정리","로컬 환경 세팅 + 샘플 프로젝트 구축","기본 테스트 작성법 (locator, assertion, fixture)","Page Object Model 패턴 학습 & 적용"]},{subject:"자격증",emoji:"📜",tasks:["목표 자격증 선정 및 시험 일정 확인","교재/강의 구매 및 학습 계획 수립","이론 집중 학습 시작"]},{subject:"코딩테스트",emoji:"💻",tasks:["Python 기초 문법 복습 (자료구조 중심)","프로그래머스 Lv.1 문제 풀이","주요 알고리즘 유형 정리"]}]},
  {id:2,title:"실력 끌어올리기",months:"3~4개월차",color:"#2D7DD2",accent:"#EBF3FB",focus:"면접 실전연습 + 영어 실전 + Playwright 프로젝트",details:[{subject:"면접/자소서",emoji:"📝",tasks:["모의 면접 주 2회 (녹음 후 셀프 피드백)","지원 회사별 자소서 커스터마이징","STAR 기법으로 경험 사례 10개 정리","기술 면접 대비: QA 프로세스, 테스트 전략"]},{subject:"영어",emoji:"🌐",tasks:["영어 모의 면접 주 1회","비즈니스 이메일 실전 작성 연습","기술 문서 읽기 → 요약 영작","영어 회의 시뮬레이션"]},{subject:"Playwright",emoji:"🎭",tasks:["E2E 테스트 프로젝트 설계 & 구축","CI/CD 파이프라인 연동 (GitHub Actions)","API 테스트, Visual Regression 구현","테스트 리포트 생성 & 커스터마이징"]},{subject:"자격증",emoji:"📜",tasks:["기출문제 풀이 시작","오답노트 정리 & 취약 파트 집중","중간 모의고사로 실력 점검"]},{subject:"코딩테스트",emoji:"💻",tasks:["프로그래머스 Lv.2 문제 풀이","DFS/BFS, DP, 그리디 집중 학습","시간 제한 실전 문제 풀기"]}]},
  {id:3,title:"실전 돌입",months:"5~6개월차",color:"#17B890",accent:"#E8F8F3",focus:"적극 지원 + 최종 다듬기 + 포트폴리오 완성",details:[{subject:"면접/자소서",emoji:"📝",tasks:["실제 채용 공고에 적극 지원","면접 피드백 기반 답변 업데이트","압박 면접, 컬쳐핏 면접 대비","연봉 협상 & 처우 협의 시나리오"]},{subject:"영어",emoji:"🌐",tasks:["영어 면접 풀 시뮬레이션","영문 이력서/커버레터 최종 완성","영어 프레젠테이션 연습","매일 영어 뉴스 1편 + 영작 3문장"]},{subject:"Playwright",emoji:"🎭",tasks:["포트폴리오용 프로젝트 GitHub 정리","README, 문서화 완벽 작성","아키텍처 정리 (면접 설명용)","병렬 실행, 크로스 브라우저 구현"]},{subject:"자격증",emoji:"📜",tasks:["시험 응시 & 합격","합격 후 이력서 반영","관련 자격증 추가 검토"]},{subject:"코딩테스트",emoji:"💻",tasks:["실전 모의고사 (시간 제한 엄수)","기업별 유형 분석","Lv.2~3 안정적 풀이 목표"]}]},
];

/* ── Component ── */
export default function StudyPlan() {
  const [tab, setTab] = useState("check");
  const [routines, setRoutines] = useState(DEFAULT_ROUTINES);
  const [phases, setPhases] = useState(DEFAULT_PHASES);
  const [checks, setChecks] = useState({});
  const [memos, setMemos] = useState({});
  const [selDay, setSelDay] = useState(DAY_KEYS[now.getDay()===0?6:now.getDay()-1]);
  const [editId, setEditId] = useState(null);
  const [editTxt, setEditTxt] = useState("");
  const [loaded, setLoaded] = useState(false);
  const [viewWeek, setViewWeek] = useState(curWeekId);
  const [activePhase, setActivePhase] = useState(0);
  const [toast, setToast] = useState(null);
  const [addMode, setAddMode] = useState(null);
  const [newSubj, setNewSubj] = useState("");
  const [newText, setNewText] = useState("");
  const [memoOpen, setMemoOpen] = useState(false);
  // Roadmap edit states
  const [rmEditKey, setRmEditKey] = useState(null);
  const [rmEditTxt, setRmEditTxt] = useState("");
  const [rmAddKey, setRmAddKey] = useState(null);
  const [rmNewTxt, setRmNewTxt] = useState("");

  const fileRef = useRef(null);
  const lastBackupRef = useRef(null);
  const flash = (m) => { setToast(m); setTimeout(()=>setToast(null),2200); };

  /* ── Load ── */
  useEffect(() => {
    (async () => {
      try { const r = await store.get("routines"); if(r) setRoutines(JSON.parse(r)); } catch{}
      try { const r = await store.get("phases"); if(r) setPhases(JSON.parse(r)); } catch{}
      try {
        const keys = await store.list("checks:");
        const all = {};
        for (const k of keys) { try { const r = await store.get(k); if(r) Object.assign(all,JSON.parse(r)); } catch{} }
        if (Object.keys(all).length) setChecks(all);
      } catch{}
      try { const r = await store.get("memos"); if(r) setMemos(JSON.parse(r)); } catch{}
      setLoaded(true);
    })();
  }, []);

  /* ── Catch-up backup on load ── */
  useEffect(() => {
    if (!loaded) return;
    (async () => {
      try {
        const last = await store.get("lastBackupDate");
        if (last && last < todayStr) {
          // There's unbacked data from a previous day → auto-backup yesterday's week
          const yesterdayWeek = getWeekId(last);
          doExportWeek(yesterdayWeek, true);
          flash("이전 미백업 데이터 자동 저장 완료!");
        }
        await store.set("lastBackupDate", todayStr);
      } catch{}
    })();
  }, [loaded]);

  /* ── 23:59 KST auto-backup ── */
  const doExportWeek = useCallback((wid, silent) => {
    try {
      const wb = XLSX.utils.book_new();
      const ds = getWeekDates(wid);
      const rows = [["날짜","요일","시간대","과목","할 일","완료","메모"]];
      DAY_KEYS.forEach((dk,i) => {
        const r = routines[dk]; if(!r)return; const memo = memos[ds[i]]||"";
        r.morning.forEach((it,j)=>rows.push([ds[i],dk,"아침",it.subject,it.text,checks[`${ds[i]}|${it.id}`]?"O":"",j===0?memo:""]));
        r.evening.forEach(it=>rows.push([ds[i],dk,"저녁",it.subject,it.text,checks[`${ds[i]}|${it.id}`]?"O":"",""]));
      });
      const ws = XLSX.utils.aoa_to_sheet(rows);
      ws["!cols"]=[{wch:12},{wch:5},{wch:7},{wch:14},{wch:45},{wch:5},{wch:30}];
      XLSX.utils.book_append_sheet(wb,ws,"주간 루틴");
      const sr=[["과목","전체","완료","달성률"]];
      getSubjStats(wid).forEach(s=>sr.push([s.name,s.total,s.done,`${s.pct}%`]));
      const ws2=XLSX.utils.aoa_to_sheet(sr); ws2["!cols"]=[{wch:14},{wch:7},{wch:7},{wch:8}];
      XLSX.utils.book_append_sheet(wb,ws2,"과목별 통계");
      XLSX.writeFile(wb,`study-plan-${wid}.xlsx`);
      if(!silent) flash("xlsx 저장 완료!");
      store.set("lastBackupDate", todayStr);
    } catch(e) { if(!silent) flash("저장 실패"); }
  }, [routines, checks, memos]);

  useEffect(() => {
    const timer = setInterval(() => {
      const n = new Date(new Date().toLocaleString("en-US",{timeZone:"Asia/Seoul"}));
      const h=n.getHours(), m=n.getMinutes();
      const key = toLocalStr(n);
      if (h===23 && m===59 && lastBackupRef.current!==key) {
        lastBackupRef.current = key;
        doExportWeek(curWeekId, true);
        flash("23:59 자동 백업 완료!");
      }
    }, 30000);
    return () => clearInterval(timer);
  }, [doExportWeek]);

  /* ── Persist helpers ── */
  const saveChecks = useCallback(async(next)=>{
    const byWeek={};
    for(const[k,v]of Object.entries(next)){const wid=getWeekId(k.split("|")[0]);if(!byWeek[wid])byWeek[wid]={};byWeek[wid][k]=v;}
    for(const[wid,data]of Object.entries(byWeek)) await store.set("checks:"+wid,JSON.stringify(data));
  },[]);
  const saveRoutines = useCallback(async(r)=>{ await store.set("routines",JSON.stringify(r)); },[]);
  const savePhases = useCallback(async(p)=>{ await store.set("phases",JSON.stringify(p)); },[]);
  const saveMemos = useCallback(async(m)=>{ await store.set("memos",JSON.stringify(m)); },[]);

  /* ── Derived ── */
  const weekDates = getWeekDates(curWeekId);
  const curDate = weekDates[DAY_KEYS.indexOf(selDay)];
  const getItems = (dk)=>{const r=routines[dk];return[...r.morning.map(i=>({...i,period:"morning"})),...r.evening.map(i=>({...i,period:"evening"}))];};
  const getDayProg = (dateStr,dk)=>{const items=getItems(dk);const t=items.length;const d=items.filter(i=>checks[`${dateStr}|${i.id}`]).length;return{total:t,done:d,pct:t>0?Math.round(d/t*100):0};};
  const getWeekProg = (wid)=>{const ds=getWeekDates(wid);return DAY_KEYS.map((dk,i)=>({day:dk,...getDayProg(ds[i],dk),date:ds[i]}));};
  const getSubjStats = (wid)=>{
    const ds=getWeekDates(wid);const st={};
    DAY_KEYS.forEach((dk,i)=>{getItems(dk).forEach(item=>{
      const s=item.subject;if(!st[s])st[s]={total:0,done:0,color:gc(s)};
      st[s].total++;if(checks[`${ds[i]}|${item.id}`])st[s].done++;
    });});
    return Object.entries(st).map(([n,s])=>({name:n,...s,pct:s.total>0?Math.round(s.done/s.total*100):0})).sort((a,b)=>b.total-a.total);
  };

  /* ── Actions ── */
  const toggle = async(itemId)=>{const key=`${curDate}|${itemId}`;const next={...checks,[key]:!checks[key]};setChecks(next);await saveChecks(next);};
  const startEdit = (item)=>{setEditId(item.id);setEditTxt(item.text);};
  const confirmEdit = async(dk,period,idx)=>{const next=JSON.parse(JSON.stringify(routines));next[dk][period][idx].text=editTxt;setRoutines(next);setEditId(null);await saveRoutines(next);flash("수정 완료!");};
  const deleteItem = async(dk,period,idx)=>{const next=JSON.parse(JSON.stringify(routines));next[dk][period].splice(idx,1);setRoutines(next);await saveRoutines(next);flash("삭제 완료!");};
  const addItem = async(dk,period)=>{
    if(!newSubj.trim()||!newText.trim()){flash("과목과 내용을 입력해주세요");return;}
    const next=JSON.parse(JSON.stringify(routines));
    next[dk][period].push({id:uid(),subject:newSubj.trim(),text:newText.trim()});
    setRoutines(next);setAddMode(null);setNewSubj("");setNewText("");await saveRoutines(next);flash("추가 완료!");
  };
  const updateMemo = async(val)=>{const next={...memos,[curDate]:val};setMemos(next);await saveMemos(next);};

  /* ── Roadmap edit actions ── */
  const rmEdit = (pi,di,ti)=>{setRmEditKey(`${pi}-${di}-${ti}`);setRmEditTxt(phases[pi].details[di].tasks[ti]);};
  const rmConfirmEdit = async(pi,di,ti)=>{const next=JSON.parse(JSON.stringify(phases));next[pi].details[di].tasks[ti]=rmEditTxt;setPhases(next);setRmEditKey(null);await savePhases(next);flash("수정 완료!");};
  const rmDelete = async(pi,di,ti)=>{const next=JSON.parse(JSON.stringify(phases));next[pi].details[di].tasks.splice(ti,1);setPhases(next);await savePhases(next);flash("삭제 완료!");};
  const rmAdd = async(pi,di)=>{
    if(!rmNewTxt.trim()){flash("내용을 입력해주세요");return;}
    const next=JSON.parse(JSON.stringify(phases));next[pi].details[di].tasks.push(rmNewTxt.trim());setPhases(next);setRmAddKey(null);setRmNewTxt("");await savePhases(next);flash("추가 완료!");
  };

  /* ── XLSX import ── */
  const importXlsx = (e)=>{
    const file=e.target.files?.[0];if(!file)return;
    const reader=new FileReader();
    reader.onload=async(ev)=>{
      try{
        const wb=XLSX.read(ev.target.result,{type:"array"});
        const data=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
        const imp={...checks};const impM={...memos};let count=0;
        data.forEach(row=>{
          const ds=String(row["날짜"]||"").trim(),day=String(row["요일"]||"").trim(),per=String(row["시간대"]||"").trim(),subj=String(row["과목"]||"").trim(),text=String(row["할 일"]||"").trim(),done=String(row["완료"]||"").trim()==="O",memo=String(row["메모"]||"").trim();
          if(!ds||!day)return;const r=routines[day];if(!r)return;
          const pool=per==="아침"?r.morning:r.evening;
          const match=pool.find(it=>it.subject===subj&&it.text===text);
          if(match){imp[`${ds}|${match.id}`]=done;count++;}
          if(memo)impM[ds]=memo;
        });
        setChecks(imp);setMemos(impM);await saveChecks(imp);await saveMemos(impM);
        flash(`${count}개 항목 불러오기 완료!`);
      }catch{flash("파일 읽기 실패");}
      e.target.value="";
    };
    reader.readAsArrayBuffer(file);
  };

  if(!loaded)return<div style={{display:"flex",justifyContent:"center",alignItems:"center",height:"100vh",fontFamily:"sans-serif",color:"#999"}}>불러오는 중...</div>;

  const wp=getWeekProg(viewWeek);
  const wDone=wp.reduce((s,d)=>s+d.done,0),wAll=wp.reduce((s,d)=>s+d.total,0),wPct=wAll>0?Math.round(wDone/wAll*100):0;
  const pctColor=(p)=>p>=70?"#17B890":p>=40?"#F39C12":"#E8843C";
  const card={background:"#fff",borderRadius:14,padding:"18px 20px",border:"1px solid #EBEBEB",marginBottom:14};
  const btnS=(bg,c)=>({fontSize:11,padding:"4px 10px",background:bg,color:c,border:"none",borderRadius:6,cursor:"pointer",fontWeight:600});

  /* ── Render helpers ── */
  const renderItem = (item,idx,dk,period)=>{
    const ck=!!checks[`${curDate}|${item.id}`],ed=editId===item.id,color=gc(item.subject);
    return(
      <div key={item.id} style={{display:"flex",alignItems:"flex-start",gap:10,padding:"10px 12px",borderRadius:10,background:ck?"#f0fdf4":"#FAFAF8",marginBottom:6,border:ck?"1px solid #bbf7d0":"1px solid transparent"}}>
        <button onClick={()=>toggle(item.id)} style={{width:22,height:22,borderRadius:6,border:ck?"none":"2px solid #ddd",background:ck?color:"transparent",cursor:"pointer",flexShrink:0,marginTop:1,display:"flex",alignItems:"center",justifyContent:"center",color:"#fff",fontSize:12,fontWeight:700}}>{ck&&"✓"}</button>
        <div style={{flex:1}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
            <span style={{fontSize:11,fontWeight:700,color}}>{item.subject}</span>
            <button onClick={()=>deleteItem(dk,period,idx)} style={{fontSize:10,color:"#ccc",background:"none",border:"none",cursor:"pointer",padding:"2px 4px"}} title="삭제">✕</button>
          </div>
          {ed?(
            <div style={{display:"flex",gap:6,alignItems:"center",marginTop:2}}>
              <input value={editTxt} onChange={e=>setEditTxt(e.target.value)} style={{flex:1,fontSize:13,padding:"4px 8px",border:"1px solid #ddd",borderRadius:6,outline:"none"}} autoFocus onKeyDown={e=>{if(e.key==="Enter")confirmEdit(dk,period,idx);if(e.key==="Escape")setEditId(null);}}/>
              <button onClick={()=>confirmEdit(dk,period,idx)} style={btnS("#1A1A1A","#fff")}>저장</button>
              <button onClick={()=>setEditId(null)} style={btnS("#eee","#333")}>취소</button>
            </div>
          ):(
            <div onClick={()=>startEdit(item)} style={{fontSize:13,color:ck?"#999":"#444",textDecoration:ck?"line-through":"none",cursor:"pointer",lineHeight:1.5,marginTop:2}}>{item.text}</div>
          )}
        </div>
      </div>
    );
  };

  const renderAddForm = (period)=>{
    const isActive=addMode===`${selDay}-${period}`;
    if(!isActive) return <button onClick={()=>{setAddMode(`${selDay}-${period}`);setNewSubj("");setNewText("");}} style={{width:"100%",padding:"10px",borderRadius:10,border:"1px dashed #ddd",background:"transparent",cursor:"pointer",fontSize:13,color:"#bbb",marginTop:4}}>+ 항목 추가</button>;
    return(
      <div style={{padding:"12px",borderRadius:10,background:"#FAFAF8",border:"1px solid #E0E0E0",marginTop:6}}>
        <div style={{display:"flex",gap:6,marginBottom:6}}>
          <input value={newSubj} onChange={e=>setNewSubj(e.target.value)} placeholder="과목명" style={{width:100,fontSize:12,padding:"6px 8px",border:"1px solid #ddd",borderRadius:6,outline:"none"}}/>
          <input value={newText} onChange={e=>setNewText(e.target.value)} placeholder="할 일 내용" style={{flex:1,fontSize:12,padding:"6px 8px",border:"1px solid #ddd",borderRadius:6,outline:"none"}} onKeyDown={e=>{if(e.key==="Enter")addItem(selDay,period);}}/>
        </div>
        <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
          <button onClick={()=>addItem(selDay,period)} style={btnS("#1A1A1A","#fff")}>추가</button>
          <button onClick={()=>setAddMode(null)} style={btnS("#eee","#333")}>취소</button>
        </div>
      </div>
    );
  };

  return(
    <div style={{fontFamily:"'Pretendard','Noto Sans KR',-apple-system,sans-serif",background:"#FAFAF8",minHeight:"100vh",color:"#1A1A1A"}}>
      <link href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css" rel="stylesheet"/>
      <input type="file" ref={fileRef} accept=".xlsx,.xls" style={{display:"none"}} onChange={importXlsx}/>
      {toast&&<div style={{position:"fixed",top:20,left:"50%",transform:"translateX(-50%)",background:"#1A1A1A",color:"#fff",padding:"10px 24px",borderRadius:10,fontSize:13,fontWeight:600,zIndex:999,boxShadow:"0 4px 20px rgba(0,0,0,.2)"}}>{toast}</div>}

      <div style={{background:"linear-gradient(135deg,#1A1A1A,#2C2C2C)",padding:"32px 20px 24px",color:"#fff"}}>
        <div style={{maxWidth:720,margin:"0 auto"}}>
          <div style={{fontSize:12,letterSpacing:3,color:"#888",marginBottom:6}}>6-MONTH GROWTH ROADMAP</div>
          <h1 style={{fontSize:22,fontWeight:800,margin:0}}>QA 엔지니어 이직 성장 플랜</h1>
          <p style={{fontSize:13,color:"#aaa",margin:"6px 0 0"}}>요일별 집중 · 23:59 자동백업 · 루틴 커스텀 · 메모</p>
        </div>
      </div>

      <div style={{maxWidth:720,margin:"0 auto",padding:"0 16px"}}>
        <div style={{display:"flex",marginTop:20,borderRadius:10,overflow:"hidden",border:"1px solid #E0E0E0",background:"#fff"}}>
          {[{k:"check",l:"✅ 오늘 체크"},{k:"roadmap",l:"🗺️ 6개월 로드맵"},{k:"progress",l:"📊 주간 리포트"}].map(t=>(
            <button key={t.k} onClick={()=>setTab(t.k)} style={{flex:1,padding:"12px 6px",border:"none",background:tab===t.k?"#1A1A1A":"transparent",color:tab===t.k?"#fff":"#666",fontSize:13,fontWeight:600,cursor:"pointer"}}>{t.l}</button>
          ))}
        </div>

        {/* ═══ CHECK ═══ */}
        {tab==="check"&&(
          <div style={{marginTop:20,paddingBottom:40}}>
            <div style={{display:"flex",gap:5,marginBottom:16}}>
              {DAY_KEYS.map(d=>{const a=selDay===d,tc=routines[d].themeColor,p=getDayProg(weekDates[DAY_KEYS.indexOf(d)],d);return(
                <button key={d} onClick={()=>setSelDay(d)} style={{flex:1,padding:"8px 2px",borderRadius:10,border:a?`2px solid ${tc}`:"1px solid #E0E0E0",background:a?"#fff":"transparent",cursor:"pointer",textAlign:"center"}}>
                  <div style={{fontSize:14,fontWeight:800,color:a?tc:"#999"}}>{d}</div>
                  <div style={{fontSize:9,color:"#bbb"}}>{DAY_EN[d]}</div>
                  {p.total>0&&<div style={{margin:"4px 4px 0",height:3,background:"#eee",borderRadius:2,overflow:"hidden"}}><div style={{width:`${p.pct}%`,height:"100%",background:tc,borderRadius:2}}/></div>}
                </button>
              );})}
            </div>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:14}}>
              <div style={{padding:"5px 12px",borderRadius:16,background:routines[selDay].themeColor,color:"#fff",fontSize:12,fontWeight:700}}>{routines[selDay].theme}</div>
              <div style={{fontSize:12,color:"#999"}}>{fmtDate(curDate)} ({selDay})</div>
            </div>
            {[{key:"morning",icon:"☀️",label:"아침 1시간",sub:"출근 전"},{key:"evening",icon:"🌙",label:"저녁 4시간",sub:"퇴근 후"}].map(bl=>(
              <div key={bl.key} style={card}>
                <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:12}}>
                  <span style={{fontSize:18}}>{bl.icon}</span><span style={{fontWeight:700,fontSize:15}}>{bl.label}</span><span style={{fontSize:11,color:"#999",marginLeft:"auto"}}>{bl.sub}</span>
                </div>
                {routines[selDay][bl.key].map((item,idx)=>renderItem(item,idx,selDay,bl.key))}
                {renderAddForm(bl.key)}
              </div>
            ))}
            <div style={card}>
              <button onClick={()=>setMemoOpen(!memoOpen)} style={{width:"100%",display:"flex",alignItems:"center",justifyContent:"space-between",background:"none",border:"none",cursor:"pointer",padding:0}}>
                <div style={{display:"flex",alignItems:"center",gap:8}}><span style={{fontSize:18}}>📝</span><span style={{fontWeight:700,fontSize:15,color:"#1A1A1A"}}>오늘의 메모</span></div>
                <span style={{fontSize:12,color:"#bbb",transform:memoOpen?"rotate(180deg)":"none",transition:"transform .2s"}}>▼</span>
              </button>
              {memoOpen&&<textarea value={memos[curDate]||""} onChange={e=>updateMemo(e.target.value)} placeholder="공부하면서 느낀 점, 내일 할 일, 기억할 것 등..." style={{width:"100%",marginTop:12,padding:12,border:"1px solid #eee",borderRadius:10,fontSize:13,lineHeight:1.6,minHeight:100,resize:"vertical",outline:"none",fontFamily:"inherit",background:"#FAFAF8",boxSizing:"border-box"}}/>}
            </div>
            {(()=>{const p=getDayProg(curDate,selDay);return(
              <div style={{...card,textAlign:"center"}}>
                <div style={{fontSize:13,color:"#999",marginBottom:4}}>오늘 진행률</div>
                <div style={{fontSize:32,fontWeight:800,color:pctColor(p.pct)}}>{p.pct}%</div>
                <div style={{fontSize:12,color:"#bbb"}}>{p.done} / {p.total} 완료</div>
                <div style={{height:6,background:"#f0f0f0",borderRadius:3,marginTop:10,overflow:"hidden"}}><div style={{width:`${p.pct}%`,height:"100%",background:pctColor(p.pct),borderRadius:3,transition:"width .3s"}}/></div>
              </div>
            );})()}
          </div>
        )}

        {/* ═══ ROADMAP ═══ */}
        {tab==="roadmap"&&(
          <div style={{marginTop:20,paddingBottom:40}}>
            <div style={{display:"flex",gap:8,marginBottom:20}}>
              {phases.map((ph,i)=>(
                <button key={ph.id} onClick={()=>setActivePhase(i)} style={{flex:1,padding:"14px 8px",borderRadius:10,border:activePhase===i?`2px solid ${ph.color}`:"1px solid #E0E0E0",background:activePhase===i?ph.accent:"#fff",cursor:"pointer",textAlign:"center"}}>
                  <div style={{fontSize:11,color:ph.color,fontWeight:700,letterSpacing:1}}>PHASE {ph.id}</div>
                  <div style={{fontSize:14,fontWeight:800,marginTop:4}}>{ph.title}</div>
                  <div style={{fontSize:11,color:"#999",marginTop:2}}>{ph.months}</div>
                </button>
              ))}
            </div>
            {(()=>{const ph=phases[activePhase];const pi=activePhase;return(<div>
              <div style={{background:ph.accent,borderRadius:12,padding:"14px 18px",marginBottom:16,borderLeft:`4px solid ${ph.color}`}}>
                <div style={{fontSize:13,fontWeight:700,color:ph.color}}>🎯 {ph.focus}</div>
              </div>
              {ph.details.map((det,di)=>(
                <div key={di} style={{background:"#fff",borderRadius:12,padding:18,border:"1px solid #EBEBEB",marginBottom:12}}>
                  <div style={{fontWeight:700,fontSize:15,marginBottom:12}}>{det.emoji} {det.subject}</div>
                  {det.tasks.map((t,ti)=>{
                    const ek=`${pi}-${di}-${ti}`;
                    const isEditing=rmEditKey===ek;
                    return(
                      <div key={ti} style={{display:"flex",gap:8,fontSize:13,lineHeight:1.5,color:"#444",marginBottom:6,alignItems:"flex-start"}}>
                        <span style={{color:ph.color,fontWeight:700,flexShrink:0,marginTop:1}}>·</span>
                        {isEditing?(
                          <div style={{flex:1,display:"flex",gap:6,alignItems:"center"}}>
                            <input value={rmEditTxt} onChange={e=>setRmEditTxt(e.target.value)} style={{flex:1,fontSize:13,padding:"4px 8px",border:"1px solid #ddd",borderRadius:6,outline:"none"}} autoFocus onKeyDown={e=>{if(e.key==="Enter")rmConfirmEdit(pi,di,ti);if(e.key==="Escape")setRmEditKey(null);}}/>
                            <button onClick={()=>rmConfirmEdit(pi,di,ti)} style={btnS("#1A1A1A","#fff")}>저장</button>
                            <button onClick={()=>setRmEditKey(null)} style={btnS("#eee","#333")}>취소</button>
                          </div>
                        ):(
                          <div style={{flex:1,display:"flex",justifyContent:"space-between",alignItems:"center",gap:8}}>
                            <span onClick={()=>rmEdit(pi,di,ti)} style={{cursor:"pointer",flex:1}}>{t}</span>
                            <button onClick={()=>rmDelete(pi,di,ti)} style={{fontSize:10,color:"#ccc",background:"none",border:"none",cursor:"pointer",flexShrink:0}}>✕</button>
                          </div>
                        )}
                      </div>
                    );
                  })}
                  {rmAddKey===`${pi}-${di}`?(
                    <div style={{display:"flex",gap:6,marginTop:8,alignItems:"center"}}>
                      <span style={{color:ph.color,fontWeight:700}}>·</span>
                      <input value={rmNewTxt} onChange={e=>setRmNewTxt(e.target.value)} placeholder="새 항목" style={{flex:1,fontSize:13,padding:"4px 8px",border:"1px solid #ddd",borderRadius:6,outline:"none"}} autoFocus onKeyDown={e=>{if(e.key==="Enter")rmAdd(pi,di);if(e.key==="Escape")setRmAddKey(null);}}/>
                      <button onClick={()=>rmAdd(pi,di)} style={btnS("#1A1A1A","#fff")}>추가</button>
                      <button onClick={()=>setRmAddKey(null)} style={btnS("#eee","#333")}>취소</button>
                    </div>
                  ):(
                    <button onClick={()=>{setRmAddKey(`${pi}-${di}`);setRmNewTxt("");}} style={{width:"100%",padding:8,borderRadius:8,border:"1px dashed #ddd",background:"transparent",cursor:"pointer",fontSize:12,color:"#bbb",marginTop:6}}>+ 항목 추가</button>
                  )}
                </div>
              ))}
            </div>);})()}
          </div>
        )}

        {/* ═══ PROGRESS ═══ */}
        {tab==="progress"&&(
          <div style={{marginTop:20,paddingBottom:40}}>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
              <div style={{display:"flex",alignItems:"center",gap:8}}>
                <button onClick={()=>setViewWeek(shiftWeek(viewWeek,-7))} style={{width:32,height:32,borderRadius:8,border:"1px solid #ddd",background:"#fff",cursor:"pointer",fontSize:14}}>←</button>
                <span style={{fontSize:14,fontWeight:700}}>{getWeekLabel(viewWeek)}</span>
                <button onClick={()=>{const nw=shiftWeek(viewWeek,7);if(nw<=todayStr)setViewWeek(nw);}} style={{width:32,height:32,borderRadius:8,border:"1px solid #ddd",background:"#fff",cursor:"pointer",fontSize:14}}>→</button>
                {viewWeek!==curWeekId&&<button onClick={()=>setViewWeek(curWeekId)} style={{fontSize:11,padding:"4px 10px",background:"#1A1A1A",color:"#fff",border:"none",borderRadius:6,cursor:"pointer",fontWeight:600}}>이번 주</button>}
              </div>
              <div style={{display:"flex",gap:6}}>
                <button onClick={()=>fileRef.current?.click()} style={{padding:"8px 12px",borderRadius:8,border:"1px solid #ddd",background:"#fff",fontSize:12,fontWeight:600,cursor:"pointer"}}>📂 불러오기</button>
                <button onClick={()=>doExportWeek(viewWeek,false)} style={{padding:"8px 12px",borderRadius:8,border:"none",background:"#17B890",color:"#fff",fontSize:12,fontWeight:700,cursor:"pointer"}}>📥 xlsx 저장</button>
              </div>
            </div>

            <div style={{...card,textAlign:"center"}}>
              <div style={{fontSize:13,color:"#999",marginBottom:4}}>주간 전체 달성률</div>
              <div style={{fontSize:40,fontWeight:800,color:pctColor(wPct)}}>{wPct}%</div>
              <div style={{fontSize:12,color:"#bbb"}}>{wDone} / {wAll} 완료</div>
              <div style={{height:8,background:"#f0f0f0",borderRadius:4,marginTop:12,overflow:"hidden"}}><div style={{width:`${wPct}%`,height:"100%",background:pctColor(wPct),borderRadius:4,transition:"width .3s"}}/></div>
              {wPct>=70&&<div style={{marginTop:10,fontSize:13,color:"#17B890",fontWeight:600}}>잘 하고 있어요! 이 페이스 유지하세요 💪</div>}
              {wPct>0&&wPct<70&&<div style={{marginTop:10,fontSize:13,color:"#F39C12",fontWeight:600}}>조금만 더 힘내면 목표 달성! 🔥</div>}
            </div>

            <div style={card}>
              <div style={{fontWeight:700,fontSize:15,marginBottom:16}}>요일별 달성률</div>
              <ResponsiveContainer width="100%" height={200}>
                <BarChart data={wp} margin={{top:5,right:5,bottom:5,left:-20}}>
                  <XAxis dataKey="day" tick={{fontSize:13,fontWeight:700}} axisLine={false} tickLine={false}/>
                  <YAxis domain={[0,100]} tick={{fontSize:10}} axisLine={false} tickLine={false} tickFormatter={v=>`${v}%`}/>
                  <Tooltip formatter={v=>[`${v}%`,"달성률"]} labelFormatter={l=>`${l}요일`}/>
                  <Bar dataKey="pct" radius={[6,6,0,0]} maxBarSize={36}>
                    {wp.map((e,i)=><Cell key={i} fill={e.pct>=70?"#17B890":e.pct>=40?"#F39C12":e.pct>0?"#E8843C":"#E0E0E0"}/>)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>

            <div style={card}>
              <div style={{fontWeight:700,fontSize:15,marginBottom:16}}>과목별 달성률</div>
              {getSubjStats(viewWeek).map(s=>(
                <div key={s.name} style={{marginBottom:12}}>
                  <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
                    <span style={{fontSize:13,fontWeight:600}}>{s.name}</span>
                    <span style={{fontSize:12,color:s.color,fontWeight:700}}>{s.done}/{s.total} ({s.pct}%)</span>
                  </div>
                  <div style={{height:14,background:"#f0f0f0",borderRadius:4,overflow:"hidden"}}><div style={{width:`${s.pct}%`,height:"100%",background:s.color,borderRadius:4}}/></div>
                </div>
              ))}
            </div>

            <div style={card}>
              <div style={{fontWeight:700,fontSize:15,marginBottom:14}}>일별 상세</div>
              {wp.map((dp,i)=>{const r=routines[dp.day];return(
                <div key={dp.day} style={{marginBottom:i<6?12:0,paddingBottom:i<6?12:0,borderBottom:i<6?"1px solid #f0f0f0":"none"}}>
                  <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:6}}>
                    <div style={{display:"flex",alignItems:"center",gap:8}}>
                      <div style={{width:28,height:28,borderRadius:7,background:r.themeColor,color:"#fff",display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800,fontSize:12}}>{dp.day}</div>
                      <span style={{fontSize:12,color:"#999"}}>{fmtDate(dp.date)}</span>
                    </div>
                    <span style={{fontSize:13,fontWeight:700,color:dp.pct>0?pctColor(dp.pct):"#ccc"}}>{dp.done}/{dp.total} ({dp.pct}%)</span>
                  </div>
                  <div style={{height:6,background:"#f0f0f0",borderRadius:3,overflow:"hidden"}}><div style={{width:`${dp.pct}%`,height:"100%",background:r.themeColor,borderRadius:3}}/></div>
                </div>
              );})}
            </div>

            <div style={{...card,background:"#1A1A1A",color:"#fff",border:"none",textAlign:"center"}}>
              <div style={{fontSize:11,color:"#888",marginBottom:4}}>🔄 자동 백업</div>
              <div style={{fontSize:13}}>매일 KST 23:59에 자동 저장 · 미백업 시 다음 접속 때 자동 캐치업</div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}