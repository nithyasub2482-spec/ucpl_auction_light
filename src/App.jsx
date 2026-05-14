import React, { useState, useEffect, useRef, useCallback } from 'react';
import * as XLSX from 'xlsx';

// ─── Constants ────────────────────────────────────────────────────────────────
const DEFAULT_TEAMS = [
  { id:'MI',  name:'Mumbai Indians',        shortName:'MI',   owner:'Mukesh Patel',    purse:9000,  logo:'🔵' },
  { id:'CSK', name:'Chennai Super Kings',   shortName:'CSK',  owner:'N. Srinivasan',   purse:8500,  logo:'🟡' },
  { id:'RCB', name:'Royal Challengers',     shortName:'RCB',  owner:'Vijay Mallya Jr.',purse:10000, logo:'🔴' },
  { id:'KKR', name:'Kolkata Knight Riders', shortName:'KKR',  owner:'Shah Rukh Khan',  purse:7500,  logo:'🟣' },
  { id:'DC',  name:'Delhi Capitals',        shortName:'DC',   owner:'Parth Jindal',    purse:8000,  logo:'🔷' },
  { id:'PBKS',name:'Punjab Kings',          shortName:'PBKS', owner:'Preity Zinta',    purse:9500,  logo:'⚪' },
];

const DEFAULT_PLAYERS = [
  { id:1,  name:'Virat Kohli',       role:'Batsman',     country:'India',     age:35, category:'ICON',    basePrice:200, rating:98, stats:{matches:237, runs:7000,  avg:52.3, sr:139.2} },
  { id:2,  name:'Jasprit Bumrah',    role:'Fast Bowler', country:'India',     age:30, category:'ICON',    basePrice:200, rating:96, stats:{matches:120, wickets:145, economy:7.4, avg:24.1} },
  { id:3,  name:'Rohit Sharma',      role:'Batsman',     country:'India',     age:37, category:'ICON',    basePrice:200, rating:95, stats:{matches:227, runs:6000,  avg:48.5, sr:130.4} },
  { id:4,  name:'Mitchell Starc',    role:'Fast Bowler', country:'Australia', age:34, category:'OVERSEAS',basePrice:150, rating:90, stats:{matches:98,  wickets:110, economy:8.1, avg:27.3} },
  { id:5,  name:'KL Rahul',          role:'WK-Batsman',  country:'India',     age:32, category:'ELITE',   basePrice:100, rating:88, stats:{matches:132, runs:4500,  avg:45.7, sr:135.8} },
  { id:6,  name:'Pat Cummins',       role:'Fast Bowler', country:'Australia', age:31, category:'OVERSEAS',basePrice:150, rating:89, stats:{matches:105, wickets:102, economy:8.5, avg:28.9} },
  { id:7,  name:'Ravindra Jadeja',   role:'All-Rounder', country:'India',     age:35, category:'ELITE',   basePrice:100, rating:91, stats:{matches:210, wickets:130, runs:2800, avg:32.4} },
  { id:8,  name:'Suryakumar Yadav',  role:'Batsman',     country:'India',     age:33, category:'ELITE',   basePrice:100, rating:93, stats:{matches:110, runs:3800,  avg:44.8, sr:165.2} },
  { id:9,  name:'Jos Buttler',       role:'WK-Batsman',  country:'England',   age:33, category:'OVERSEAS',basePrice:100, rating:87, stats:{matches:88,  runs:3200,  avg:39.5, sr:149.7} },
  { id:10, name:'Hardik Pandya',     role:'All-Rounder', country:'India',     age:30, category:'ELITE',   basePrice:150, rating:86, stats:{matches:105, wickets:65,  runs:2200, avg:30.1} },
  { id:11, name:'Shreyas Iyer',      role:'Batsman',     country:'India',     age:29, category:'PREMIUM', basePrice:75,  rating:82, stats:{matches:98,  runs:3100,  avg:38.2, sr:128.5} },
  { id:12, name:'Mohammed Siraj',    role:'Fast Bowler', country:'India',     age:30, category:'PREMIUM', basePrice:75,  rating:80, stats:{matches:85,  wickets:88,  economy:8.3, avg:26.7} },
  { id:13, name:'Tim David',         role:'Batsman',     country:'Singapore', age:28, category:'OVERSEAS',basePrice:50,  rating:79, stats:{matches:55,  runs:1800,  avg:35.6, sr:158.9} },
  { id:14, name:'Arshdeep Singh',    role:'Fast Bowler', country:'India',     age:25, category:'RISING',  basePrice:40,  rating:77, stats:{matches:68,  wickets:72,  economy:8.7, avg:25.3} },
  { id:15, name:'Shubman Gill',      role:'Batsman',     country:'India',     age:24, category:'RISING',  basePrice:50,  rating:83, stats:{matches:72,  runs:2400,  avg:42.1, sr:131.6} },
];

const INCREMENTS = [5,10,20,25,50];
const TEAM_LOGOS = ['🔵','🟡','🔴','🟣','🔷','⚪','🟠','🟢','🟤','⚫'];
const CAT_COLOR  = { ICON:'#FFD700', ELITE:'#E040FB', PREMIUM:'#40C4FF', OVERSEAS:'#69F0AE', RISING:'#FF6E40' };
const ROLE_ICON  = { 'Batsman':'🏏', 'Fast Bowler':'🎯', 'WK-Batsman':'🧤', 'All-Rounder':'⚡', 'Spinner':'🌀' };
const fl = v => `₹${v}L`;

// ─── FSA helpers ──────────────────────────────────────────────────────────────
const FSA_SUPPORTED = typeof window !== 'undefined' && 'showOpenFilePicker' in window;

async function openFileHandle() {
  const [handle] = await window.showOpenFilePicker({
    types:[{ description:'Excel Files', accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']} }],
    multiple:false,
  });
  return handle;
}

async function readWorkbook(handle) {
  const file = await handle.getFile();
  return XLSX.read(await file.arrayBuffer(), { type:'array' });
}

async function writeWorkbook(handle, wb) {
  const buf      = XLSX.write(wb, { type:'array', bookType:'xlsx' });
  const writable = await handle.createWritable();
  await writable.write(buf);
  await writable.close();
}

// ─── Parse Players sheet ──────────────────────────────────────────────────────
// Returns { players, sold, unsold, teamsState }
// The Players sheet is the SINGLE SOURCE OF TRUTH for auction status.
// Columns: ..., Auction Status, Sold Price (L), Winning Team
function parsePlayersSheet(wb, teamsSeed) {
  if (!wb.SheetNames.includes('Players')) return { players: DEFAULT_PLAYERS, sold:[], unsold:[], teamsState:null };

  const rows = XLSX.utils.sheet_to_json(wb.Sheets['Players'], { range:1 });

  const players = [];
  const sold    = [];
  const unsold  = [];

  // Build team map to reconstruct squads from Players sheet directly
  const teamMap = {};
  (teamsSeed || DEFAULT_TEAMS).forEach(t => { teamMap[t.id] = { ...t, squad:[], spent:0 }; });

  rows.forEach((r, i) => {
    if (!r['Name']) return;
    const player = {
      id:        Number(r['ID'] ?? i+1),
      name:      String(r['Name']),
      role:      String(r['Role'] ?? 'Batsman'),
      country:   String(r['Country'] ?? 'India'),
      age:       Number(r['Age'] ?? 25),
      category:  String(r['Category'] ?? 'PREMIUM'),
      basePrice: Number(r['Base Price (L)'] ?? 20),
      rating:    Number(r['Rating'] ?? 75),
      stats: {
        matches: r['Matches']     ? Number(r['Matches'])     : undefined,
        runs:    r['Runs']        ? Number(r['Runs'])        : undefined,
        avg:     r['Batting Avg'] ? Number(r['Batting Avg']) : undefined,
        sr:      r['Strike Rate'] ? Number(r['Strike Rate']) : undefined,
        wickets: r['Wickets']     ? Number(r['Wickets'])     : undefined,
        economy: r['Economy']     ? Number(r['Economy'])     : undefined,
      },
      notes: String(r['Notes'] ?? ''),
    };
    players.push(player);

    const status  = String(r['Auction Status'] ?? 'PENDING').trim().toUpperCase();
    const price   = r['Sold Price (L)'] ? Number(r['Sold Price (L)']) : 0;
    const teamId  = r['Winning Team'] ? String(r['Winning Team']).trim() : '';

    if (status === 'SOLD' && teamId && price > 0) {
      sold.push({ player, team:teamId, price, time:'' });
      if (teamMap[teamId]) {
        teamMap[teamId].squad.push({ ...player, soldPrice:price });
        teamMap[teamId].spent += price;
      }
    } else if (status === 'UNSOLD') {
      unsold.push(player);
    }
    // PENDING → goes into queue (handled by engine)
  });

  return { players, sold, unsold, teamsState: Object.values(teamMap) };
}

function parseTeamsSheet(wb) {
  if (!wb.SheetNames.includes('Teams')) return null;
  const rows = XLSX.utils.sheet_to_json(wb.Sheets['Teams'], { range:1 });
  return rows.map((r,i) => ({
    id:        String(r['Team ID'] ?? `T${i+1}`),
    name:      String(r['Full Name'] ?? ''),
    shortName: String(r['Short Name'] ?? r['Team ID'] ?? `T${i+1}`),
    owner:     String(r['Owner'] ?? ''),
    purse:     Number(r['Purse (L)'] ?? 5000),
    logo:      TEAM_LOGOS[i % TEAM_LOGOS.length],
  })).filter(t => t.name);
}

// ─── Write auction status back into Players sheet (in-place) ─────────────────
// This is the KEY write-back: updates Auction Status / Sold Price / Winning Team
// columns in the Players sheet so the next upload restores state perfectly.
function writePlayersStatusBack(wb, soldPlayers, unsoldPlayers) {
  if (!wb.SheetNames.includes('Players')) return;
  const ws = wb.Sheets['Players'];

  // Find column indices for our 3 status columns (row 2 = header row, index 1 in sheet_to_json)
  // We read the raw header row to locate them dynamically
  const range   = XLSX.utils.decode_range(ws['!ref']);
  const headerRow = 2; // 1-indexed (row 1 = banner, row 2 = headers)

  let statusCol = -1, priceCol = -1, teamCol = -1;
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr  = XLSX.utils.encode_cell({ r: headerRow - 1, c }); // 0-indexed
    const cell  = ws[addr];
    const val   = cell ? String(cell.v).trim() : '';
    if (val === 'Auction Status') statusCol = c;
    if (val === 'Sold Price (L)') priceCol  = c;
    if (val === 'Winning Team')   teamCol   = c;
  }

  if (statusCol < 0) {
    // Columns not found — append them at the end
    const lastCol  = range.e.c + 1;
    statusCol = lastCol;
    priceCol  = lastCol + 1;
    teamCol   = lastCol + 2;
    // Write headers
    ws[XLSX.utils.encode_cell({ r: headerRow - 1, c: statusCol })] = { v:'Auction Status', t:'s' };
    ws[XLSX.utils.encode_cell({ r: headerRow - 1, c: priceCol  })] = { v:'Sold Price (L)',  t:'s' };
    ws[XLSX.utils.encode_cell({ r: headerRow - 1, c: teamCol   })] = { v:'Winning Team',    t:'s' };
  }

  // Build lookup maps for quick access
  const soldMap   = {};
  const unsoldSet = new Set();
  soldPlayers.forEach(s   => { soldMap[s.player.id]  = s; });
  unsoldPlayers.forEach(u => { unsoldSet.add(u.id); });

  // Iterate data rows (row 3 onwards, 1-indexed = r index 2 onwards, 0-indexed)
  const dataStartRow = headerRow; // 0-indexed: row index 2 = sheet row 3
  for (let r = dataStartRow; r <= range.e.r; r++) {
    // Get player ID from column A (first col)
    const idCell = ws[XLSX.utils.encode_cell({ r, c: range.s.c })];
    if (!idCell) continue;
    const pid = Number(idCell.v);
    if (!pid) continue;

    let statusVal = 'PENDING';
    let priceVal  = '';
    let teamVal   = '';

    if (soldMap[pid]) {
      statusVal = 'SOLD';
      priceVal  = soldMap[pid].price;
      teamVal   = soldMap[pid].team;
    } else if (unsoldSet.has(pid)) {
      statusVal = 'UNSOLD';
    }

    ws[XLSX.utils.encode_cell({ r, c: statusCol })] = { v: statusVal, t:'s' };
    ws[XLSX.utils.encode_cell({ r, c: priceCol  })] = priceVal !== '' ? { v: priceVal, t:'n' } : { v:'', t:'s' };
    ws[XLSX.utils.encode_cell({ r, c: teamCol   })] = { v: teamVal, t:'s' };
  }

  // Also update the sheet range to include new columns if added
  range.e.c = Math.max(range.e.c, teamCol);
  ws['!ref'] = XLSX.utils.encode_range(range);
}

// ─── Also update AuctionResults and PurseTracker sheets ──────────────────────
function updateSummarySheets(wb, soldPlayers, unsoldPlayers, teams, allPlayers) {
  // Remove old summary sheets
  ['AuctionResults', 'PurseTracker'].concat(teams.map(t => t.shortName)).forEach(name => {
    if (wb.SheetNames.includes(name)) {
      wb.SheetNames.splice(wb.SheetNames.indexOf(name), 1);
      delete wb.Sheets[name];
    }
  });

  // AuctionResults
  const results = allPlayers.map((p,i) => {
    const s = soldPlayers.find(x => x.player.id === p.id);
    const u = unsoldPlayers.find(x => x.id === p.id);
    return {
      'Lot #': i+1, 'Player ID': p.id, 'Player Name': p.name,
      'Role': p.role, 'Category': p.category, 'Base Price (L)': p.basePrice,
      'Final Sold Price (L)': s ? s.price : '',
      'Winning Team': s ? s.team : '',
      'Status': s ? 'SOLD' : u ? 'UNSOLD' : 'PENDING',
      'Auctioned At': s ? s.time : '',
    };
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(results), 'AuctionResults');

  // PurseTracker
  const purse = teams.map(t => ({
    'Team ID': t.id, 'Team Name': t.name,
    'Starting Purse (L)': t.purse, 'Amount Spent (L)': t.spent,
    'Remaining (L)': t.purse - t.spent, 'Players Bought': t.squad.length,
    '% Used': t.purse > 0 ? `${Math.round(t.spent/t.purse*100)}%` : '0%',
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(purse), 'PurseTracker');

  // Per-team squad tabs
  teams.forEach(t => {
    if (!t.squad.length) return;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(
      t.squad.map(p => ({ Player:p.name, Role:p.role, Country:p.country, Category:p.category, 'Sold Price (L)':p.soldPrice }))
    ), t.shortName);
  });
}

// ─── Auction Engine ───────────────────────────────────────────────────────────
function useEngine(seedTeams, seedPlayers, onWriteBack) {
  const [teams,     setTeams]     = useState(() => seedTeams.map(t => ({...t, squad:[], spent:0})));
  const [queue,     setQueue]     = useState(seedPlayers);
  const [sold,      setSold]      = useState([]);
  const [unsold,    setUnsold]    = useState([]);
  const [state,     setState]     = useState('LOBBY');
  const [current,   setCurrent]   = useState(null);
  const [bid,       setBid]       = useState(0);
  const [leader,    setLeader]    = useState(null);
  const [history,   setHistory]   = useState([]);
  const [timer,     setTimer]     = useState(30);
  const [notifs,    setNotifs]    = useState([]);
  const [increment, setIncrement] = useState(5);
  const [autoSim,   setAutoSim]   = useState(false);
  const timerRef = useRef(null);
  const autoRef  = useRef(null);
  const snapRef  = useRef({ teams, sold, unsold });

  useEffect(() => { snapRef.current = { teams, sold, unsold }; }, [teams, sold, unsold]);

  const triggerWriteBack = useCallback(() => {
    const { teams:t, sold:s, unsold:u } = snapRef.current;
    onWriteBack(s, u, t, seedPlayers);
  }, [onWriteBack, seedPlayers]);

  const notify = useCallback((msg, type='info') => {
    const id = Date.now();
    setNotifs(n => [...n.slice(-4), {id,msg,type}]);
    setTimeout(() => setNotifs(n => n.filter(x => x.id !== id)), 4000);
  }, []);

  const startTimer = useCallback(() => {
    if (timerRef.current) clearInterval(timerRef.current);
    setTimer(30);
    timerRef.current = setInterval(() => {
      setTimer(t => {
        if (t <= 1) { clearInterval(timerRef.current); setState(s => s==='BIDDING'?'SOLD':s); return 0; }
        return t - 1;
      });
    }, 1000);
  }, []);

  const selectPlayer = useCallback(player => {
    if (timerRef.current) clearInterval(timerRef.current);
    setCurrent(player); setBid(player.basePrice); setLeader(null); setHistory([]);
    setState('BIDDING');
    setQueue(q => q.filter(p => p.id !== player.id));
    startTimer();
    notify(`🎯 ${player.name} — Base ${fl(player.basePrice)}`, 'info');
  }, [startTimer, notify]);

  const placeBid = useCallback((teamId, amount) => {
    setTeams(prev => {
      const t = prev.find(x => x.id === teamId);
      if (!t || t.purse - t.spent < amount) { notify('Insufficient purse!', 'error'); return prev; }
      return prev;
    });
    setBid(amount); setLeader(teamId);
    setHistory(h => [{teamId, amount, time:new Date().toLocaleTimeString()}, ...h.slice(0,9)]);
    if (timerRef.current) clearInterval(timerRef.current);
    startTimer();
    notify(`💰 ${teamId} bids ${fl(amount)}!`, 'success');
  }, [startTimer, notify]);

  const markSold = useCallback(() => {
    if (!current || !leader) return;
    clearInterval(timerRef.current);
    const entry = {player:current, team:leader, price:bid, time:new Date().toLocaleTimeString()};
    setSold(s => { const n=[entry,...s]; snapRef.current.sold=n; return n; });
    setTeams(prev => {
      const n = prev.map(t => t.id===leader
        ? {...t, squad:[...t.squad, {...current, soldPrice:bid}], spent:t.spent+bid} : t);
      snapRef.current.teams = n; return n;
    });
    notify(`🔨 SOLD! ${current.name} → ${leader} @ ${fl(bid)}`, 'success');
    setState('SOLD'); setCurrent(null);
    setTimeout(triggerWriteBack, 150);
  }, [current, leader, bid, notify, triggerWriteBack]);

  const markUnsold = useCallback(() => {
    if (!current) return;
    clearInterval(timerRef.current);
    setUnsold(u => { const n=[...u,current]; snapRef.current.unsold=n; return n; });
    notify(`❌ UNSOLD: ${current.name}`, 'warning');
    setState('UNSOLD'); setCurrent(null);
    setTimeout(triggerWriteBack, 150);
  }, [current, notify, triggerWriteBack]);

  const pause  = useCallback(() => { clearInterval(timerRef.current); setState('PAUSED'); }, []);
  const resume = useCallback(() => { setState('BIDDING'); startTimer(); }, [startTimer]);

  // Called when a new file is opened — resets engine with parsed state
  const resetEngine = useCallback((newTeams, newPlayers, preSold, preUnsold, preTeams) => {
    clearInterval(timerRef.current); clearInterval(autoRef.current);
    const soldIds   = new Set((preSold   || []).map(s => s.player.id));
    const unsoldIds = new Set((preUnsold || []).map(u => u.id));
    const pendingQueue = newPlayers.filter(p => !soldIds.has(p.id) && !unsoldIds.has(p.id));
    setTeams(preTeams ?? newTeams.map(t => ({...t, squad:[], spent:0})));
    setQueue(pendingQueue);
    setSold(preSold   ?? []);
    setUnsold(preUnsold ?? []);
    setCurrent(null); setBid(0); setLeader(null); setHistory([]);
    setState(preSold?.length || preUnsold?.length ? 'PAUSED' : 'LOBBY');
    setTimer(30); setAutoSim(false);
    snapRef.current = {
      teams: preTeams ?? newTeams.map(t => ({...t, squad:[], spent:0})),
      sold:  preSold   ?? [],
      unsold:preUnsold ?? [],
    };
  }, []);

  useEffect(() => {
    if (state !== 'SOLD' && state !== 'UNSOLD') return;
    const t = setTimeout(() => {
      setQueue(q => {
        if (q.length > 0) { selectPlayer(q[0]); }
        else setState('DONE');
        return q;
      });
    }, 1800);
    return () => clearTimeout(t);
  }, [state]);

  useEffect(() => {
    if (autoSim && state === 'BIDDING') {
      autoRef.current = setInterval(() => {
        setTeams(prev => {
          const el = prev.filter(t => t.purse-t.spent >= bid+increment && t.squad.length < 15);
          if (el.length && Math.random() > 0.35) {
            const pick = el[Math.floor(Math.random()*el.length)];
            setTimeout(() => placeBid(pick.id, bid+increment), 400);
          }
          return prev;
        });
      }, 2000);
    } else clearInterval(autoRef.current);
    return () => clearInterval(autoRef.current);
  }, [autoSim, state, bid, increment, placeBid]);

  return {
    teams, queue, current, bid, leader, history, state, timer,
    sold, unsold, notifs, increment, setIncrement, autoSim, setAutoSim,
    allPlayers: seedPlayers,
    selectPlayer, placeBid, markSold, markUnsold, pause, resume, resetEngine,
    startAuction: () => setQueue(q => { if (q.length) selectPlayer(q[0]); return q; }),
  };
}

// ─── UI primitives ────────────────────────────────────────────────────────────
const tbtn = (color, bg) => ({
  background:bg, color, border:`1px solid ${color}55`,
  borderRadius:7, padding:'5px 12px', cursor:'pointer', fontSize:11, fontWeight:600,
});

function Toasts({ notifs }) {
  return (
    <div style={{position:'fixed',top:16,right:16,zIndex:9999,display:'flex',flexDirection:'column',gap:8,maxWidth:340}}>
      {notifs.map(n => (
        <div key={n.id} style={{
          background:n.type==='success'?'#0d2b0d':n.type==='error'?'#2b0d0d':n.type==='warning'?'#2b210d':'#0d1a2b',
          border:`1px solid ${n.type==='success'?'#1a4a1a':n.type==='error'?'#4a1a1a':n.type==='warning'?'#4a3a1a':'#1a2a4a'}`,
          borderRadius:8, padding:'10px 14px', fontSize:13, color:'#eee', animation:'slideIn .3s ease',
        }}>{n.msg}</div>
      ))}
    </div>
  );
}

function StatusBadge({ state }) {
  const map = { LOBBY:['#888','LOBBY'], BIDDING:['#4CAF50','● LIVE'], PAUSED:['#FFA500','⏸ PAUSED'],
    SOLD:['#FFD700','🔨 SOLD'], UNSOLD:['#FF4444','❌ UNSOLD'], DONE:['#4CAF50','✅ DONE'] };
  const [col,label] = map[state]||['#888',state];
  return <div style={{fontSize:11,fontWeight:700,letterSpacing:1.5,padding:'4px 12px',borderRadius:6,
    background:`${col}20`,color:col,border:`1px solid ${col}40`,
    animation:state==='BIDDING'?'blink 2s infinite':'none'}}>{label}</div>;
}

function SyncBadge({ status }) {
  const cfg = { idle:['#888','💾 Linked'], writing:['#40C4FF','✍️ Saving…'], ok:['#4CAF50','✅ Saved'], error:['#FF4444','❌ Failed'], none:['#555','No file'] }[status]||['#555',''];
  return <div style={{fontSize:10,fontWeight:600,padding:'3px 10px',borderRadius:5,
    background:`${cfg[0]}18`,color:cfg[0],border:`1px solid ${cfg[0]}30`}}>{cfg[1]}</div>;
}

function Timer({ value, state }) {
  const pct=value/30*100, col=value<=5?'#FF4444':value<=10?'#FFD700':'#4CAF50';
  const r=30, C=2*Math.PI*r;
  return (
    <div style={{textAlign:'center'}}>
      <div style={{position:'relative',width:72,height:72,margin:'0 auto 4px'}}>
        <svg width="72" height="72" viewBox="0 0 72 72">
          <circle cx="36" cy="36" r={r} fill="none" stroke="rgba(255,255,255,.1)" strokeWidth="5"/>
          <circle cx="36" cy="36" r={r} fill="none" stroke={col} strokeWidth="5"
            strokeDasharray={C} strokeDashoffset={C*(1-pct/100)} strokeLinecap="round"
            transform="rotate(-90 36 36)" style={{transition:'stroke-dashoffset 1s linear,stroke .3s'}}/>
        </svg>
        <div style={{position:'absolute',inset:0,display:'flex',alignItems:'center',justifyContent:'center'}}>
          <span style={{fontSize:20,fontWeight:900,color:col,fontVariantNumeric:'tabular-nums'}}>{value}</span>
        </div>
      </div>
      <div style={{fontSize:10,color:'rgba(255,255,255,.4)',textTransform:'uppercase',letterSpacing:1}}>
        {state==='PAUSED'?'PAUSED':'sec'}
      </div>
    </div>
  );
}

function PlayerCard({ player, compact }) {
  if (!player) return null;
  const cc = CAT_COLOR[player.category]||'#888';
  const stats = Object.entries(player.stats||{}).filter(([,v])=>v!==undefined&&v!=='').slice(0,4);
  return (
    <div style={{background:'rgba(255,255,255,.04)',border:'1px solid rgba(255,255,255,.12)',
      borderRadius:compact?10:14,padding:compact?'10px 14px':'16px 20px',position:'relative',overflow:'hidden'}}>
      <div style={{position:'absolute',top:0,left:0,right:0,height:3,background:`linear-gradient(90deg,${cc},transparent)`}}/>
      <div style={{display:'flex',alignItems:'center',gap:compact?10:14,marginBottom:compact?0:12}}>
        <div style={{width:compact?40:56,height:compact?40:56,borderRadius:'50%',background:`${cc}22`,
          border:`2px solid ${cc}44`,display:'flex',alignItems:'center',justifyContent:'center',
          fontSize:compact?18:26,flexShrink:0}}>{ROLE_ICON[player.role]||'🏏'}</div>
        <div style={{flex:1,minWidth:0}}>
          <div style={{fontWeight:800,fontSize:compact?14:19,color:'#fff',letterSpacing:-.5}}>{player.name}</div>
          <div style={{display:'flex',gap:5,alignItems:'center',marginTop:2,flexWrap:'wrap'}}>
            <span style={{fontSize:10,background:`${cc}22`,color:cc,borderRadius:4,padding:'1px 6px',fontWeight:700,border:`1px solid ${cc}44`}}>{player.category}</span>
            <span style={{fontSize:10,color:'rgba(255,255,255,.45)'}}>{player.role}</span>
            <span style={{fontSize:10,color:'rgba(255,255,255,.35)'}}>🌏 {player.country}</span>
          </div>
        </div>
        <div style={{textAlign:'right',flexShrink:0}}>
          <div style={{fontSize:10,color:'rgba(255,255,255,.4)'}}>Base</div>
          <div style={{fontSize:compact?13:17,fontWeight:800,color:cc}}>{fl(player.basePrice)}</div>
        </div>
      </div>
      {!compact && stats.length>0 && (
        <div style={{display:'grid',gridTemplateColumns:`repeat(${Math.min(stats.length,4)},1fr)`,gap:8,marginTop:12}}>
          {stats.map(([k,v])=>(
            <div key={k} style={{textAlign:'center',background:'rgba(255,255,255,.04)',borderRadius:8,padding:'8px 4px'}}>
              <div style={{fontSize:14,fontWeight:800,color:'#fff'}}>{typeof v==='number'?v.toLocaleString():v}</div>
              <div style={{fontSize:10,color:'rgba(255,255,255,.35)',textTransform:'capitalize'}}>{k}</div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

function TeamBidCard({ team, isLeading, onBid, bid, inc, state }) {
  const rem=team.purse-team.spent, canBid=rem>=bid+inc&&state==='BIDDING';
  const pct=Math.round(team.spent/team.purse*100);
  return (
    <div style={{background:isLeading?'rgba(255,215,0,.08)':'rgba(255,255,255,.03)',
      border:`1px solid ${isLeading?'#FFD700':'rgba(255,255,255,.1)'}`,
      borderRadius:12,padding:'12px 14px',transition:'all .3s',
      boxShadow:isLeading?'0 0 20px rgba(255,215,0,.15)':'none'}}>
      <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',marginBottom:8}}>
        <div style={{display:'flex',alignItems:'center',gap:7}}>
          <span style={{fontSize:18}}>{team.logo}</span>
          <div>
            <div style={{fontWeight:700,fontSize:13,color:'#fff'}}>{team.shortName}</div>
            <div style={{fontSize:10,color:'rgba(255,255,255,.4)'}}>{team.squad.length} players</div>
          </div>
        </div>
        {isLeading && <span style={{fontSize:10,background:'#FFD700',color:'#000',borderRadius:4,padding:'2px 6px',fontWeight:700}}>LEADING</span>}
      </div>
      <div style={{marginBottom:8}}>
        <div style={{height:4,background:'rgba(255,255,255,.1)',borderRadius:2,overflow:'hidden'}}>
          <div style={{height:'100%',width:`${pct}%`,borderRadius:2,transition:'width .5s',
            background:pct>80?'#FF4444':pct>60?'#FFD700':'#4CAF50'}}/>
        </div>
      </div>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}>
        <div>
          <div style={{fontSize:10,color:'rgba(255,255,255,.4)'}}>Remaining</div>
          <div style={{fontSize:13,fontWeight:700,color:rem<100?'#FF4444':'#4CAF50'}}>{fl(rem)}</div>
        </div>
        <button onClick={()=>onBid(team.id,bid+inc)} disabled={!canBid} style={{
          background:canBid?'linear-gradient(135deg,#1565C0,#0D47A1)':'rgba(255,255,255,.05)',
          color:canBid?'#fff':'rgba(255,255,255,.25)',border:'none',borderRadius:7,
          padding:'6px 12px',fontWeight:700,cursor:canBid?'pointer':'not-allowed',fontSize:12}}>
          {canBid?`BID ${fl(bid+inc)}`:'—'}
        </button>
      </div>
    </div>
  );
}

// ─── File Link Panel ──────────────────────────────────────────────────────────
function FileLinkPanel({ fileName, syncStatus, onOpen, hasHandle }) {
  if (!FSA_SUPPORTED) return (
    <div style={{background:'rgba(255,68,68,.08)',border:'1px solid rgba(255,68,68,.25)',borderRadius:12,padding:'16px 20px'}}>
      <div style={{fontWeight:700,color:'#FF6B6B',marginBottom:4}}>⚠️ Chrome / Edge required</div>
      <div style={{fontSize:12,color:'rgba(255,255,255,.5)'}}>
        The File System Access API only works in Chrome or Edge. Please open this app in Chrome to use direct file sync.
      </div>
    </div>
  );
  return (
    <div style={{background:'rgba(255,255,255,.03)',border:'1px solid rgba(255,255,255,.1)',borderRadius:14,padding:'20px 24px'}}>
      <div style={{fontWeight:700,fontSize:15,color:'#fff',marginBottom:4}}>📂 Live Excel File Link</div>
      <div style={{fontSize:12,color:'rgba(255,255,255,.4)',marginBottom:16,lineHeight:1.6}}>
        {hasHandle
          ? `Linked to: ${fileName} — every sale writes back to this file automatically.`
          : 'Open your Excel file. Every sale writes Auction Status, Sold Price & Winning Team back to the Players sheet instantly.'}
      </div>

      <div style={{background:'rgba(255,215,0,.06)',border:'1px solid rgba(255,215,0,.15)',borderRadius:10,padding:'12px 16px',marginBottom:16}}>
        <div style={{fontSize:11,fontWeight:700,color:'#FFD700',marginBottom:8}}>How state is saved in your Excel file:</div>
        <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:8}}>
          {[
            ['Auction Status','SOLD / UNSOLD / PENDING','Set automatically after each player'],
            ['Sold Price (L)','e.g. 250','Final hammer price'],
            ['Winning Team','e.g. MI','Team that won the bid'],
          ].map(([col,eg,desc])=>(
            <div key={col} style={{background:'rgba(255,255,255,.05)',borderRadius:7,padding:'8px 10px'}}>
              <div style={{fontSize:11,fontWeight:700,color:'#fff',marginBottom:2}}>{col}</div>
              <div style={{fontSize:10,color:'#FFD700',marginBottom:2}}>{eg}</div>
              <div style={{fontSize:10,color:'rgba(255,255,255,.4)'}}>{desc}</div>
            </div>
          ))}
        </div>
        <div style={{fontSize:10,color:'rgba(255,255,255,.4)',marginTop:8}}>
          These columns are in the <strong style={{color:'rgba(255,255,255,.7)'}}>Players sheet</strong>.
          On next upload, the app reads them to skip sold/unsold players automatically.
        </div>
      </div>

      <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
        <button onClick={onOpen} style={{
          background:'linear-gradient(135deg,#1565C0,#0D47A1)',color:'#fff',border:'none',
          borderRadius:10,padding:'12px 24px',fontSize:14,fontWeight:700,cursor:'pointer',
          boxShadow:'0 4px 20px rgba(21,101,192,.4)'}}>
          📂 {hasHandle ? 'Reopen / Switch File' : 'Open Auction Excel File'}
        </button>
        <SyncBadge status={syncStatus}/>
      </div>

      {hasHandle && (
        <div style={{marginTop:14,padding:'10px 14px',borderRadius:8,fontSize:12,
          background:'rgba(76,175,80,.08)',border:'1px solid rgba(76,175,80,.2)',color:'rgba(255,255,255,.6)',lineHeight:1.6}}>
          💡 <strong style={{color:'#81C784'}}>After a refresh:</strong> click the button above to reopen the same file.
          The app reads the Auction Status column and automatically skips already-sold/unsold players.
        </div>
      )}
    </div>
  );
}

// ─── Lobby ────────────────────────────────────────────────────────────────────
function LobbyView({ eng, onStart, onOpenFile, fileName, syncStatus, hasHandle }) {
  const { teams, allPlayers, sold, unsold } = eng;
  return (
    <div style={{maxWidth:880,margin:'0 auto',padding:'36px 24px'}}>
      <div style={{textAlign:'center',marginBottom:40}}>
        <div style={{fontSize:12,letterSpacing:4,color:'#FFD700',textTransform:'uppercase',marginBottom:10}}>Premier Cricket League</div>
        <h1 style={{fontSize:46,fontWeight:900,color:'#fff',margin:0,lineHeight:1.1,letterSpacing:-2}}>
          Player Auction <span style={{color:'#FFD700'}}>2024</span>
        </h1>
        <p style={{color:'rgba(255,255,255,.45)',marginTop:12,fontSize:15}}>
          {allPlayers.length} players · {teams.length} franchises · Live bidding
        </p>
      </div>

      <div style={{marginBottom:28}}>
        <FileLinkPanel fileName={fileName} syncStatus={syncStatus} onOpen={onOpenFile} hasHandle={hasHandle}/>
      </div>

      {sold.length>0 && (
        <div style={{background:'rgba(255,215,0,.07)',border:'1px solid rgba(255,215,0,.2)',
          borderRadius:12,padding:'14px 20px',marginBottom:20,
          display:'flex',justifyContent:'space-between',alignItems:'center'}}>
          <div>
            <div style={{fontWeight:700,color:'#FFD700',fontSize:14}}>📊 Restored from Players sheet</div>
            <div style={{fontSize:12,color:'rgba(255,255,255,.5)',marginTop:2}}>
              {sold.length} sold · {unsold.length} unsold · {eng.queue.length} remaining in queue
            </div>
          </div>
        </div>
      )}

      <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:12,marginBottom:28}}>
        {teams.map(t=>(
          <div key={t.id} style={{background:'rgba(255,255,255,.04)',border:'1px solid rgba(255,255,255,.09)',borderRadius:12,padding:'14px 16px'}}>
            <div style={{display:'flex',alignItems:'center',gap:9,marginBottom:6}}>
              <span style={{fontSize:22}}>{t.logo}</span>
              <div>
                <div style={{fontWeight:700,fontSize:13,color:'#fff'}}>{t.shortName}</div>
                <div style={{fontSize:10,color:'rgba(255,255,255,.35)'}}>{t.owner||'—'}</div>
              </div>
            </div>
            <div style={{fontSize:12,color:'rgba(255,255,255,.55)'}}>
              Purse: <strong style={{color:'#4CAF50'}}>{fl(t.purse)}</strong>
              {t.spent>0 && <span style={{color:'#FF6B6B',marginLeft:8}}>Spent: {fl(t.spent)}</span>}
            </div>
          </div>
        ))}
      </div>

      <div style={{display:'flex',gap:14,justifyContent:'center'}}>
        <button onClick={onStart} style={{
          background:'linear-gradient(135deg,#FFD700,#FF8C00)',color:'#000',border:'none',
          borderRadius:12,padding:'14px 40px',fontSize:16,fontWeight:900,
          cursor:'pointer',boxShadow:'0 8px 30px rgba(255,215,0,.25)'}}>
          🔨 {sold.length>0||unsold.length>0 ? 'RESUME AUCTION' : 'START AUCTION'}
        </button>
      </div>
    </div>
  );
}

// ─── Auction View ─────────────────────────────────────────────────────────────
function AuctionView({ eng, syncStatus }) {
  const { teams, queue, current, bid, leader, history, state, timer,
          sold, unsold, allPlayers, increment, setIncrement, autoSim, setAutoSim,
          placeBid, markSold, markUnsold, pause, resume } = eng;
  const [tab, setTab] = useState('sold');
  return (
    <div style={{display:'grid',gridTemplateColumns:'260px 1fr 260px',height:'calc(100vh - 56px)',overflow:'hidden'}}>
      {/* Left */}
      <div style={{borderRight:'1px solid rgba(255,255,255,.08)',padding:'12px 10px',overflowY:'auto',background:'rgba(0,0,0,.25)',display:'flex',flexDirection:'column',gap:9}}>
        <div style={{fontSize:10,letterSpacing:2,color:'rgba(255,255,255,.35)',textTransform:'uppercase',paddingLeft:2,marginBottom:2}}>Franchises</div>
        {teams.map(t=><TeamBidCard key={t.id} team={t} isLeading={leader===t.id} onBid={placeBid} bid={bid} inc={increment} state={state}/>)}
      </div>

      {/* Center */}
      <div style={{display:'flex',flexDirection:'column',overflow:'hidden'}}>
        <div style={{display:'flex',alignItems:'center',gap:8,padding:'10px 18px',borderBottom:'1px solid rgba(255,255,255,.08)',background:'rgba(0,0,0,.2)',flexShrink:0,flexWrap:'wrap'}}>
          <div style={{display:'flex',gap:5,alignItems:'center',flex:1,flexWrap:'wrap'}}>
            <span style={{fontSize:10,color:'rgba(255,255,255,.4)'}}>Inc:</span>
            {INCREMENTS.map(inc=>(
              <button key={inc} onClick={()=>setIncrement(inc)} style={{
                background:increment===inc?'#FFD700':'rgba(255,255,255,.07)',
                color:increment===inc?'#000':'rgba(255,255,255,.6)',
                border:'none',borderRadius:5,padding:'4px 9px',fontSize:11,
                cursor:'pointer',fontWeight:increment===inc?700:400}}>{inc}L</button>
            ))}
          </div>
          <div style={{display:'flex',gap:6,flexWrap:'wrap',alignItems:'center'}}>
            {state==='BIDDING' && <button onClick={pause}      style={tbtn('#FFA500','rgba(255,165,0,.15)')}>⏸ Pause</button>}
            {state==='PAUSED'  && <button onClick={resume}     style={tbtn('#4CAF50','rgba(76,175,80,.15)')}>▶ Resume</button>}
            {(state==='BIDDING'||state==='PAUSED') && leader  && <button onClick={markSold}   style={tbtn('#FFD700','rgba(255,215,0,.15)')}>🔨 SOLD</button>}
            {(state==='BIDDING'||state==='PAUSED') && !leader && <button onClick={markUnsold} style={tbtn('#FF4444','rgba(255,68,68,.15)')}>❌ Unsold</button>}
            <button onClick={()=>setAutoSim(a=>!a)} style={tbtn(autoSim?'#4CAF50':'rgba(255,255,255,.5)',autoSim?'rgba(76,175,80,.15)':'rgba(255,255,255,.07)')}>
              {autoSim?'🤖 Auto ON':'🤖 Auto'}
            </button>
            <SyncBadge status={syncStatus}/>
          </div>
        </div>

        <div style={{flex:1,overflowY:'auto',padding:'20px 24px'}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:18}}>
            <div style={{display:'flex',gap:10,alignItems:'center'}}>
              <StatusBadge state={state}/>
              <span style={{fontSize:12,color:'rgba(255,255,255,.4)'}}>{sold.length} sold · {queue.length} remaining</span>
            </div>
            <Timer value={timer} state={state}/>
          </div>

          {current ? (
            <>
              <PlayerCard player={current}/>
              <div style={{textAlign:'center',padding:'16px 0'}}>
                <div style={{fontSize:11,color:'rgba(255,255,255,.4)',marginBottom:2}}>CURRENT BID</div>
                <div style={{fontSize:48,fontWeight:900,color:'#FFD700',letterSpacing:-1,fontVariantNumeric:'tabular-nums'}}>₹{bid}L</div>
                {leader && <div style={{fontSize:13,color:'rgba(255,255,255,.6)',marginTop:2}}>by {leader}</div>}
              </div>
            </>
          ) : (
            <div style={{textAlign:'center',padding:'50px 20px',color:'rgba(255,255,255,.25)'}}>
              <div style={{fontSize:44,marginBottom:10}}>🔨</div>
              <div style={{fontSize:15}}>{state==='DONE'?'Auction complete! Your Excel file has been fully updated.':'Next player coming up…'}</div>
            </div>
          )}

          {history.length>0 && (
            <div style={{marginTop:18}}>
              <div style={{fontSize:10,letterSpacing:2,color:'rgba(255,255,255,.35)',textTransform:'uppercase',marginBottom:8}}>Bid History</div>
              {history.slice(0,5).map((b,i)=>(
                <div key={i} style={{display:'flex',justifyContent:'space-between',alignItems:'center',
                  background:i===0?'rgba(255,215,0,.07)':'rgba(255,255,255,.03)',
                  border:`1px solid ${i===0?'rgba(255,215,0,.2)':'rgba(255,255,255,.06)'}`,
                  borderRadius:8,padding:'7px 12px',marginBottom:5}}>
                  <span style={{fontSize:12,color:'#fff',fontWeight:i===0?700:400}}>{b.teamId}</span>
                  <span style={{fontSize:13,color:i===0?'#FFD700':'rgba(255,255,255,.5)',fontWeight:700}}>{fl(b.amount)}</span>
                  <span style={{fontSize:10,color:'rgba(255,255,255,.25)'}}>{b.time}</span>
                </div>
              ))}
            </div>
          )}

          {queue.length>0 && (
            <div style={{marginTop:20}}>
              <div style={{fontSize:10,letterSpacing:2,color:'rgba(255,255,255,.35)',textTransform:'uppercase',marginBottom:8}}>Up Next</div>
              {queue.slice(0,3).map(p=><div key={p.id} style={{marginBottom:8}}><PlayerCard player={p} compact/></div>)}
            </div>
          )}
        </div>
      </div>

      {/* Right */}
      <div style={{borderLeft:'1px solid rgba(255,255,255,.08)',padding:'12px 10px',overflowY:'auto',background:'rgba(0,0,0,.25)'}}>
        <div style={{display:'flex',gap:0,marginBottom:12,background:'rgba(255,255,255,.05)',borderRadius:7,padding:2}}>
          {['sold','squads'].map(t=>(
            <button key={t} onClick={()=>setTab(t)} style={{flex:1,
              background:tab===t?'rgba(255,255,255,.1)':'transparent',
              color:tab===t?'#fff':'rgba(255,255,255,.35)',border:'none',borderRadius:5,
              padding:'6px 0',cursor:'pointer',fontSize:11,fontWeight:tab===t?700:400,textTransform:'capitalize'}}>{t}</button>
          ))}
        </div>
        {tab==='sold' && (sold.length===0
          ? <div style={{textAlign:'center',padding:'40px 0',color:'rgba(255,255,255,.25)',fontSize:12}}>No players sold yet</div>
          : sold.map((s,i)=>(
            <div key={i} style={{background:'rgba(255,255,255,.03)',border:'1px solid rgba(255,255,255,.07)',borderRadius:9,padding:'9px 11px',marginBottom:7}}>
              <div style={{display:'flex',justifyContent:'space-between'}}>
                <div><div style={{fontWeight:700,fontSize:12,color:'#fff'}}>{s.player.name}</div><div style={{fontSize:10,color:'rgba(255,255,255,.35)'}}>{s.player.role}</div></div>
                <div style={{textAlign:'right'}}><div style={{fontSize:12,fontWeight:800,color:'#FFD700'}}>{fl(s.price)}</div><div style={{fontSize:10,color:'rgba(255,255,255,.4)'}}>{s.team}</div></div>
              </div>
            </div>
          ))
        )}
        {tab==='squads' && teams.map(t=>(
          <div key={t.id} style={{background:'rgba(255,255,255,.03)',borderRadius:9,padding:'10px 12px',marginBottom:12,border:'1px solid rgba(255,255,255,.06)'}}>
            <div style={{display:'flex',justifyContent:'space-between',marginBottom:7}}>
              <span style={{fontWeight:700,fontSize:12,color:'#fff'}}>{t.logo} {t.shortName}</span>
              <span style={{fontSize:11,color:'#4CAF50'}}>{fl(t.purse-t.spent)} left</span>
            </div>
            {t.squad.length===0
              ? <div style={{fontSize:10,color:'rgba(255,255,255,.25)'}}>No players yet</div>
              : t.squad.map(p=>(
                <div key={p.id} style={{display:'flex',justifyContent:'space-between',fontSize:11,padding:'3px 0',borderBottom:'1px solid rgba(255,255,255,.04)'}}>
                  <span style={{color:'rgba(255,255,255,.75)'}}>{p.name}</span>
                  <span style={{color:'#FFD700'}}>{fl(p.soldPrice)}</span>
                </div>
              ))
            }
          </div>
        ))}
      </div>
    </div>
  );
}

function DashboardView({ eng }) {
  const { teams, sold, unsold } = eng;
  const total = teams.reduce((s,t)=>s+t.spent,0);
  const mostExp = sold.reduce((b,s)=>!b||s.price>b.price?s:b, null);
  const bigSpender = [...teams].sort((a,b)=>b.spent-a.spent)[0];
  return (
    <div style={{padding:'28px 32px',maxWidth:1000,margin:'0 auto'}}>
      <div style={{fontSize:12,letterSpacing:3,color:'#FFD700',textTransform:'uppercase',marginBottom:6}}>Analytics</div>
      <h2 style={{margin:'0 0 24px',fontSize:26,fontWeight:900,color:'#fff'}}>Auction Dashboard</h2>
      <div style={{display:'grid',gridTemplateColumns:'repeat(4,1fr)',gap:14,marginBottom:28}}>
        {[{l:'Total Spent',v:fl(total),i:'💰'},{l:'Players Sold',v:sold.length,i:'✅'},{l:'Unsold',v:unsold.length,i:'❌'},{l:'Avg Price',v:sold.length?`₹${Math.round(total/sold.length)}L`:'—',i:'📊'}].map(k=>(
          <div key={k.l} style={{background:'rgba(255,255,255,.04)',border:'1px solid rgba(255,255,255,.09)',borderRadius:12,padding:'16px 18px'}}>
            <div style={{fontSize:22,marginBottom:7}}>{k.i}</div>
            <div style={{fontSize:22,fontWeight:900,color:'#fff',marginBottom:3}}>{k.v}</div>
            <div style={{fontSize:11,color:'rgba(255,255,255,.4)'}}>{k.l}</div>
          </div>
        ))}
      </div>
      <div style={{background:'rgba(255,255,255,.03)',border:'1px solid rgba(255,255,255,.08)',borderRadius:13,padding:'22px 26px',marginBottom:22}}>
        <div style={{fontWeight:700,fontSize:15,color:'#fff',marginBottom:18}}>Team Purse Utilization</div>
        {teams.map(t=>{ const pct=Math.round(t.spent/t.purse*100); return (
          <div key={t.id} style={{marginBottom:14}}>
            <div style={{display:'flex',justifyContent:'space-between',marginBottom:5,alignItems:'center'}}>
              <div style={{display:'flex',alignItems:'center',gap:7}}>
                <span>{t.logo}</span><span style={{fontSize:13,fontWeight:600,color:'#fff'}}>{t.shortName}</span>
                <span style={{fontSize:10,color:'rgba(255,255,255,.35)'}}>{t.squad.length} players</span>
              </div>
              <div style={{display:'flex',gap:14,fontSize:12}}>
                <span style={{color:'#FF6B6B'}}>Spent: {fl(t.spent)}</span>
                <span style={{color:'#4CAF50'}}>Left: {fl(t.purse-t.spent)}</span>
                <span style={{color:'rgba(255,255,255,.4)'}}>{pct}%</span>
              </div>
            </div>
            <div style={{height:7,background:'rgba(255,255,255,.07)',borderRadius:3,overflow:'hidden'}}>
              <div style={{height:'100%',width:`${pct}%`,borderRadius:3,transition:'width .8s',background:pct>80?'#FF4444':pct>60?'#FFD700':'#4CAF50'}}/>
            </div>
          </div>
        ); })}
      </div>
      <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:18}}>
        {mostExp && <div style={{background:'rgba(255,215,0,.06)',border:'1px solid rgba(255,215,0,.2)',borderRadius:13,padding:'18px 22px'}}>
          <div style={{fontSize:10,letterSpacing:2,color:'#FFD700',marginBottom:8}}>💎 MOST EXPENSIVE</div>
          <div style={{fontSize:18,fontWeight:900,color:'#fff',marginBottom:3}}>{mostExp.player.name}</div>
          <div style={{fontSize:28,fontWeight:900,color:'#FFD700'}}>{fl(mostExp.price)}</div>
          <div style={{fontSize:12,color:'rgba(255,255,255,.4)',marginTop:3}}>Bought by {mostExp.team}</div>
        </div>}
        {bigSpender?.spent>0 && <div style={{background:'rgba(76,175,80,.06)',border:'1px solid rgba(76,175,80,.2)',borderRadius:13,padding:'18px 22px'}}>
          <div style={{fontSize:10,letterSpacing:2,color:'#4CAF50',marginBottom:8}}>🏆 BIGGEST SPENDER</div>
          <div style={{fontSize:18,fontWeight:900,color:'#fff',marginBottom:3}}>{bigSpender.logo} {bigSpender.name}</div>
          <div style={{fontSize:28,fontWeight:900,color:'#4CAF50'}}>{fl(bigSpender.spent)}</div>
          <div style={{fontSize:12,color:'rgba(255,255,255,.4)',marginTop:3}}>{bigSpender.squad.length} players acquired</div>
        </div>}
      </div>
    </div>
  );
}

function PlayersView({ eng }) {
  const { sold, unsold, allPlayers } = eng;
  const [filter, setFilter] = useState('all');
  const cats = ['all','ICON','ELITE','PREMIUM','OVERSEAS','RISING'];
  const tagged = allPlayers.map(p => {
    const s=sold.find(x=>x.player.id===p.id), u=unsold.find(x=>x.id===p.id);
    return {...p, status:s?'sold':u?'unsold':'available'};
  });
  const list = filter==='all'?tagged:tagged.filter(p=>p.category===filter);
  return (
    <div style={{padding:'28px 32px'}}>
      <div style={{fontSize:12,letterSpacing:3,color:'#FFD700',textTransform:'uppercase',marginBottom:6}}>Database</div>
      <h2 style={{margin:'0 0 18px',fontSize:26,fontWeight:900,color:'#fff'}}>Player Pool</h2>
      <div style={{display:'flex',gap:7,marginBottom:22,flexWrap:'wrap'}}>
        {cats.map(c=><button key={c} onClick={()=>setFilter(c)} style={{
          background:filter===c?(CAT_COLOR[c]||'#FFD700'):'rgba(255,255,255,.07)',
          color:filter===c?'#000':'rgba(255,255,255,.6)',border:'none',borderRadius:7,
          padding:'6px 14px',cursor:'pointer',fontSize:12,fontWeight:filter===c?700:400,textTransform:'capitalize'}}>{c}</button>)}
      </div>
      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(320px,1fr))',gap:14}}>
        {list.map(p=>(
          <div key={p.id} style={{position:'relative'}}>
            <PlayerCard player={p}/>
            <div style={{position:'absolute',top:10,right:10}}>
              <span style={{fontSize:10,padding:'2px 8px',borderRadius:4,fontWeight:700,
                background:p.status==='sold'?'rgba(255,215,0,.2)':p.status==='unsold'?'rgba(255,68,68,.2)':'rgba(76,175,80,.2)',
                color:p.status==='sold'?'#FFD700':p.status==='unsold'?'#FF6B6B':'#4CAF50'}}>
                {p.status.toUpperCase()}
              </span>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── Root ─────────────────────────────────────────────────────────────────────
export default function App() {
  const [players,    setPlayers]    = useState(DEFAULT_PLAYERS);
  const [initTeams,  setInitTeams]  = useState(DEFAULT_TEAMS);
  const [view,       setView]       = useState('lobby');
  const [engineKey,  setEngineKey]  = useState(0);
  const [fileName,   setFileName]   = useState(null);
  const [syncStatus, setSyncStatus] = useState('none');
  const fileHandleRef = useRef(null);
  const workbookRef   = useRef(null);

  // Called after every SOLD / UNSOLD — writes Players sheet status columns + summary sheets
  const handleWriteBack = useCallback(async (sold, unsold, teams, allPlayers) => {
    if (!fileHandleRef.current || !workbookRef.current) return;
    setSyncStatus('writing');
    try {
      // 1. Update Auction Status / Sold Price / Winning Team in Players sheet
      writePlayersStatusBack(workbookRef.current, sold, unsold);
      // 2. Update AuctionResults, PurseTracker and squad sheets
      updateSummarySheets(workbookRef.current, sold, unsold, teams, allPlayers);
      // 3. Write back to disk
      await writeWorkbook(fileHandleRef.current, workbookRef.current);
      setSyncStatus('ok');
      setTimeout(() => setSyncStatus('idle'), 2500);
    } catch(e) {
      console.error('Write-back failed:', e);
      setSyncStatus('error');
    }
  }, []);

  const eng = useEngine(initTeams, players, handleWriteBack);

  const openFile = useCallback(async () => {
    try {
      const handle = await openFileHandle();
      const wb     = await readWorkbook(handle);
      fileHandleRef.current = handle;
      workbookRef.current   = wb;

      const parsedTeams   = parseTeamsSheet(wb) ?? DEFAULT_TEAMS;
      // Parse Players sheet — this is the single source of truth, reads status columns
      const { players: parsedPlayers, sold, unsold, teamsState } = parsePlayersSheet(wb, parsedTeams);

      setPlayers(parsedPlayers);
      setInitTeams(parsedTeams);
      setFileName(handle.name);
      setSyncStatus('idle');

      eng.resetEngine(parsedTeams, parsedPlayers, sold, unsold, teamsState);
      setEngineKey(k => k+1);
    } catch(e) {
      if (e.name !== 'AbortError') { console.error(e); setSyncStatus('error'); }
    }
  }, [eng]);

  const { state, notifs } = eng;

  const nav = [
    {id:'lobby',icon:'🏟️',label:'Lobby'},{id:'auction',icon:'🔨',label:'Auction'},
    {id:'dashboard',icon:'📊',label:'Analytics'},{id:'players',icon:'👤',label:'Players'},
  ];

  return (
    <div style={{minHeight:'100vh',background:'#090E1A',fontFamily:"'Segoe UI',system-ui,sans-serif",color:'#fff',display:'flex',flexDirection:'column'}}>
      <style>{`
        @keyframes slideIn{from{opacity:0;transform:translateX(20px)}to{opacity:1;transform:translateX(0)}}
        @keyframes blink{0%,100%{opacity:1}50%{opacity:.5}}
        *{box-sizing:border-box}
        ::-webkit-scrollbar{width:4px}::-webkit-scrollbar-thumb{background:rgba(255,255,255,.12);border-radius:4px}
      `}</style>
      <Toasts notifs={notifs}/>
      <div style={{display:'flex',alignItems:'center',padding:'0 20px',height:56,
        borderBottom:'1px solid rgba(255,255,255,.08)',background:'rgba(0,0,0,.5)',
        flexShrink:0,position:'sticky',top:0,zIndex:100}}>
        <div style={{display:'flex',alignItems:'center',gap:8,marginRight:24}}>
          <span style={{fontSize:20}}>🏏</span>
          <span style={{fontWeight:900,fontSize:14,color:'#FFD700'}}>PCL</span>
          <span style={{fontSize:14,color:'rgba(255,255,255,.5)'}}>Auction</span>
          {fileName && <span style={{fontSize:10,background:'rgba(76,175,80,.15)',color:'#81C784',
            borderRadius:4,padding:'2px 7px',border:'1px solid rgba(76,175,80,.3)'}}>📂 {fileName}</span>}
        </div>
        <div style={{display:'flex',gap:2}}>
          {nav.map(item=>(
            <button key={item.id}
              onClick={()=>{ setView(item.id); if(item.id==='auction'&&state==='LOBBY') eng.startAuction(); }}
              style={{background:view===item.id?'rgba(255,215,0,.1)':'transparent',
                color:view===item.id?'#FFD700':'rgba(255,255,255,.45)',border:'none',
                borderRadius:7,padding:'6px 14px',cursor:'pointer',fontSize:12,
                fontWeight:view===item.id?700:400,display:'flex',alignItems:'center',gap:5}}>
              {item.icon} {item.label}
            </button>
          ))}
        </div>
        <div style={{marginLeft:'auto',display:'flex',gap:10,alignItems:'center'}}>
          <SyncBadge status={syncStatus}/><StatusBadge state={state}/>
        </div>
      </div>

      <div style={{flex:1,overflow:'auto'}} key={engineKey}>
        {view==='lobby'     && <LobbyView eng={eng} onStart={()=>{eng.startAuction();setView('auction')}}
                                onOpenFile={openFile} fileName={fileName} syncStatus={syncStatus} hasHandle={!!fileHandleRef.current}/>}
        {view==='auction'   && <AuctionView eng={eng} syncStatus={syncStatus}/>}
        {view==='dashboard' && <DashboardView eng={eng}/>}
        {view==='players'   && <PlayersView eng={eng}/>}
      </div>
    </div>
  );
}
