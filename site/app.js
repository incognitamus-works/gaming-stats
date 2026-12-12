/* Game Stats Hub — renders window.STATS (generated from the Excel workbook by tools/extract.py). */
(function () {
  'use strict';

  const DATA = window.STATS;
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => Array.from(el.querySelectorAll(s));
  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const NS = 'http://www.w3.org/2000/svg';
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const SERIES = (i) => `var(--series-${(i % 8) + 1})`;
  const OTHER = 'var(--text-tertiary)';

  const CAT_META = {
    'Haxball': { color: SERIES(0), icon: '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="3"/>', blurb: 'Team leagues, tournaments and 1v1 history' },
    'FIFA': { color: SERIES(1), icon: '<path d="M12 3l2.5 5 5.5.8-4 3.9.9 5.5L12 15.6 7.1 18.2 8 12.7 4 8.8 9.5 8z"/>', blurb: 'Career leagues, cups and team seasons' },
    'PES': { color: SERIES(2), icon: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M12 5v14M3 12h3M18 12h3"/>', blurb: 'Pro Evolution Soccer head-to-heads' },
    'Shooters': { color: SERIES(3), icon: '<circle cx="12" cy="12" r="8"/><path d="M12 2v5M12 17v5M2 12h5M17 12h5"/>', blurb: 'CS:GO and Call of Duty 2 scoreboards' },
    'Rocket League': { color: SERIES(4), icon: '<path d="M5 15c0-5 4-10 10-11 1 6-4 10-9 10l-1 1zM9 15l-3 3M7 13l-3 1M11 17l-1 3"/>', blurb: '2v2 season 2020' },
    'Survival': { color: SERIES(5), icon: '<path d="M12 3l8 4v5c0 5-3.5 8-8 9-4.5-1-8-4-8-9V7z"/>', blurb: 'Infestation encounter log' },
  };

  /* Fixed colours for known categorical values (colour follows the entity, never its rank) */
  const VALUE_COLORS = {
    'OUTCOME': { 'KILLED': 'var(--good)', 'KILLED US': 'var(--bad)', 'TRADED KILLS': 'var(--series-4)', 'SPOTTED': 'var(--series-1)' },
    'STRENGTH': { 'WEAK': '#9dc8f7', 'MEDIUM': '#519ced', 'STRONG': '#1b64be', 'OVERPOWERED': '#0e3d7e' },
    'NICKNAME': { 'UNCERTAIN': 'var(--series-4)' },
  };
  const VALUE_ORDER = { 'STRENGTH': ['WEAK', 'MEDIUM', 'STRONG', 'OVERPOWERED'] };
  const valueColor = (col, v) => (VALUE_COLORS[String(col).trim().toUpperCase()] || {})[String(v).trim().toUpperCase()];

  /* ---------------- glossary ---------------- */
  const GLOSSARY = {
    'GS': 'Goals scored (in team sheets "GS" can also be a team name)',
    'GT': 'Goals taken / conceded — in match logs: game type (2v2, 3v3)',
    'GC': 'Goals conceded', 'GD': 'Goal difference (scored − conceded)',
    'W': 'Wins', 'D': 'Draws (in shooter sheets: deaths)', 'L': 'Losses',
    'P': 'Points (in match logs: penalties)', 'POINTS': 'Points', 'POENI': 'Points', 'BODOVI': 'Points',
    'POS': 'Position', 'POSITION': 'Final league position', 'POZICIJA': 'Position',
    'FH': 'First-half score', 'SH': 'Second-half score', 'FS': 'Final score', 'FINAL SCORE': 'Final score',
    'FG': 'First half / first game score', 'SG': 'Second half / second game score',
    'FH/G': 'First-half score', 'SH/G': 'Second-half score',
    'ET': 'Extra-time score', 'ET1': 'Extra time, first period', 'ET2': 'Extra time, second period',
    'PEN': 'Penalty shoot-out', 'MOTM': 'Man of the match', 'MAN OF THE MATCH': 'Best player of the match', 'MAN OF THE DAY': 'Best player of the day',
    'MVP': 'Most valuable player', 'K': 'Kills', 'KILLS': 'Kills', 'DEATHS': 'Deaths',
    'K/D RAT.': 'Kill / death ratio', 'K/D RATIO': 'Kill / death ratio', 'K-D': 'Kills minus deaths',
    'WR': 'Rounds won', 'LR': 'Rounds lost', 'WR-LR': 'Round difference', 'GP': 'Games played',
    'G': 'Goals', 'A': 'Assists', 'OG': 'Own goals', 'GOALS': 'Goals', 'ASSISTS': 'Assists', 'SELFGOALS': 'Own goals',
    'GOL': 'Goals', 'ASS': 'Assists', 'ODB': 'Saves', 'GR': 'Goal difference', 'GOL,ASS,ODB': 'Goals, assists, saves per player',
    'LKP': 'Last known position (map location)', 'LKR': 'Last known rank',
    'IGRAČ': 'Player', 'IGRAČ #1': 'Player 1', 'IGRAČ #2': 'Player 2', 'IME': 'Name', 'NAME': 'Player name',
    'TIM': 'Team', 'TIM #1': 'Home team', 'TIM #2': 'Away team', 'DATUM': 'Date', 'REZULTAT': 'Result', 'REZ': 'Result',
    'POBJEDNIK': 'Winner', 'WINNER': 'Winner', 'UTAKMICE': 'Matches', 'MEČEVI': 'Matches', 'MEČ': 'Match',
    'TABELA': 'Standings table', 'ZLATO': 'Gold (1st place)', 'SREBRO': 'Silver (2nd place)', 'BRONZA': 'Bronze (3rd place)',
    'KUP': 'Cup', 'LIGA': 'League', 'SEZONA': 'Season', 'REP': 'National team', 'REPREZEN.': 'National team', 'REPRETENTACIJA': 'National team',
    'UKUPNO': 'Total', 'TURNIR': 'Tournament', 'POLUFINALE': 'Semi-final', 'FINALE': 'Final',
    'MAPA': 'Map', 'TIP': 'Match type (2v2, 3v3…)', 'IGRA': 'Game / round', 'GM': 'Game mode (TDM = team deathmatch)',
    'ŽK/CK': 'Yellow / red cards', 'GO RAZLIKA': 'Goal difference', 'RAZLIKA': 'Goal difference', 'GOLOVI': 'Goals',
    'STATISTIKA': 'Statistics', 'UKUPNA STATISTIKA': 'Overall statistics', 'GAME': 'Game number', 'STADIUM': 'Stadium',
    'HOME': 'Home team', 'AWAY': 'Away team', 'SCORE': 'Score', 'PLAYER': 'Player', 'DATE': 'Date', 'CLAN': 'Clan', 'PLAYERS': 'Players',
    'GOLOVI STATISTIKA': 'Goals per match distribution', 'POTS': 'Player of the season', 'KLUB': 'Club',
    'OUTCOME': 'Infestation: what happened — killed (we killed them), killed us, traded kills (both died) or only spotted',
    'STRENGTH': 'Infestation: how strong the opponent was — Weak (L, slab), Medium (S, srednje), Strong (J, jak), Overpowered (OP)',
    'LAST KNOWN POSITION': 'Infestation: map location where the player was met (LKP)',
    'LAST KNOWN RANK': 'Infestation: the player’s in-game rank / reputation (LKR)',
    'NICKNAME': 'Infestation: “Uncertain” means the nickname may be written incorrectly',
    'COUNT': 'Number of entries',
    'SB / GS / M5 / NGO / ABIH': 'Team names used in the team sheets',
  };
  const gloss = (h) => GLOSSARY[String(h).trim().toUpperCase()] || null;

  /* ---------------- value helpers ---------------- */
  const isNum = (v) => typeof v === 'number';
  const isDate = (v) => v && typeof v === 'object' && 'd' in v;
  const isScore = (v) => v && typeof v === 'object' && 's' in v;
  const plain = (v) => v == null ? '' : isDate(v) ? v.d : isScore(v) ? `${v.s[0]} - ${v.s[1]}` : String(v);
  const fmtNum = (n) => Number.isInteger(n) ? n.toLocaleString('en-US') : n.toLocaleString('en-US', { maximumFractionDigits: 2 });
  const fmtDate = (d) => { const [y, m, dd] = d.split('-'); return `${+dd} ${MONTHS[+m - 1]} ${y}`; };
  const norm = (s) => String(s).trim().replace(/\s+/g, ' ');
  const key = (s) => norm(s).toUpperCase();

  /* ---------------- data model ---------------- */
  function analyse(table) {
    const body = table.rows.filter(Array.isArray);
    const n = table.columns.length;
    const cols = table.columns.map((name, j) => {
      const vals = body.map((r) => r[j]).filter((v) => v != null && v !== '—');
      const c = { name, j, count: vals.length, type: 'text' };
      if (!vals.length) return c;
      const nums = vals.filter(isNum).length, dates = vals.filter(isDate).length, scores = vals.filter(isScore).length;
      if (nums >= vals.length * 0.7) c.type = 'num';
      else if (dates >= vals.length * 0.6) c.type = 'date';
      else if (scores >= vals.length * 0.6) c.type = 'score';
      c.distinct = new Set(vals.map(plain)).size;
      return c;
    });
    table.body = body;
    table.cols = cols;
    table.dateCol = cols.find((c) => c.type === 'date' && c.count >= 3) || null;
    table.winnerCol = cols.find((c) => /^(winner|pobjednik)$/i.test(norm(c.name)) && c.count >= 3) || null;
    const label = cols.find((c) => c.type === 'text' && c.count >= 2 && c !== table.winnerCol);
    const numCols = cols.filter((c) => c.type === 'num' && c.count >= 2);
    table.labelCol = label || null;
    table.numCols = numCols;
    table.chartable = !!(label && numCols.length && body.length >= 2 && body.length <= 80 && label.distinct >= body.length * 0.75 && !table.dateCol);
    table.kind = table.dateCol ? 'log' : table.chartable ? 'board' : 'table';
    table.name = table.title || (table.group && table.group.some(Boolean) && table.group.filter(Boolean).join(' / ')) || describe(table);
    void n;
    return table;
  }

  function describe(t) {
    const H = t.columns.map((c) => key(c));
    const first = H[0];
    const rest = t.columns.slice(1).filter((c) => c && c !== 'x');
    const nice = (arr) => [...new Set(arr)].slice(0, 3).join(', ');
    if (t.kind === 'log') return t.winnerCol ? 'Match results' : 'Match log';
    if (/^(TIM|TEAM|TIM #1)$/.test(first) && H.includes('W')) return 'Team standings';
    if (/^(TIM #1)$/.test(first)) return 'Fixtures & results';
    if (/^(NAME|IGRAČ|PLAYER|IME)$/.test(first)) return `Player stats — ${nice(rest)}`;
    if (/^(TIM|TEAM)$/.test(first)) return `Team stats — ${nice(rest)}`;
    if (first === 'X' && H.includes('W')) return 'League table';
    if (first && first !== 'X') return `${t.columns[0]}${rest.length ? ' — ' + nice(rest) : ''}`;
    if (rest.length) return nice(rest);
    return 'Summary';
  }

  /* =====================================================================
     Soccer sheets (Haxball, FIFA, PES): friendly names, scoreboards, explanations
     ===================================================================== */
  const SOCCER = new Set(['Haxball', 'FIFA', 'PES']);
  const isSoccer = (s) => s && SOCCER.has(s.category);

  // the same side under an older name (noted in the sheet): count them together
  const WINNER_ALIAS = { 'team-haxball-2014': { 'PRC': 'M5' } };

  const winnerKey = (t, v) => { const k = key(/^x$/i.test(norm(v)) ? 'Draw' : v); const a = (WINNER_ALIAS[t.sheet && t.sheet.id] || {})[k]; return a ? key(a) : k; };

  const SHEET_INFO = {
    'pro-evolution-soccer': 'One-on-one Pro Evolution Soccer matches between Džano and Benjo. Each match shows the club each player used, the final score and how it was reached (first half, second half, extra time, penalties). The two small tables are the overall standings for 2015 and 2016.',
    'team-haxball-2014': 'Team Haxball matches between M5 and FUSTON. M5 played as “PRC” until October 2014 (noted in the log). You will find the overall standings, every match with half-time and extra-time scores, the top scorers and assist makers, and the man of the match per match day.',
    'team-haxball-2015': 'The 2015 Team Haxball season between SB and GS. The first games at the end of 2014 were still pre-season games of M5 vs FUSTON. Matches were played 2 vs 2 or 3 vs 3 (see “Format”).',
    'team-haxball-2016': 'The 2016 Team Haxball season between SB and GS. It was planned as a multi-sport season, but only soccer was played; the basketball, handball, tennis and volleyball tables are still empty (hidden by default). Also includes an ELO rating table and man of the day.',
    'haxball': 'One-on-one Haxball between Džano and Benjo, each playing as a real club (2013–2015). Every fixture was played over two legs (home and away); the final score is the total of both legs and decides the winner.',
    'turniri-haxball': 'Haxball one-on-one tournaments: the Bajram tournament and tournaments #1–#6. Each tournament has its list of matches, its final table and sometimes a final. The tables at the top add up gold, silver and bronze finishes across all tournaments.',
    'fifa-11-ls': 'FIFA 11 leagues (#1–#7). Each league has its own table, the club matches, the national-team matches and, from league #3, a cup. Summary tables count league and cup medals per player and show which clubs and national teams everyone picked.',
    'fifa-11-ts': 'FIFA 11 team matches between SB and GS. For every match you see the club or national team each side used, the score per half and the winner, plus a goals and assists table per player.',
    'fifa-16': 'Two FIFA 16 series: Derry City vs Cork City and Galway vs Limerick. Each has its standings, every match with the man of the match, and the full squad with goals per player.',
    'fifa-17-old': 'The first version of the FIFA 17 league between Barcelona, Chapecoense and Inter. The match list is grouped by season; each season also has a league table and a national-team cup. The medal table counts league and cup titles.',
    'fifa-17-ls': 'The main FIFA 17 league between Džano, Benjo, Ajdin and Muki over many seasons. The match list is grouped by season and shows who played whom. You also get the overall standings, a table per season, cup results, which clubs each player picked and a medal table.',
    'fifa-17-remake': 'The remake of the FIFA 17 league (clubs Dresden, U.N.A.M., Inter and others). The match list is grouped by season; each season has its table and a national-team cup. Also includes squads with goals, top scorers per season and the player of each season.',
    'fifa-17': 'A short FIFA 17 series between Dresden and U.N.A.M. (February 2017): standings, every match with the man of the match, and the squads with their goals.',
    'pes-16-ls': 'PES 2016 leagues (seasons #1–#3): a league table per season with the club and national-team matches and cups, plus season-wide rankings and medals per player.',
    'pes-16-ts': 'PES 2016 team matches between SB (Džano, Amer, Nikola) and GS (Benjo, Ajdin, Mirza), showing the club each side picked, the score per half and the winner, plus goals and assists per player.',
    'team-haxball-2019': 'Team Haxball 2v2 season (from December 2018) between SB and GS, with player statistics: games played, goals, assists, own goals and man-of-the-match awards.',
    'team-haxball-20-21': 'Team Haxball season 2020–21 between SB and GS, with the same player statistics: games played, goals, assists, own goals and man-of-the-match awards.',
  };

  // Plain-language column names for soccer tables. Returns null to keep the original.
  function friendly(name, t, c) {
    const k = key(name || '');
    const inLog = t.section === 'results';
    const map = {
      'GS': 'Goals scored', 'GC': 'Goals conceded', 'GD': 'Goal difference', 'W': 'Wins', 'D': 'Draws', 'L': 'Losses',
      'POINTS': 'Points', 'POENI': 'Points', 'BODOVI': 'Points', 'POSITION': 'Position', 'POZICIJA': 'Position',
      'FH': '1st half', 'FH/G': '1st half', 'FG': '1st half', 'SH': '2nd half', 'SH/G': '2nd half', 'SG': '2nd half',
      'FS': 'Full time', 'FINAL SCORE': 'Aggregate', 'ET': 'Extra time', 'ET1': 'Extra time 1', 'ET2': 'Extra time 2', 'PEN': 'Penalties',
      'MOTM': 'Man of the match', 'WINNER': 'Winner', 'POBJEDNIK': 'Winner', 'DATE': 'Date', 'DATUM': 'Date',
      'TIM #1': 'Home', 'TIM #2': 'Away', 'SCORE': 'Score', 'REZULTAT': 'Score', 'REZ': 'Score',
      'IGRAČ #1': 'Player 1', 'IGRAČ #2': 'Player 2', 'GO RAZLIKA': 'Goals for : against', 'RAZLIKA': 'Goals for : against',
      'ZLATO': 'Gold', 'SREBRO': 'Silver', 'BRONZA': 'Bronze', 'UKUPNO': 'Total', 'GOALS': 'Goals', 'GOL': 'Goals', 'G': 'Goals',
      'ASSISTS': 'Assists', 'A': 'Assists', 'OG': 'Own goals', 'SELFGOALS': 'Own goals', 'GP': 'Games played',
      'IGRAČ': 'Player', 'NAME': 'Name', 'PLAYER': 'Player', 'IME': 'Name', 'TIM': 'Team', 'TEAM': 'Team',
      'KLUB #1': 'Club 1', 'KLUB #2': 'Club 2', 'REPRETENTACIJA': 'National team', 'REPREZEN.': 'National team', 'REP': 'National team',
      'ŽK/CK': 'Cards (yellow/red)', 'ELO': 'ELO rating', 'LIGA': 'League', 'KUP': 'Cup', 'SEZONA': 'Season',
      'POTS': 'Player of the season', 'UTAKMICA SA NAJVIŠE GOLOVA': 'Highest-scoring match', 'GAME': 'Match',
      'HOME': 'Home', 'AWAY': 'Away', 'STADIUM': 'Stadium', 'KLUB': 'Club', 'LEFT': 'Matches quit',
    };
    if (k === 'GT') return inLog ? 'Format' : 'Goals conceded';
    if ((k === 'P' || k === 'PEN') && inLog) return 'Penalties';
    if (k === 'P') return 'Points';
    if (k === 'POS') return c && c.type === 'text' ? 'Role' : 'Position';
    if (k === 'X' || k === '') return c && c.j === 0 ? (t.section === 'tournament' ? 'Player' : 'Player / team') : null;
    if (/^\d{4}$/.test(k)) return `Player (${k})`;
    if (/^(SOCCER|BASKETBALL|HANDBALL|TENNIS|VOLLEYBALL)$/.test(k)) return 'Team';
    if (/^(\d+\s*#\s*(LIGA|SEZ)|#\s*\d+\s*SEZ|\d+#\s*SEZ)$/.test(k)) return 'Player';
    if (/^[\d.]+\*\s*KLUB$/.test(k)) return `${name.replace(/\s*KLUB/i, '')} club`;
    if (/^\d#\s*KLUB$/.test(k)) return `Club ${k[0]}`;
    if (k === 'POZICIJA' && t.section === 'tournament') return 'Player (by finishing place)';
    return map[k] || null;
  }

  const scoreNum = (v) => isNum(v) ? v : (typeof v === 'string' && /^\d+/.test(v.trim())) ? parseInt(v, 10) : null;

  function detectMatch(t) {
    const C = t.cols, H = t.columns.map(key);
    if (H.includes('HOME')) return null;
    if (H[0] === 'GAME') {
      const pairs = [];
      for (let j = 1; j < H.length - 1; j++) if (H[j] === 'GS' && H[j + 1] === 'GC') pairs.push({ name: norm((t.group || [])[j] || `Player ${pairs.length + 1}`), gs: j, gc: j + 1 });
      if (!pairs.length) return null;
      return { kind: 'game', gameJ: 0, pairs, hide: [0, ...pairs.flatMap((p) => [p.gs, p.gc])] };
    }
    const skip = (c) => /^(WINNER|POBJEDNIK|MOTM|GT|GAME|FORMAT)$/.test(key(c.name));
    const scoreCols = C.filter((c) => !skip(c) && c.type !== 'date' && t.body.filter((r) => scoreNum(r[c.j]) != null).length >= t.body.length * 0.6);
    if (scoreCols.length < 2) return null;
    const [a, b] = scoreCols;
    if (b.j - a.j > 2) return null;
    const side = (c) => {
      const prev = C[c.j - 1];
      if (prev && prev.type === 'text' && !skip(prev) && prev !== a && prev.j !== (t.dateCol && t.dateCol.j)) return { j: c.j, nameJ: prev.j, label: norm(prev.name) };
      return { j: c.j, nameJ: null, label: norm(c.name) };
    };
    const A = side(a), B = side(b);
    return { kind: 'pair', A, B, hide: [A.j, B.j, A.nameJ, B.nameJ].filter((x) => x != null) };
  }

  function matchOf(t, r) {
    const m = t.match; if (!m) return null;
    if (m.kind === 'game') {
      const [home, away] = String(r[m.gameJ] || '').split(/\s+v\s+/);
      const played = m.pairs.filter((p) => scoreNum(r[p.gs]) != null);
      if (!played.length) return { home: home || '', away: away || '', played: false };
      const same = (a, b) => { a = key(a || ''); b = key(b || ''); return !!a && !!b && (a === b || a.startsWith(b.slice(0, 5)) || b.startsWith(a.slice(0, 5))); };
      const p1 = played.find((p) => same(p.name, home)) || played[0];
      const p2 = played.find((p) => p !== p1 && same(p.name, away)) || played.find((p) => p !== p1);
      const subOf = (p, n) => p && !same(p.name, n) ? p.name : null;
      return { home, away, hs: r[p1.gs], as: r[p1.gc], homeSub: subOf(p1, home), awaySub: subOf(p2, away), played: true };
    }
    const hs = r[m.A.j], as = r[m.B.j];
    const home = m.A.nameJ != null ? r[m.A.nameJ] : m.A.label;
    const away = m.B.nameJ != null ? r[m.B.nameJ] : m.B.label;
    return { home: home == null ? '' : String(home), away: away == null ? '' : String(away), hs, as,
      homeSub: m.A.nameJ != null ? m.A.label : null, awaySub: m.B.nameJ != null ? m.B.label : null, played: scoreNum(hs) != null && scoreNum(as) != null };
  }

  function matchHTML(t, r) {
    const m = matchOf(t, r);
    if (!m) return '';
    const sub = (s) => s ? `<small>${esc(s)}</small>` : '';
    if (!m.played) return `<span class="mt unplayed"><span class="tm home">${esc(m.home)}</span><span class="vs">vs</span><span class="tm away">${esc(m.away)}</span><span class="muted np">not played</span></span>`;
    const h = scoreNum(m.hs), a = scoreNum(m.as);
    let hw = h > a, aw = a > h;
    if (h === a && t.winnerCol) { // decided after extra time / penalties
      const w = key(plain(r[t.winnerCol.j] || ''));
      if (w && key(m.home) && w.includes(key(m.home))) hw = true; else if (w && key(m.away) && w.includes(key(m.away))) aw = true;
    }
    const note = (v) => typeof v === 'string' && /\D/.test(v) ? ` title="Recorded as “${esc(v)}” in the sheet"` : '';
    return `<span class="mt"><span class="tm home${hw ? ' won' : ''}">${esc(m.home)}${sub(m.homeSub)}</span>` +
      `<span class="board"><span class="sc${hw ? ' w' : ''}"${note(m.hs)}>${esc(String(m.hs).trim())}</span><span class="dash">–</span><span class="sc${aw ? ' w' : ''}"${note(m.as)}>${esc(String(m.as).trim())}</span></span>` +
      `<span class="tm away${aw ? ' won' : ''}">${esc(m.away)}${sub(m.awaySub)}</span></span>`;
  }

  function soccerize(t) {
    const s = t.sheet;
    // friendly labels on every column
    t.cols.forEach((c) => { const f = friendly(c.name, t, c); c.label = f || c.name; c.abbr = f && key(f) !== key(c.name) ? c.name : null; });
    t.match = (t.section === 'results') ? detectMatch(t) : null;
    const hidden = new Set(t.match ? t.match.hide : []);
    const notes = [];
    if (t.section === 'results') {
      // extra time / penalties that were never needed
      const never = t.cols.filter((c) => c.type === 'score' && /^(ET|ET1|ET2|PEN|P)$/.test(key(c.name)) &&
        t.body.every((r) => r[c.j] == null || (isScore(r[c.j]) && r[c.j].s[0] === 0 && r[c.j].s[1] === 0)));
      never.forEach((c) => hidden.add(c.j));
      if (never.length) notes.push(`${never.map((c) => c.label).join(', ')} ${never.length === 1 ? 'is' : 'are'} hidden — never needed in these matches.`);
      // full-time score that only repeats the main score
      if (t.match && t.match.kind === 'pair') {
        const fs = t.cols.find((c) => /^(FS)$/.test(key(c.name)));
        if (fs) {
          const same = t.body.filter((r) => isScore(r[fs.j]) && r[fs.j].s[0] === scoreNum(r[t.match.A.j]) && r[fs.j].s[1] === scoreNum(r[t.match.B.j])).length;
          if (same >= t.body.filter((r) => isScore(r[fs.j])).length * 0.9) hidden.add(fs.j);
        }
      }
    }
    t.hiddenNote = notes.join(' ');
    let disp = t.cols.filter((c) => !hidden.has(c.j) && c.count > 0);
    if (t.match) {
      const mc = { name: 'Match', label: 'Match', abbr: null, j: -1, type: 'match', virtual: true,
        render: (r) => matchHTML(t, r), text: (r) => { const m = matchOf(t, r); return m ? `${m.home} ${m.hs ?? ''} ${m.as ?? ''} ${m.away} ${m.homeSub || ''} ${m.awaySub || ''}` : ''; },
        sortVal: (r) => { const m = matchOf(t, r); return m && m.played ? scoreNum(m.hs) - scoreNum(m.as) : null; } };
      const at = disp.findIndex((c) => t.dateCol ? c.j > t.dateCol.j : true);
      disp.splice(at < 0 ? disp.length : at, 0, mc);
    }
    if (hidden.size || disp.length !== t.cols.length) t.hideGroup = true;
    t.disp = disp;
    t.name = soccerName(t);
    void s;
  }

  function soccerName(t) {
    const H = t.columns.map(key), first = H[0], title = key(t.title || '');
    const body = t.body;
    switch (t.section) {
      case 'standings':
        if (/^\d{4}$/.test(first)) return `Standings ${first}`;
        if (/^(SOCCER|BASKETBALL|HANDBALL|TENNIS|VOLLEYBALL)$/.test(first)) return `${first[0]}${first.slice(1).toLowerCase()} standings`;
        if (H.includes('ELO')) return 'ELO ranking';
        if (body.length === 2) return `Standings: ${norm(plain(body[0][0]))} vs ${norm(plain(body[1][0]))}`;
        return 'Overall standings';
      case 'results':
        if (t.match && t.match.kind === 'pair' && t.match.A.nameJ == null) return `Matches: ${t.match.A.label} vs ${t.match.B.label}`;
        return 'All matches';
      case 'season':
        return { table: 'League table', fixtures: 'Fixtures', cup: 'Cup', picks: 'Teams picked' }[t.role] || t.name;
      case 'league': return 'Season table';
      case 'cup': return 'Cup matches';
      case 'tournament': return t.part || t.name;
      case 'medals':
        if (first === 'LIGA') return 'League medals';
        if (first === 'KUP') return 'Cup medals';
        if (H.includes('LE/CU')) return 'Season ranking (league & cup)';
        if (H.includes('UKUPNO')) return 'Overall ranking';
        if (H[1] === 'POZICIJA') return 'Overall final ranking';
        if (H[1] === 'RAZLIKA') return 'Goals for : against (all tournaments)';
        if ((t.group || []).map(key).includes('ZLATO')) return 'Medal table (league & cup)';
        return 'Medal table';
      case 'players':
        if (title.startsWith('MAN OF THE')) return title.includes('DAY') ? 'Man of the day' : 'Man of the match';
        if (H.includes('POTS')) return 'Season awards';
        if (H.includes('POS') && body[0]) return `Squad: ${norm(plain(body[0][0]))}`;
        if (/^(SOCCER|BASKETBALL|HANDBALL)$/.test(first)) return `${first[0]}${first.slice(1).toLowerCase()} — goals & assists`;
        if (H.includes('ASSISTS') || H.includes('A')) return 'Goals & assists per player';
        return 'Player stats';
      default: return t.name;
    }
  }

  const SHEET_FIX = {
    'rl2v2'(s) { s.name = 'Rocket League 2v2'; }, // display name; the Excel tab is still "RL2V2"
    'fifa-17-old'(s) {
      // the sheet spells the club both "Chapeconese" and "Chapecoense": use the real name everywhere
      // typos in the sheet: one spelling per name, so filters and counts line up
      const fix = (v) => typeof v === 'string' ? v.replace(/Chapeconese/g, 'Chapecoense').replace(/CHAPECONESE/g, 'CHAPECOENSE')
        .replace(/Argenitne|Argentine/g, 'Argentina').replace(/^Lewandovski$/, 'Lewandowski').replace(/^Ibrahimovic$/, 'Ibrahimović') : v;
      s.tables.forEach((t) => {
        t.columns = t.columns.map(fix); if (t.group) t.group = t.group.map(fix);
        t.rows = t.rows.map((r) => Array.isArray(r) ? r.map(fix) : r);
      });
      // positions of the four late signings, already shown in the squad list
      s.notes = s.notes.filter((n) => !/^[A-Z]{2,3}( · [A-Z]{2,3})+$/.test(n));
      // the season tables and cups beside the match list belong to seasons 1, 2, 3 …
      s.tables.filter((t) => t.section === 'league').forEach((t, k) => { t.section = 'season'; t.season = k + 1; t.role = 'table'; });
      s.tables.filter((t) => t.section === 'cup').forEach((t, k) => {
        t.section = 'season'; t.season = k + 1; t.role = 'cup'; t.bracket = true;
        if (!t.rows.some((r) => Array.isArray(r) && r.slice(1).some((v) => typeof v === 'number'))) t.empty = true;
      });
      const og = s.tables.find((t) => key(t.columns[0]) === 'OG'); if (og) { og.title = 'Own goals per team'; og.rows = og.rows.map((r) => Array.isArray(r) ? ['Own goals', ...r.slice(1)] : r); og.columns = ['', ...og.columns.slice(1)]; }
      s.tables.filter((t) => t.section === 'players').forEach((t) => { t.squad = true; });
      s.seasonView = true;
    },
  };

  DATA.sheets.forEach((s) => {
    if (SHEET_FIX[s.id]) SHEET_FIX[s.id](s);
    s.notes = s.notes.filter((n) => /\p{L}{2,}/u.test(n));
    s.tables.forEach((t, i) => { t.idx = i; t.sheet = s; analyse(t); if (isSoccer(s)) soccerize(t); });
    // number duplicate names so cards stay distinguishable
    const seen = {};
    s.tables.forEach((t) => { seen[t.name] = (seen[t.name] || 0) + 1; });
    const n = {};
    s.tables.forEach((t) => {
      if (seen[t.name] > 1 && !(isSoccer(s) && /^(season|tournament)$/.test(t.section))) { n[t.name] = (n[t.name] || 0) + 1; t.name = `${t.name} #${n[t.name]}`; }
    });
    s.records = s.tables.reduce((a, t) => a + t.body.length, 0);
    const dates = [];
    s.tables.forEach((t) => { if (t.dateCol) t.body.forEach((r) => { const v = r[t.dateCol.j]; if (isDate(v)) dates.push(v.d); }); });
    dates.sort();
    s.dates = dates;
    s.logged = dates.length;
    s.first = dates[0] || null; s.last = dates[dates.length - 1] || null;
    s.byYear = {};
    dates.forEach((d) => { const y = d.slice(0, 4); s.byYear[y] = (s.byYear[y] || 0) + 1; });
  });
  const ALL_YEARS = (() => {
    const ys = new Set(); DATA.sheets.forEach((s) => Object.keys(s.byYear).forEach((y) => ys.add(+y)));
    const arr = [...ys].sort(); const out = [];
    for (let y = arr[0]; y <= arr[arr.length - 1]; y++) out.push(String(y));
    return out;
  })();
  const sheetById = (id) => DATA.sheets.find((s) => s.id === id);

  /* ---------------- tooltip ---------------- */
  const tip = $('#tooltip');
  function showTip(html, x, y) {
    tip.innerHTML = html; tip.classList.add('show');
    const r = tip.getBoundingClientRect();
    let left = x + 14, top = y + 14;
    if (left + r.width > innerWidth - 8) left = x - r.width - 14;
    if (top + r.height > innerHeight - 8) top = y - r.height - 14;
    tip.style.left = Math.max(8, left) + 'px'; tip.style.top = Math.max(8, top) + 'px';
  }
  const hideTip = () => tip.classList.remove('show');
  const ttRow = (color, label, val) => `<div class="tt-row"><span class="sw" style="background:${color}"></span>${esc(label)}<b>${esc(val)}</b></div>`;

  /* ---------------- svg helpers ---------------- */
  function svgEl(tag, attrs = {}, parent) {
    const el = document.createElementNS(NS, tag);
    for (const k in attrs) el.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(el);
    return el;
  }
  function niceMax(v) {
    if (v <= 0) return 1;
    const p = Math.pow(10, Math.floor(Math.log10(v))); const f = v / p;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
  }
  function ticks(min, max, count = 4) {
    const step = niceMax((max - min) / count) || 1; const out = [];
    for (let v = Math.ceil(min / step) * step; v <= max + 1e-9; v += step) out.push(+v.toFixed(6));
    return out;
  }
  // rounded-end rect anchored to baseline (4px radius on the data end only)
  function barPath(x, y, w, h, r, dir) {
    r = Math.min(r, Math.abs(dir === 'h' ? w : h) / 2, Math.abs(dir === 'h' ? h : w) / 2);
    if (dir === 'h') { // grows to the right (w>0) or left (w<0)
      if (w >= 0) return `M${x},${y}h${w - r}a${r},${r} 0 0 1 ${r},${r}v${h - 2 * r}a${r},${r} 0 0 1 ${-r},${r}h${-(w - r)}z`;
      const a = -w; return `M${x},${y}h${-(a - r)}a${r},${r} 0 0 0 ${-r},${r}v${h - 2 * r}a${r},${r} 0 0 0 ${r},${r}h${a - r}z`;
    }
    return `M${x},${y + h}v${-(h - r)}a${r},${r} 0 0 1 ${r},${-r}h${w - 2 * r}a${r},${r} 0 0 1 ${r},${r}v${h - r}z`;
  }

  // Draw at the container's real width, and redraw whenever that width changes
  // (window resize, rotating a phone, or a collapsed section being opened).
  let redraws = []; // legacy: still reset by page renderers, no longer used
  function responsive(container, draw) {
    let lastW = container.clientWidth;
    const run = () => { container.innerHTML = ''; draw(lastW || 600); };
    run();
    if (typeof ResizeObserver === 'undefined') return;
    let t;
    new ResizeObserver(() => {
      const w = container.clientWidth;
      if (!w || Math.abs(w - lastW) < 2) return;
      clearTimeout(t);
      t = setTimeout(() => { lastW = container.clientWidth; run(); }, lastW ? 120 : 0);
    }).observe(container);
  }

  /* Horizontal bar chart: items [{label, value, sub?}] */
  function hBar(container, items, opts = {}) {
    const el = document.createElement('div'); el.className = 'chart'; container.appendChild(el);
    responsive(el, (W) => {
      const rowH = 30, labelW = Math.min(170, Math.max(90, W * 0.28)), valueW = 56, top = 4;
      const H = items.length * rowH + top + 22;
      const min = Math.min(0, ...items.map((d) => d.value)), max = Math.max(0, ...items.map((d) => d.value));
      const lo = min < 0 ? -niceMax(-min) : 0, hi = max > 0 ? niceMax(max) : 0;
      const x0 = labelW + 8, x1 = W - valueW;
      const sx = (v) => x0 + ((v - lo) / (hi - lo || 1)) * (x1 - x0);
      const svg = svgEl('svg', { viewBox: `0 0 ${W} ${H}`, width: W, height: H, role: 'img', 'aria-label': opts.title || 'Bar chart' }, el);
      ticks(lo, hi, W < 500 ? 3 : 5).forEach((t) => {
        svgEl('line', { x1: sx(t), x2: sx(t), y1: top, y2: H - 20, class: t === 0 ? 'baseline' : 'gridline' }, svg);
        const tx = svgEl('text', { x: sx(t), y: H - 6, 'text-anchor': 'middle' }, svg); tx.textContent = fmtNum(t);
      });
      items.forEach((d, i) => {
        const y = top + i * rowH, bh = 18, by = y + (rowH - bh) / 2;
        const g = svgEl('g', {}, svg);
        const lab = svgEl('text', { x: labelW, y: y + rowH / 2 + 4, 'text-anchor': 'end', class: 'lbl-strong' }, g);
        lab.textContent = d.label.length > 22 ? d.label.slice(0, 21) + '…' : d.label;
        const zx = sx(0), w = sx(d.value) - zx;
        if (Math.abs(w) > 0.5) svgEl('path', { d: barPath(zx, by, w, bh, 4, 'h'), fill: d.value < 0 ? 'var(--series-8)' : (d.color || opts.color || 'var(--series-1)'), class: 'bar' }, g);
        const vt = svgEl('text', { x: W - 4, y: y + rowH / 2 + 4, 'text-anchor': 'end', class: 'lbl-strong' }, g);
        vt.textContent = fmtNum(d.value);
        const hit = svgEl('rect', { x: 0, y, width: W, height: rowH, class: 'hit' }, g);
        hit.addEventListener('mousemove', (e) => {
          el.classList.add('dim'); g.querySelector('.bar')?.classList.add('hover');
          showTip(`<div class="tt-title">${esc(d.label)}</div>${ttRow(d.value < 0 ? 'var(--series-8)' : (d.color || opts.color || 'var(--series-1)'), opts.metric || 'Value', fmtNum(d.value))}${d.sub ? `<div class="muted" style="margin-top:4px">${esc(d.sub)}</div>` : ''}`, e.clientX, e.clientY);
        });
        hit.addEventListener('mouseleave', () => { el.classList.remove('dim'); g.querySelector('.bar')?.classList.remove('hover'); hideTip(); });
      });
    });
  }

  /* Donut chart with side list */
  function donut(container, items, opts = {}) {
    const total = items.reduce((a, d) => a + d.value, 0);
    const wrap = document.createElement('div'); wrap.className = 'donut-wrap'; container.appendChild(wrap);
    const el = document.createElement('div'); el.className = 'chart'; wrap.appendChild(el);
    const S = 180, R = 86, r = 58, cx = S / 2, cy = S / 2;
    const svg = svgEl('svg', { viewBox: `0 0 ${S} ${S}`, width: S, height: S, role: 'img', 'aria-label': opts.title || 'Share chart' }, el);
    let a0 = -Math.PI / 2;
    items.forEach((d) => {
      const frac = d.value / total, a1 = a0 + frac * Math.PI * 2;
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const p = (rad, ang) => `${cx + rad * Math.cos(ang)},${cy + rad * Math.sin(ang)}`;
      const path = frac >= 0.9999
        ? `M${cx},${cy - R}A${R},${R} 0 1 1 ${cx - 0.01},${cy - R}L${cx - 0.01},${cy - r}A${r},${r} 0 1 0 ${cx},${cy - r}z`
        : `M${p(R, a0)}A${R},${R} 0 ${large} 1 ${p(R, a1)}L${p(r, a1)}A${r},${r} 0 ${large} 0 ${p(r, a0)}z`;
      const seg = svgEl('path', { d: path, fill: d.color, stroke: 'var(--surface-1)', 'stroke-width': 2, class: 'bar' }, svg);
      seg.addEventListener('mousemove', (e) => { el.classList.add('dim'); seg.classList.add('hover'); showTip(`<div class="tt-title">${esc(d.label)}</div>${ttRow(d.color, opts.metric || 'Count', `${fmtNum(d.value)} (${Math.round(frac * 100)}%)`)}`, e.clientX, e.clientY); });
      seg.addEventListener('mouseleave', () => { el.classList.remove('dim'); seg.classList.remove('hover'); hideTip(); });
      a0 = a1;
    });
    const t1 = svgEl('text', { x: cx, y: cy - 2, 'text-anchor': 'middle', class: 'lbl-strong', style: 'font-size:24px' }, svg); t1.textContent = fmtNum(total);
    const t2 = svgEl('text', { x: cx, y: cy + 16, 'text-anchor': 'middle' }, svg); t2.textContent = opts.centerLabel || 'total';
    const list = document.createElement('div'); list.className = 'donut-list'; wrap.appendChild(list);
    list.innerHTML = items.map((d) => `<div class="row"><span class="sw" style="background:${d.color}"></span>${esc(d.label)}<b>${fmtNum(d.value)}</b><span class="pct">${(d.value / total * 100).toFixed(0)}%</span></div>`).join('');
  }

  /* Column chart over categories, optionally stacked: series [{name,color,values[]}] */
  function columns(container, labels, series, opts = {}) {
    const el = document.createElement('div'); el.className = 'chart'; container.appendChild(el);
    const hidden = new Set();
    let legend;
    if (series.length > 1) {
      legend = document.createElement('div'); legend.className = 'legend';
      legend.innerHTML = series.map((s, i) => `<button data-i="${i}"><span class="sw" style="background:${s.color}"></span>${esc(s.name)}</button>`).join('');
      legend.addEventListener('click', (e) => {
        const b = e.target.closest('button'); if (!b) return;
        const i = +b.dataset.i; hidden.has(i) ? hidden.delete(i) : hidden.add(i);
        if (hidden.size === series.length) hidden.delete(i);
        b.classList.toggle('off', hidden.has(i)); draw();
      });
    }
    const H = opts.height || 240;
    let draw;
    responsive(el, (W) => {
      draw = () => {
        el.innerHTML = '';
        const padL = 40, padB = 26, padT = 10, padR = 8;
        const vis = series.map((s, i) => hidden.has(i) ? null : s);
        const totals = labels.map((_, k) => vis.reduce((a, s) => a + (s ? s.values[k] || 0 : 0), 0));
        const hi = niceMax(Math.max(1, ...totals));
        const svg = svgEl('svg', { viewBox: `0 0 ${W} ${H}`, width: W, height: H, role: 'img', 'aria-label': opts.title || 'Column chart' }, el);
        const sy = (v) => H - padB - (v / hi) * (H - padB - padT);
        ticks(0, hi, 4).forEach((t) => {
          svgEl('line', { x1: padL, x2: W - padR, y1: sy(t), y2: sy(t), class: t === 0 ? 'baseline' : 'gridline' }, svg);
          const tx = svgEl('text', { x: padL - 8, y: sy(t) + 4, 'text-anchor': 'end' }, svg); tx.textContent = fmtNum(t);
        });
        const bw = (W - padL - padR) / labels.length, barW = Math.max(4, Math.min(44, bw * 0.62));
        const every = Math.ceil(labels.length / Math.max(1, Math.floor((W - padL) / 54)));
        labels.forEach((lab, k) => {
          const x = padL + bw * k + (bw - barW) / 2;
          let acc = 0;
          const g = svgEl('g', {}, svg);
          const stack = vis.map((s, i) => s && s.values[k] ? { s, v: s.values[k] } : null).filter(Boolean);
          stack.forEach((it, si) => {
            const y1 = sy(acc), y2 = sy(acc + it.v), last = si === stack.length - 1;
            const h = y1 - y2 - (last ? 0 : 2);
            if (h > 0.3) svgEl('path', { d: last ? barPath(x, y2, barW, h, 4, 'v') : `M${x},${y2 + 2}h${barW}v${h}h${-barW}z`, fill: it.s.color, class: 'bar' }, g);
            acc += it.v;
          });
          if (k % every === 0) { const tx = svgEl('text', { x: x + barW / 2, y: H - 8, 'text-anchor': 'middle' }, svg); tx.textContent = lab; }
          const hit = svgEl('rect', { x: padL + bw * k, y: padT, width: bw, height: H - padB - padT, class: 'hit' }, g);
          hit.addEventListener('mousemove', (e) => {
            el.classList.add('dim'); $$('.bar', g).forEach((b) => b.classList.add('hover'));
            const rows = stack.slice().reverse().map((it) => ttRow(it.s.color, it.s.name, fmtNum(it.v))).join('');
            showTip(`<div class="tt-title">${esc(opts.tipLabel ? opts.tipLabel(lab) : lab)}</div>${rows || '<span class="muted">No records</span>'}${stack.length > 1 ? `<div class="tt-row" style="margin-top:4px;border-top:1px solid var(--border);padding-top:4px">Total<b>${fmtNum(totals[k])}</b></div>` : ''}`, e.clientX, e.clientY);
          });
          hit.addEventListener('mouseleave', () => { el.classList.remove('dim'); $$('.bar', g).forEach((b) => b.classList.remove('hover')); hideTip(); });
        });
      };
      draw();
    });
    if (legend) container.appendChild(legend);
  }

  /* Multi-series line chart with crosshair; xs = labels array, series [{name,color,values[]}] */
  function lines(container, xs, series, opts = {}) {
    const el = document.createElement('div'); el.className = 'chart'; container.appendChild(el);
    const H = opts.height || 240;
    responsive(el, (W) => {
      const padL = 40, padB = 26, padT = 10, padR = 16;
      const hi = niceMax(Math.max(1, ...series.flatMap((s) => s.values)));
      const svg = svgEl('svg', { viewBox: `0 0 ${W} ${H}`, width: W, height: H, role: 'img', 'aria-label': opts.title || 'Line chart' }, el);
      const sx = (i) => padL + (xs.length > 1 ? i / (xs.length - 1) : 0.5) * (W - padL - padR);
      const sy = (v) => H - padB - (v / hi) * (H - padB - padT);
      ticks(0, hi, 4).forEach((t) => {
        svgEl('line', { x1: padL, x2: W - padR, y1: sy(t), y2: sy(t), class: t === 0 ? 'baseline' : 'gridline' }, svg);
        const tx = svgEl('text', { x: padL - 8, y: sy(t) + 4, 'text-anchor': 'end' }, svg); tx.textContent = fmtNum(t);
      });
      const n = Math.min(xs.length, Math.max(2, Math.floor((W - padL) / 90)));
      for (let k = 0; k < n; k++) {
        const i = Math.round(k * (xs.length - 1) / (n - 1 || 1));
        const tx = svgEl('text', { x: sx(i), y: H - 8, 'text-anchor': k === 0 ? 'start' : k === n - 1 ? 'end' : 'middle' }, svg); tx.textContent = opts.xLabel ? opts.xLabel(xs[i], i) : xs[i];
      }
      series.forEach((s) => {
        const d = s.values.map((v, i) => `${i ? 'L' : 'M'}${sx(i).toFixed(1)},${sy(v).toFixed(1)}`).join('');
        svgEl('path', { d, fill: 'none', stroke: s.color, 'stroke-width': 2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }, svg);
        const li = s.values.length - 1;
        svgEl('circle', { cx: sx(li), cy: sy(s.values[li]), r: 4, fill: s.color, stroke: 'var(--surface-1)', 'stroke-width': 2 }, svg);
      });
      const cross = svgEl('line', { y1: padT, y2: H - padB, stroke: 'var(--border-strong)', 'stroke-dasharray': '3 3', opacity: 0 }, svg);
      const dots = series.map((s) => svgEl('circle', { r: 4, fill: s.color, stroke: 'var(--surface-1)', 'stroke-width': 2, opacity: 0 }, svg));
      const hit = svgEl('rect', { x: padL, y: padT, width: W - padL - padR, height: H - padB - padT, class: 'hit' }, svg);
      hit.addEventListener('mousemove', (e) => {
        const box = svg.getBoundingClientRect(); const px = (e.clientX - box.left) * (W / box.width);
        const i = Math.max(0, Math.min(xs.length - 1, Math.round(((px - padL) / (W - padL - padR)) * (xs.length - 1))));
        cross.setAttribute('x1', sx(i)); cross.setAttribute('x2', sx(i)); cross.setAttribute('opacity', 1);
        dots.forEach((dt, k) => { dt.setAttribute('cx', sx(i)); dt.setAttribute('cy', sy(series[k].values[i])); dt.setAttribute('opacity', 1); });
        const rows = series.map((s) => ({ s, v: s.values[i] })).sort((a, b) => b.v - a.v).map(({ s, v }) => ttRow(s.color, s.name, fmtNum(v))).join('');
        showTip(`<div class="tt-title">${esc(opts.tipLabel ? opts.tipLabel(xs[i], i) : xs[i])}</div>${rows}`, e.clientX, e.clientY);
      });
      hit.addEventListener('mouseleave', () => { cross.setAttribute('opacity', 0); dots.forEach((d) => d.setAttribute('opacity', 0)); hideTip(); });
    });
    if (series.length > 1) {
      const lg = document.createElement('div'); lg.className = 'legend';
      lg.innerHTML = series.map((s) => `<span style="display:inline-flex;gap:6px;align-items:center"><span class="sw" style="background:${s.color}"></span>${esc(s.name)}</span>`).join('');
      container.appendChild(lg);
    }
  }

  function sparkline(values, color) {
    const W = 240, H = 34, max = Math.max(1, ...values), bw = W / values.length;
    const bars = values.map((v, i) => {
      const h = v ? Math.max(2, (v / max) * (H - 2)) : 0;
      return h ? `<path d="${barPath(i * bw + 1.5, H - h, bw - 3, h, 2, 'v')}" fill="${color}"/>` : `<rect x="${i * bw + 1.5}" y="${H - 1}" width="${bw - 3}" height="1" fill="var(--border)"/>`;
    }).join('');
    return `<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none" width="100%" height="${H}" aria-hidden="true">${bars}</svg>`;
  }

  /* ---------------- winner analysis ---------------- */
  function winnerStats(t) {
    const counts = new Map(); const seq = [];
    t.body.forEach((r) => {
      let w = r[t.winnerCol.j]; if (w == null) return;
      w = norm(plain(w)); if (!w || w === '-' || w === '—' || /^[^:]+:\s*\d+$/.test(w)) return; // skip per-day summary rows like "BRU:7"
      if (/^x$/i.test(w) || /^(draw|neriješeno)$/i.test(w)) w = 'Draw';
      const alias = (WINNER_ALIAS[t.sheet && t.sheet.id] || {})[key(w)]; if (alias) w = alias;
      const k = key(w);
      if (!counts.has(k)) counts.set(k, { label: w, value: 0 });
      counts.get(k).value++; seq.push(k);
    });
    const list = [...counts.values()].sort((a, b) => b.value - a.value);
    return { list, seq, counts };
  }
  function colorize(list, max = 6) {
    const top = list.slice(0, max).map((d, i) => ({ ...d, color: d.label === 'Draw' ? OTHER : SERIES(i) }));
    const rest = list.slice(max);
    if (rest.length) top.push({ label: `Other (${rest.length})`, value: rest.reduce((a, d) => a + d.value, 0), color: OTHER });
    return top;
  }

  /* ---------------- table component ---------------- */
  function cellHTML(v, col, t, winnerColors) {
    if (v == null) return '';
    if (v === '—') return '<span class="muted">—</span>';
    if (isDate(v)) return `<span class="date${v.f ? ' filled' : ''}" ${v.f ? 'title="Same day as the previous match"' : ''}>${v.f ? '〃 ' : ''}${fmtDate(v.d)}</span>`;
    if (isScore(v) && v.s[0] === 0 && v.s[1] === 0 && t.section === 'results' && /^(ET|ET1|ET2|PEN|P)$/.test(key(col.name)))
      return '<span class="muted" title="Not needed in this match">–</span>';
    if (isScore(v)) {
      const [a, b] = v.s; const ca = a > b ? 'w' : 'l', cb = b > a ? 'w' : 'l';
      return `<span class="score"><span class="${ca}">${a}</span><span class="sep">–</span><span class="${cb}">${b}</span></span>`;
    }
    if (isNum(v)) return `<span class="${v < 0 ? 'neg' : ''}">${fmtNum(v)}</span>`;
    if (t.sheet && isSoccer(t.sheet) && typeof v === 'string' && /^[^|]+\|\d{2}\|$/.test(v.trim())) {
      const [, nm, rt] = /^([^|]+)\|(\d{2})\|$/.exec(v.trim());
      return `${esc(nm)} <span class="rating" title="FIFA rating ${rt}">${rt}</span>`;
    }
    if (t.sheet && isSoccer(t.sheet) && /^x$/i.test(norm(v))) {
      if (isSoccerWinnerCol(t, col)) {
        const c = winnerColors && winnerColors.get('DRAW');
        return `<span class="tag" title="Draw (written as “x” in the sheet)"><span class="sw" style="background:${c || OTHER}"></span>Draw</span>`;
      }
      if (key(col.name) === 'MOTM') return '<span class="muted" title="No man of the match recorded (“x” in the sheet)">–</span>';
      return '<span class="muted" title="Not filled in yet (“x” in the sheet)">–</span>';
    }
    const vc = valueColor(col.name, v);
    if (vc) return `<span class="tag"><span class="sw" style="background:${vc}"></span>${esc(v)}</span>`;
    if (t.winnerCol && col.j === t.winnerCol.j && winnerColors) {
      const c = winnerColors.get(winnerKey(t, v));
      return `<span class="tag">${c ? `<span class="sw" style="background:${c}"></span>` : ''}${esc(v)}</span>`;
    }
    return esc(v);
  }
  function sortValue(v) {
    if (v == null || v === '—') return null;
    if (isDate(v)) return v.d;
    if (isScore(v)) return v.s[0] - v.s[1] + v.s[0] / 1000;
    return v;
  }
  function highlight(html, q) {
    if (!q) return html;
    const re = new RegExp(`(${q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')})`, 'gi');
    return html.replace(/(>|^)([^<]+)(?=<|$)/g, (m, a, txt) => a + txt.replace(re, '<mark>$1</mark>'));
  }

  /* shared cell / header helpers (handle friendly labels and virtual columns) */
  function headCell(c, i, state, extraCls = '') {
    const raw = c.name && c.name !== 'x' ? c.name : c.type === 'date' ? 'Date' : c.type === 'score' ? 'Score' : '';
    const label = c.label != null ? c.label : raw;
    const g = c.abbr ? (gloss(c.abbr) || null) : (raw && gloss(raw));
    const tip = c.abbr ? `${c.abbr} in the sheet${g ? ' — ' + g : ''}` : g;
    const cls = [(c.type === 'num' ? 'num' : ''), state.sort === i ? 'sorted' : '', extraCls].join(' ');
    const arrow = state.sort === i ? (state.dir > 0 ? '▲' : '▼') : '↕';
    const inner = c.abbr ? `${esc(label)}<span class="abbr">${esc(c.abbr)}</span>` : (g ? `<abbr>${esc(label)}</abbr>` : esc(label));
    return `<th class="${cls}" data-i="${i}" ${tip ? `title="${esc(tip)}"` : ''} aria-sort="${state.sort === i ? (state.dir > 0 ? 'ascending' : 'descending') : 'none'}">${inner}<span class="arr">${arrow}</span></th>`;
  }
  const bodyCell = (r, c, t, wc) => c.virtual ? c.render(r) : cellHTML(r[c.j], c, t, wc);
  const sortKeyOf = (r, c) => c.virtual ? c.sortVal(r) : sortValue(r[c.j]);
  const isSoccerWinnerCol = (t, col) => /^(results|season)$/.test(t.section || '') && ((t.winnerCol && col.j === t.winnerCol.j) || key(col.name) === 'WINNER');
  function rowMatches(r, q, t) {
    if (!q) return true;
    if (t && isSoccer(t.sheet) && 'draw'.startsWith(q) && q.length >= 2 && (t.disp || t.cols).some((c) => !c.virtual && isSoccerWinnerCol(t, c) && /^x$/i.test(norm(plain(r[c.j]))))) return true;
    if (r.some((v) => v != null && (plain(v).toLowerCase().includes(q) || (isDate(v) && fmtDate(v.d).toLowerCase().includes(q))))) return true;
    return !!(t && t.disp && t.disp.some((c) => c.virtual && c.text(r).toLowerCase().includes(q)));
  }
  function cmpRows(c, dir) {
    return (a, b) => {
      const x = sortKeyOf(a, c), y = sortKeyOf(b, c);
      if (x == null && y == null) return 0; if (x == null) return 1; if (y == null) return -1;
      return (typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * dir;
    };
  }
  function toggleSort(state, i, c) {
    if (state.sort === i) { if (state.dir === -1) { state.sort = null; state.dir = 1; } else state.dir = -1; }
    else { state.sort = i; state.dir = c.type === 'num' || c.type === 'match' ? -1 : 1; }
  }

  function tableView(container, t, opts = {}) {
    const state = { q: opts.q || '', sort: null, dir: 1, page: 0 };
    const pageSize = opts.pageSize || (t.rows.length > 120 ? 50 : 1e9);
    const winnerColors = t.winnerCol ? new Map(colorize(winnerStats(t).list).map((d) => [key(d.label), d.color])) : null;
    const showCols = t.disp || t.cols;
    const root = document.createElement('div'); container.appendChild(root);
    if (t.hiddenNote) { const n = document.createElement('div'); n.className = 'tbl-note'; n.textContent = t.hiddenNote; root.appendChild(n); }
    const wrap = document.createElement('div'); wrap.className = 'tbl-wrap';
    const foot = document.createElement('div'); foot.className = 'tbl-foot';
    root.append(wrap, foot);

    function rowsNow() {
      let rows = t.rows;
      if (state.q) {
        const q = state.q.toLowerCase();
        rows = rows.filter((r) => Array.isArray(r) && rowMatches(r, q, t));
      }
      if (state.sort != null) rows = rows.filter(Array.isArray).slice().sort(cmpRows(showCols[state.sort], state.dir));
      return rows;
    }
    function render() {
      const rows = rowsNow();
      const pages = Math.max(1, Math.ceil(rows.length / pageSize));
      state.page = Math.min(state.page, pages - 1);
      const slice = rows.slice(state.page * pageSize, (state.page + 1) * pageSize);
      let groupRow = '';
      if (t.group && t.group.some(Boolean) && !t.hideGroup) {
        // merge consecutive blank cells into the preceding label
        const cells = []; t.group.forEach((g, j) => { if (g || !cells.length) cells.push({ g, span: 1 }); else cells[cells.length - 1].span++; });
        groupRow = `<tr class="group">${cells.map((c) => `<th colspan="${c.span}">${esc(c.g)}</th>`).join('')}</tr>`;
      }
      const head = `<tr>${showCols.map((c, i) => headCell(c, i, state)).join('')}</tr>`;
      const body = slice.map((r) => {
        if (!Array.isArray(r)) return `<tr class="section"><td colspan="${showCols.length}">${highlight(esc(r.section), state.q)}</td></tr>`;
        return `<tr>${showCols.map((c) => `<td class="${c.type === 'num' ? 'num' : ''}">${highlight(bodyCell(r, c, t, winnerColors), state.q)}</td>`).join('')}</tr>`;
      }).join('');
      wrap.innerHTML = `<table class="data"><thead>${groupRow}${head}</thead><tbody>${body || `<tr><td colspan="${showCols.length}" class="empty">No rows match “${esc(state.q)}”</td></tr>`}</tbody></table>`;
      const nRows = rows.filter(Array.isArray).length;
      foot.innerHTML = `<span>${fmtNum(nRows)} ${nRows === 1 ? 'row' : 'rows'}${state.q ? ` matching “${esc(state.q)}”` : ''} · Sheet range ${esc(t.ref)}</span>` +
        (pages > 1 ? `<span class="pager"><button class="btn sm" data-p="-1" ${state.page ? '' : 'disabled'}>Previous</button><span>Page ${state.page + 1} of ${pages}</span><button class="btn sm" data-p="1" ${state.page < pages - 1 ? '' : 'disabled'}>Next</button></span>` : '');
    }
    wrap.addEventListener('click', (e) => {
      const th = e.target.closest('th[data-i]'); if (!th) return;
      const i = +th.dataset.i; toggleSort(state, i, showCols[i]);
      render();
    });
    foot.addEventListener('click', (e) => { const b = e.target.closest('[data-p]'); if (b) { state.page += +b.dataset.p; render(); wrap.scrollTop = 0; } });
    render();
    return { setQuery(q) { state.q = q; state.page = 0; render(); } };
  }

  /* ---------- grouped-by-date view for match logs ---------- */
  const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  function buildDateGroups(t) {
    const j = t.dateCol.j;
    const groups = []; let cur = null, pending = [];
    t.rows.forEach((r) => {
      if (!Array.isArray(r)) { pending.push(r.section); return; }
      const v = r[j];
      let k = null;
      if (isDate(v)) k = v.d; else if (v != null) k = String(v);
      if (k != null && (!cur || cur.key !== k)) {
        cur = { key: k, rows: [], before: pending }; pending = []; groups.push(cur);
      } else if (!cur) { cur = { key: 'Undated', rows: [], before: pending }; pending = []; groups.push(cur); }
      if (pending.length) { cur.after = (cur.after || []).concat(pending); pending = []; }
      cur.rows.push(r);
    });
    groups.forEach((g) => {
      let m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(g.key);
      if (m) {
        const dt = new Date(+m[1], +m[2] - 1, +m[3]);
        g.month = `${m[1]}-${m[2]}`; g.label = fmtDate(g.key); g.weekday = WEEKDAYS[dt.getDay()];
      } else if ((m = /(\d{1,2})\/(\d{4})/.exec(g.key))) {
        g.month = `${m[2]}-${m[1].padStart(2, '0')}`; g.label = 'Exact day unknown'; g.weekday = '';
      } else { g.month = 'none'; g.label = g.key; g.weekday = ''; }
    });
    // the same day can appear in several places of a sheet: merge, then order chronologically
    const merged = new Map();
    groups.forEach((g) => {
      const m = merged.get(g.key);
      if (!m) merged.set(g.key, g);
      else { m.rows.push(...g.rows); m.before = m.before.concat(g.before); if (g.after) m.after = (m.after || []).concat(g.after); }
    });
    const sortKey = (g) => g.month === 'none' ? '9999' : /^\d{4}-\d{2}-\d{2}$/.test(g.key) ? g.key : g.month + '-00';
    return [...merged.values()].map((g, i) => ({ g, i })).sort((a, b) => sortKey(a.g).localeCompare(sortKey(b.g)) || a.i - b.i).map((x) => x.g);
  }
  const monthLabel = (m) => m === 'none' ? 'Undated' : `${MONTHS_LONG[+m.slice(5) - 1]} ${m.slice(0, 4)}`;

  // groups split by the section rows in a table (e.g. "Season 3")
  function buildSectionGroups(t) {
    const groups = []; let cur = null;
    t.rows.forEach((r) => {
      if (!Array.isArray(r)) { cur = { key: r.section, label: r.section, month: 'all', weekday: '', rows: [], before: [] }; groups.push(cur); return; }
      if (!cur) { cur = { key: 'Before the first season', label: 'Before the first season', month: 'all', weekday: '', rows: [], before: [] }; groups.push(cur); }
      cur.rows.push(r);
    });
    return groups.filter((g) => g.rows.length);
  }
  const hasSeasonGroups = (t) => t.rows.filter((r) => !Array.isArray(r) && /^Season \d+/.test(r.section)).length >= 2;

  function groupedView(container, t, opts = {}) {
    const bySection = opts.mode === 'season';
    const soccer = isSoccer(t.sheet);
    let groups = bySection ? buildSectionGroups(t) : buildDateGroups(t);
    // seasons where no game has a score yet
    let unplayed = [];
    if (bySection && t.match) {
      unplayed = groups.filter((g) => !g.rows.some((r) => (matchOf(t, r) || {}).played));
      groups = groups.filter((g) => !unplayed.includes(g));
    }
    const unit = bySection ? ['season', 'seasons'] : ['day', 'days'];
    const item = soccer ? ['match', 'matches'] : ['entry', 'entries'];
    const plural = (n, w) => `${fmtNum(n)} ${n === 1 ? w[0] : w[1]}`;
    const sumCol = t.winnerCol || t.cols.find((c) => VALUE_COLORS[key(c.name)]) || null;
    const winnerColors = t.winnerCol ? new Map(colorize(winnerStats(t).list).map((d) => [key(d.label), d.color])) : null;
    const colorOf = (v) => {
      if (!sumCol) return null;
      if (sumCol === t.winnerCol) return winnerColors.get(winnerKey(t, v)) || OTHER;
      return valueColor(sumCol.name, v) || OTHER;
    };
    const showCols = (t.disp || t.cols).filter((c) => !t.dateCol || c.j !== t.dateCol.j);
    const smallLog = t.body.length <= 40;
    const state = { q: opts.q || '', newest: false, open: new Set(smallLog ? groups.map((_, i) => i) : []), closedMonths: new Set(), sort: null, dir: 1 };

    const root = document.createElement('div'); container.appendChild(root);
    const bar = document.createElement('div'); bar.className = 'grp-bar';
    bar.innerHTML = `
      <span class="muted">${plural(groups.length, unit)}${bySection ? '' : ` · ${plural(new Set(groups.map((g) => g.month)).size, ['month', 'months'])}`}</span>
      <span class="spacer"></span>
      <div class="seg"><button data-o="old" class="on">${bySection ? 'First season first' : 'Oldest first'}</button><button data-o="new">${bySection ? 'Latest season first' : 'Newest first'}</button></div>
      <button class="btn sm" data-a="open">Expand all</button>
      <button class="btn sm" data-a="close">Collapse all</button>`;
    if (t.hiddenNote || unplayed.length) {
      const n = document.createElement('div'); n.className = 'tbl-note';
      n.textContent = [t.hiddenNote, unplayed.length ? `${unplayed.map((g) => g.label).join(', ')}: no games played yet (hidden).` : ''].filter(Boolean).join(' ');
      root.appendChild(n);
    }
    const wrap = document.createElement('div'); wrap.className = 'tbl-wrap grp-wrap';
    const foot = document.createElement('div'); foot.className = 'tbl-foot';
    root.append(bar, wrap, foot);

    const summary = (rows) => {
      if (!sumCol) return '';
      const c = new Map();
      rows.forEach((r) => {
        let v = r[sumCol.j]; if (v == null) return; v = norm(plain(v));
        if (!v || /^[-—]$/.test(v) || /^[^:]+:\s*\d+$/.test(v)) return;
        if (/^x$/i.test(v)) v = 'Draw';
        const al = (WINNER_ALIAS[t.sheet.id] || {})[key(v)]; if (al && sumCol === t.winnerCol) v = al;
        const k = key(v); if (!c.has(k)) c.set(k, { v, n: 0 }); c.get(k).n++;
      });
      return [...c.values()].sort((a, b) => b.n - a.n).slice(0, 6).map((d) =>
        `<span class="pill" title="${esc(d.v)}: ${d.n} ${soccer ? (d.v === 'Draw' ? 'draws' : 'wins') : 'entries'}"><span class="sw" style="background:${colorOf(d.v)}"></span>${esc(d.v)}<b>${d.n}</b></span>`).join('');
    };
    const matches = (r) => rowMatches(r, state.q.toLowerCase(), t);
    const sortRows = (rows) => state.sort == null ? rows : rows.slice().sort(cmpRows(showCols[state.sort], state.dir));
    const chev = '<svg class="chev" viewBox="0 0 24 24"><path d="m9 6 6 6-6 6"/></svg>';

    function render() {
      const n = showCols.length + 1;
      const head = `<tr><th class="grp-gutter"></th>${showCols.map((c, i) => headCell(c, i, state)).join('')}</tr>`;
      let order = groups.map((g, i) => ({ g, i }));
      if (state.newest) order = order.reverse();
      const months = []; const byM = new Map();
      order.forEach((o) => {
        const hits = o.g.rows.filter(matches);
        if (state.q && !hits.length) return;
        if (!byM.has(o.g.month)) { const m = { key: o.g.month, items: [] }; byM.set(o.g.month, m); months.push(m); }
        byM.get(o.g.month).items.push({ ...o, hits });
      });
      let html = '';
      months.forEach((m) => {
        const allRows = m.items.flatMap((it) => it.hits);
        const mClosed = state.closedMonths.has(m.key) && !state.q;
        if (!bySection) html += `<tbody class="grp-month"><tr class="month-head" data-m="${esc(m.key)}"><td colspan="${n}"><button aria-expanded="${!mClosed}">${chev}<span class="m-title">${esc(monthLabel(m.key))}</span><span class="muted">${plural(m.items.length, unit)} · ${plural(allRows.length, item)}</span><span class="pills">${summary(allRows)}</span></button></td></tr></tbody>`;
        if (mClosed) return;
        m.items.forEach(({ g, i, hits }) => {
          const open = state.q ? true : state.open.has(i);
          const before = (g.before || []).map((x) => `<tr class="section"><td colspan="${n}">${highlight(esc(x), state.q)}</td></tr>`).join('');
          const played = t.match ? hits.filter((r) => (matchOf(t, r) || {}).played).length : hits.length;
          const cnt = t.match && played !== hits.length ? `${plural(played, item)} <span class="muted">(+${hits.length - played} not played)</span>` : plural(hits.length, item);
          html += `<tbody class="grp-day${open ? ' open' : ''}${bySection ? ' season' : ''}">${before}<tr class="day-head" data-g="${i}"><td colspan="${n}"><button aria-expanded="${open}">${chev}<span class="d-date">${esc(g.label)}</span>${g.weekday ? `<span class="muted">${g.weekday}</span>` : ''}<span class="count">${cnt}</span><span class="pills">${summary(hits)}</span></button></td></tr>`;
          if (open) {
            sortRows(hits).forEach((r) => {
              html += `<tr class="grp-row"><td class="grp-gutter"></td>${showCols.map((c) => `<td class="${c.type === 'num' ? 'num' : ''}">${highlight(bodyCell(r, c, t, winnerColors), state.q)}</td>`).join('')}</tr>`;
            });
          }
          html += (g.after || []).map((x) => `<tr class="section"><td colspan="${n}">${highlight(esc(x), state.q)}</td></tr>`).join('');
          html += '</tbody>';
        });
      });
      wrap.innerHTML = `<table class="data grouped"><thead>${head}</thead>${html || `<tbody><tr><td colspan="${n}" class="empty">Nothing matches “${esc(state.q)}”</td></tr></tbody>`}</table>`;
      const total = months.reduce((a, m) => a + m.items.reduce((b, it) => b + it.hits.length, 0), 0);
      foot.innerHTML = `<span>${plural(total, item)}${state.q ? ` matching “${esc(state.q)}”` : ''} in ${plural(months.reduce((a, m) => a + m.items.length, 0), unit)} · click a ${unit[0]} to open it</span><span>Sheet range ${esc(t.ref)}</span>`;
    }
    wrap.addEventListener('click', (e) => {
      const th = e.target.closest('th[data-i]');
      if (th) { const i = +th.dataset.i; toggleSort(state, i, showCols[i]); return render(); }
      const d = e.target.closest('.day-head');
      if (d) { const i = +d.dataset.g; state.open.has(i) ? state.open.delete(i) : state.open.add(i); return render(); }
      const m = e.target.closest('.month-head');
      if (m) { const k = m.dataset.m; state.closedMonths.has(k) ? state.closedMonths.delete(k) : state.closedMonths.add(k); render(); }
    });
    bar.addEventListener('click', (e) => {
      const b = e.target.closest('button'); if (!b) return;
      if (b.dataset.o) { state.newest = b.dataset.o === 'new'; $$('[data-o]', bar).forEach((x) => x.classList.toggle('on', x === b)); }
      if (b.dataset.a === 'open') { state.open = new Set(groups.map((_, i) => i)); state.closedMonths.clear(); }
      if (b.dataset.a === 'close') { state.open.clear(); }
      render();
    });
    render();
    return { setQuery(q) { state.q = q; render(); } };
  }

  function downloadCSV(t) {
    const lines = [];
    if (t.title) lines.push([t.title]);
    lines.push(t.columns);
    t.rows.forEach((r) => lines.push(Array.isArray(r) ? r.map(plain) : [r.section]));
    const csv = '﻿' + lines.map((l) => l.map((v) => /[",\n;]/.test(v) ? `"${String(v).replace(/"/g, '""')}"` : v).join(',')).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    a.download = `${t.sheet.name} - ${t.name}`.replace(/[\\/:*?"<>|]+/g, '_').slice(0, 90) + '.csv';
    a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  const ICON = {
    download: '<svg viewBox="0 0 24 24"><path d="M12 4v11M7 10l5 5 5-5M5 20h14"/></svg>',
    expand: '<svg viewBox="0 0 24 24"><path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/></svg>',
    info: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 8h.01"/></svg>',
    table: '<svg viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M9 10v10"/></svg>',
    cal: '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/></svg>',
    rows: '<svg viewBox="0 0 24 24"><path d="M4 6h16M4 12h16M4 18h16"/></svg>',
    trophy: '<svg viewBox="0 0 24 24"><path d="M8 4h8v5a4 4 0 0 1-8 0zM8 6H4v1a4 4 0 0 0 4 4M16 6h4v1a4 4 0 0 1-4 4M12 13v4M8 21h8M9 17h6"/></svg>',
  };

  /* Card holding one sheet table, with table / chart toggle */
  function tableCard(t, opts = {}) {
    const card = document.createElement('section');
    card.className = 'card fade-in'; card.id = `t-${t.idx}`;
    const kindLabel = { log: 'Match log', board: 'Leaderboard', table: 'Table' }[t.kind];
    card.innerHTML = `
      <div class="card-head">
        <div><h3>${esc(t.name)}</h3><div class="sub">${kindLabel} · ${fmtNum(t.body.length)} rows${t.dateCol && t.body.length ? ` · ${dateSpan(t)}` : ''}</div></div>
        <span class="spacer"></span>
        <div class="tbl-tools">
          ${t.chartable ? '<div class="seg" role="tablist"><button class="on" data-v="chart">Chart</button><button data-v="table">Table</button></div>' : ''}
          ${t.dateCol ? '<div class="seg" role="tablist"><button class="on" data-v="grouped" title="Entries grouped by day and month">By date</button><button data-v="table" title="One flat, sortable list">All rows</button></div>' : ''}
          ${!t.dateCol && hasSeasonGroups(t) ? '<div class="seg" role="tablist"><button class="on" data-v="season" title="Matches grouped by season">By season</button><button data-v="table" title="One flat, sortable list">All rows</button></div>' : ''}
          <input class="input" type="search" placeholder="Filter rows…" aria-label="Filter rows">
          <button class="icon-btn sm" data-act="csv" title="Download CSV" aria-label="Download CSV">${ICON.download}</button>
          <button class="icon-btn sm" data-act="expand" title="Open full screen" aria-label="Open full screen">${ICON.expand}</button>
        </div>
      </div>
      <div class="view"></div>`;
    const view = $('.view', card), input = $('input', card);
    let tv = null, mode = t.dateCol ? 'grouped' : hasSeasonGroups(t) ? 'season' : t.chartable && !opts.forceTable ? 'chart' : 'table';
    function show() {
      view.innerHTML = '';
      $$('.seg button', card).forEach((b) => b.classList.toggle('on', b.dataset.v === mode));
      input.style.display = mode === 'chart' ? 'none' : '';
      if (mode === 'chart') { const body = document.createElement('div'); body.className = 'card-body'; view.appendChild(body); boardChart(body, t); }
      else if (mode === 'grouped') { tv = groupedView(view, t, { q: input.value.trim() }); }
      else if (mode === 'season') { tv = groupedView(view, t, { q: input.value.trim(), mode: 'season' }); }
      else { tv = tableView(view, t, { q: input.value.trim() }); }
    }
    $('.seg', card)?.addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) { mode = b.dataset.v; show(); } });
    input.addEventListener('input', () => tv && tv.setQuery(input.value.trim()));
    card.addEventListener('click', (e) => {
      const b = e.target.closest('[data-act]'); if (!b) return;
      if (b.dataset.act === 'csv') downloadCSV(t);
      if (b.dataset.act === 'expand') openExpand(t);
    });
    show();
    return card;
  }
  function dateSpan(t) {
    const ds = t.body.map((r) => r[t.dateCol.j]).filter(isDate).map((v) => v.d).sort();
    if (!ds.length) return '';
    return ds[0] === ds[ds.length - 1] ? fmtDate(ds[0]) : `${fmtDate(ds[0])} – ${fmtDate(ds[ds.length - 1])}`;
  }

  /* Leaderboard chart with metric picker */
  function boardChart(body, t) {
    const head = document.createElement('div'); head.className = 'tbl-tools';
    const preferred = t.numCols.findIndex((c) => /^(points|poeni|bodovi|p|gs|goals|gol|k|w|ukupno)$/i.test(norm(c.name)));
    head.innerHTML = `<label class="muted" style="font-size:12.5px">Metric</label><select class="select">${t.numCols.map((c, i) => `<option value="${i}" ${i === Math.max(0, preferred) ? 'selected' : ''}>${c.label && c.label !== c.name ? esc(c.label) : `${esc(c.name || `Column ${i + 1}`)}${gloss(c.name) && key(gloss(c.name)) !== key(c.name) ? ' — ' + esc(gloss(c.name)) : ''}`}</option>`).join('')}</select>`;
    const holder = document.createElement('div'); holder.style.marginTop = '12px';
    body.append(head, holder);
    const sel = $('select', head);
    function draw() {
      holder.innerHTML = '';
      const c = t.numCols[+sel.value];
      const items = t.body
        .filter((r) => r[t.labelCol.j] != null && isNum(r[c.j]) && !/^(ukupno|total)$/i.test(norm(r[t.labelCol.j])))
        .map((r) => ({ label: norm(plain(r[t.labelCol.j])), value: r[c.j] }))
        .sort((a, b) => b.value - a.value);
      if (items.length > 10) { const nz = items.filter((d) => d.value !== 0); if (nz.length) items.splice(0, items.length, ...nz); } // long lists: drop zero rows
      if (!items.length) { holder.innerHTML = '<div class="empty">No values for this metric</div>'; return; }
      hBar(holder, items, { metric: c.label && c.label !== c.name ? c.label : gloss(c.name) ? `${c.name} (${gloss(c.name)})` : c.name || 'Value' });
    }
    sel.addEventListener('change', draw);
    draw();
  }

  function openExpand(t) {
    const dlg = $('#expand');
    $('#expandTitle').textContent = `${t.sheet.name} — ${t.name}`;
    const body = $('#expandBody'); body.innerHTML = '';
    const tools = document.createElement('div'); tools.className = 'tbl-tools';
    tools.innerHTML = '<input class="input" type="search" placeholder="Filter rows…" style="width:260px">';
    body.appendChild(tools);
    const tv = tableView(body, t, { pageSize: 200 });
    $('input', tools).addEventListener('input', (e) => tv.setQuery(e.target.value.trim()));
    dlg.showModal();
  }
  $$('dialog').forEach((d) => {
    d.addEventListener('click', (e) => { if (e.target === d || e.target.closest('[data-close]')) d.close(); });
  });

  /* ---------------- navigation ---------------- */
  function buildNav() {
    const nav = $('#nav');
    let html = `<a class="nav-link" href="#/" data-route="home"><span class="nav-ico"><svg viewBox="0 0 24 24"><path d="M3 11l9-7 9 7v9a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/></svg></span>Overview</a>`;
    DATA.categories.forEach((cat) => {
      const sheets = DATA.sheets.filter((s) => s.category === cat).sort((a, b) => a.order - b.order);
      if (!sheets.length) return;
      html += `<div class="nav-group" data-cat="${esc(cat)}"><button class="nav-group-title" aria-expanded="true"><span class="dot" style="background:${CAT_META[cat].color}"></span>${esc(cat)}<svg class="chev" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></button><div class="nav-items">` +
        sheets.map((s) => `<a class="nav-link" href="#/game/${s.id}" data-route="${s.id}">${esc(s.name)}<span class="count">${s.logged || s.records}</span></a>`).join('') + '</div></div>';
    });
    nav.innerHTML = html;
    nav.addEventListener('click', (e) => {
      const g = e.target.closest('.nav-group-title');
      if (g) { const grp = g.parentElement; grp.classList.toggle('collapsed'); g.setAttribute('aria-expanded', !grp.classList.contains('collapsed')); }
      if (e.target.closest('.nav-link')) closeMenu();
    });
    $('#sidebarFoot').innerHTML = `Source: <b>${esc(DATA.source)}</b><br>${DATA.sheets.length} sheets · updated ${fmtDate(DATA.generated)}`;
    $('#footer').innerHTML = `Game Stats Hub · built from ${esc(DATA.source)} · ${fmtNum(DATA.sheets.reduce((a, s) => a + s.records, 0))} records across ${DATA.sheets.length} sheets`;
  }
  function setActive(route) { $$('#nav .nav-link').forEach((a) => a.classList.toggle('active', a.dataset.route === route)); }
  const closeMenu = () => { $('#sidebar').classList.remove('open'); $('#scrim').classList.remove('show'); };
  $('#menuBtn').addEventListener('click', () => { $('#sidebar').classList.add('open'); $('#scrim').classList.add('show'); });
  $('#scrim').addEventListener('click', closeMenu);

  /* ---------------- views ---------------- */
  function kpi(label, value, hint) { return `<div class="card kpi"><div class="label">${label}</div><div class="value">${value}</div>${hint ? `<div class="hint">${hint}</div>` : ''}</div>`; }

  function viewHome(main) {
    const sheets = DATA.sheets;
    const records = sheets.reduce((a, s) => a + s.records, 0);
    const logged = sheets.reduce((a, s) => a + s.logged, 0);
    const tables = sheets.reduce((a, s) => a + s.tables.length, 0);
    const first = sheets.map((s) => s.first).filter(Boolean).sort()[0];
    const last = sheets.map((s) => s.last).filter(Boolean).sort().pop();
    const logs = sheets.flatMap((s) => s.tables.filter((t) => t.winnerCol));
    const matches = logs.reduce((a, t) => a + winnerStats(t).seq.length, 0);

    main.innerHTML = `
      <section class="hero fade-in">
        <div class="eyebrow">Statistics archive · ${first ? first.slice(0, 4) : ''}–${last ? last.slice(0, 4) : ''}</div>
        <h1>Every match, every goal, every season.</h1>
        <p>An interactive record of ${sheets.length} game competitions — from Haxball team leagues and FIFA careers to CS:GO scoreboards. Pick a game on the left, search for any player, or explore the highlights below.</p>
      </section>
      <div class="grid kpis">
        ${kpi('Competitions', sheets.length, `${DATA.categories.length} game families`)}
        ${kpi('Matches with a result', fmtNum(matches), 'Rows with a recorded winner')}
        ${kpi('Dated log entries', fmtNum(logged), first ? `${fmtDate(first)} → ${fmtDate(last)}` : '')}
        ${kpi('Records', fmtNum(records), `in ${tables} tables`)}
      </div>
      <div class="grid cols-2">
        <section class="card"><div class="card-head"><div><h3>Activity by year</h3><div class="sub">Dated log entries per year, stacked by game family. Click legend items to filter.</div></div></div><div class="card-body" id="actChart"></div></section>
        <section class="card"><div class="card-head"><div><h3>Where the games happened</h3><div class="sub">Share of dated entries by game family</div></div></div><div class="card-body" id="catChart"></div></section>
      </div>
      <div class="grid cols-2" style="margin-top:16px">
        <section class="card"><div class="card-head"><div><h3>Most wins across all match logs</h3><div class="sub">Teams and players named as winner, all games combined</div></div></div><div class="card-body" id="winners"></div></section>
        <section class="card"><div class="card-head"><div><h3>Busiest competitions</h3><div class="sub">Dated entries per sheet</div></div></div><div class="card-body" id="busiest"></div></section>
      </div>
      <div id="cats"></div>`;

    // activity stacked by category
    const cats = DATA.categories.filter((c) => sheets.some((s) => s.category === c && s.logged));
    columns($('#actChart'), ALL_YEARS, cats.map((c) => ({
      name: c, color: CAT_META[c].color,
      values: ALL_YEARS.map((y) => sheets.filter((s) => s.category === c).reduce((a, s) => a + (s.byYear[y] || 0), 0)),
    })), { title: 'Activity by year' });
    donut($('#catChart'), cats.map((c) => ({ label: c, color: CAT_META[c].color, value: sheets.filter((s) => s.category === c).reduce((a, s) => a + s.logged, 0) })).filter((d) => d.value), { centerLabel: 'entries', metric: 'Entries' });

    // winners leaderboard
    const agg = new Map();
    logs.forEach((t) => winnerStats(t).list.forEach((d) => {
      if (d.label === 'Draw') return;
      const k = key(d.label);
      if (!agg.has(k)) agg.set(k, { label: d.label, value: 0, sheets: new Set() });
      const a = agg.get(k); a.value += d.value; a.sheets.add(t.sheet.name);
    }));
    const top = [...agg.values()].sort((a, b) => b.value - a.value).slice(0, 8);
    $('#winners').innerHTML = `<div class="lb">${top.map((d, i) => `<div class="lb-row"><span class="lb-pos">${i + 1}</span><div><div class="lb-name">${esc(d.label)}</div><div class="lb-sub">${esc([...d.sheets].join(', '))}</div></div><span class="lb-val">${fmtNum(d.value)} wins</span></div>`).join('')}</div>`;

    hBar($('#busiest'), sheets.filter((s) => s.logged).sort((a, b) => b.logged - a.logged).slice(0, 10)
      .map((s) => ({ label: s.name, value: s.logged, color: CAT_META[s.category].color, sub: `${s.category} · ${s.first ? fmtDate(s.first) + ' – ' + fmtDate(s.last) : ''}` })), { metric: 'Entries' });

    // per-category game cards
    const catsEl = $('#cats');
    DATA.categories.forEach((cat) => {
      const list = sheets.filter((s) => s.category === cat).sort((a, b) => a.order - b.order);
      if (!list.length) return;
      const sec = document.createElement('section');
      sec.innerHTML = `<div class="section-title"><h2>${esc(cat)}</h2><span>${esc(CAT_META[cat].blurb)} · ${list.length} ${list.length === 1 ? 'sheet' : 'sheets'}</span></div>
        <div class="grid cols-3">${list.map((s) => `
          <a class="card game-card" href="#/game/${s.id}">
            <div class="cat"><span class="sw" style="background:${CAT_META[cat].color}"></span>${esc(cat)}</div>
            <h3>${esc(s.name)}</h3>
            <div class="meta"><span><b>${fmtNum(s.logged || s.records)}</b> ${s.logged ? 'entries' : 'records'}</span><span><b>${s.tables.length}</b> tables</span>${s.first ? `<span>${s.first.slice(0, 4)}${s.last.slice(0, 4) !== s.first.slice(0, 4) ? '–' + s.last.slice(0, 4) : ''}</span>` : ''}</div>
            <div class="spark" title="Entries per year ${ALL_YEARS[0]}–${ALL_YEARS[ALL_YEARS.length - 1]}">${sparkline(ALL_YEARS.map((y) => s.byYear[y] || 0), CAT_META[cat].color)}</div>
          </a>`).join('')}</div>`;
      catsEl.appendChild(sec);
    });
  }

  function viewGame(main, s, focus) {
    const cat = CAT_META[s.category];
    const logs = s.tables.filter((t) => t.dateCol && t.body.length >= 3).sort((a, b) => b.body.length - a.body.length);
    const boards = s.tables.filter((t) => t.chartable).sort((a, b) => b.body.length * b.numCols.length - a.body.length * a.numCols.length);
    const withWinner = logs.filter((t) => t.winnerCol);
    main.innerHTML = `
      <div class="page-head fade-in">
        <div>
          <div class="eyebrow"><a href="#/">Overview</a> <span>/</span> <span style="color:${cat.color}">${esc(s.category)}</span></div>
          <h1>${esc(s.name)}</h1>
          <div class="chips" style="margin-top:12px">
            <span class="chip">${ICON.table}${s.tables.length} tables</span>
            <span class="chip">${ICON.rows}${fmtNum(s.records)} records</span>
            ${s.first ? `<span class="chip">${ICON.cal}${fmtDate(s.first)} – ${fmtDate(s.last)}</span>` : ''}
            ${withWinner.length ? `<span class="chip">${ICON.trophy}${fmtNum(withWinner.reduce((a, t) => a + winnerStats(t).seq.length, 0))} results</span>` : ''}
          </div>
        </div>
      </div>
      ${s.notes.length ? `<div class="notes" style="margin-bottom:18px">${s.notes.slice(0, 6).map((n) => `<div class="note">${ICON.info}<span>${esc(n)}</span></div>`).join('')}</div>` : ''}
      <div class="tabs" role="tablist">
        <button class="on" data-tab="high">Highlights</button>
        <button data-tab="all">All tables<span class="n">${s.tables.length}</span></button>
      </div>
      <div id="tabBody"></div>`;

    function renderHigh(body) {
      redraws = [];
      body.innerHTML = '';
      const grid = document.createElement('div'); grid.className = 'grid cols-2'; body.appendChild(grid);
      let count = 0;
      withWinner.slice(0, 2).forEach((t) => {
        const ws = winnerStats(t); if (!ws.list.length) return;
        const items = colorize(ws.list);
        const c1 = document.createElement('section'); c1.className = 'card fade-in';
        c1.innerHTML = `<div class="card-head"><div><h3>Who wins? — ${esc(t.name)}</h3><div class="sub">${fmtNum(ws.seq.length)} results · ${dateSpan(t)}</div></div></div><div class="card-body"></div>`;
        grid.appendChild(c1); donut($('.card-body', c1), items, { centerLabel: 'results', metric: 'Wins' });
        // cumulative wins race
        const contenders = items.filter((d) => !d.label.startsWith('Other') && d.label !== 'Draw').slice(0, 4);
        if (contenders.length && ws.seq.length >= 4) {
          const series = contenders.map((d) => { let acc = 0; return { name: d.label, color: d.color, values: ws.seq.map((k) => (acc += k === key(d.label) ? 1 : 0)) }; });
          const c2 = document.createElement('section'); c2.className = 'card fade-in';
          c2.innerHTML = `<div class="card-head"><div><h3>Wins race</h3><div class="sub">Cumulative wins, match by match</div></div></div><div class="card-body"></div>`;
          grid.appendChild(c2);
          const dated = t.body.filter((r) => r[t.winnerCol.j] != null && !/^[-—]$/.test(plain(r[t.winnerCol.j]).trim())).map((r) => r[t.dateCol.j]);
          lines($('.card-body', c2), ws.seq.map((_, i) => i + 1), series, {
            xLabel: (x) => `#${x}`, tipLabel: (x, i) => `Match #${x}${isDate(dated[i]) ? ' · ' + fmtDate(dated[i].d) : ''}`, title: 'Cumulative wins',
          });
        }
        count += 2;
      });
      // activity of the biggest log
      if (logs.length) {
        const t = logs[0];
        const ds = t.body.map((r) => r[t.dateCol.j]).filter(isDate).map((v) => v.d);
        const months = [...new Set(ds.map((d) => d.slice(0, 7)))].sort();
        if (months.length >= 2) {
          const all = []; let [y, m] = months[0].split('-').map(Number); const [ey, em] = months[months.length - 1].split('-').map(Number);
          while (y < ey || (y === ey && m <= em)) { all.push(`${y}-${String(m).padStart(2, '0')}`); m++; if (m > 12) { m = 1; y++; } }
          const byYear = all.length > 36;
          const labels = byYear ? [...new Set(all.map((x) => x.slice(0, 4)))] : all;
          const vals = labels.map((l) => ds.filter((d) => d.startsWith(l)).length);
          const c = document.createElement('section'); c.className = 'card fade-in';
          c.innerHTML = `<div class="card-head"><div><h3>Activity</h3><div class="sub">${esc(t.name)} — entries per ${byYear ? 'year' : 'month'}</div></div></div><div class="card-body"></div>`;
          grid.appendChild(c);
          columns($('.card-body', c), labels.map((l) => byYear ? l : `${MONTHS[+l.slice(5) - 1]} ${l.slice(2, 4)}`), [{ name: 'Entries', color: cat.color, values: vals }], { height: 220 });
          count++;
        }
      }
      // breakdowns of categorical columns in logs without a winner column (e.g. locations, roles)
      logs.filter((t) => !t.winnerCol).slice(0, 1).forEach((t) => {
        t.cols.filter((c) => c.type === 'text' && c.count >= 20 && c.distinct >= 2 && c.distinct <= 15).slice(0, 4).forEach((c) => {
          const counts = new Map();
          t.body.forEach((r) => { const v = r[c.j]; if (v == null) return; const k = key(plain(v)); if (!counts.has(k)) counts.set(k, { label: norm(plain(v)), value: 0 }); counts.get(k).value++; });
          let list = [...counts.values()].sort((a, b) => b.value - a.value);
          const order = VALUE_ORDER[key(c.name)];
          if (order) list.sort((a, b) => order.indexOf(key(a.label)) - order.indexOf(key(b.label)));
          const fixed = VALUE_COLORS[key(c.name)];
          const items = fixed ? list.map((d) => ({ ...d, color: fixed[key(d.label)] || OTHER })) : colorize(list);
          const card = document.createElement('section'); card.className = 'card fade-in';
          const g = gloss(c.name);
          card.innerHTML = `<div class="card-head"><div><h3>Breakdown by ${esc(c.name.charAt(0) + c.name.slice(1).toLowerCase())}</h3><div class="sub">${fmtNum(c.count)} entries in ${esc(t.name)}</div></div></div><div class="card-body"></div>`;
          grid.appendChild(card); donut($('.card-body', card), items, { centerLabel: 'entries', metric: 'Entries' }); count++;
        });
      });
      boards.slice(0, 4).forEach((t) => {
        const c = document.createElement('section'); c.className = 'card fade-in';
        c.innerHTML = `<div class="card-head"><div><h3>${esc(t.name)}</h3><div class="sub">Leaderboard · ${t.body.length} entries</div></div></div><div class="card-body"></div>`;
        grid.appendChild(c); boardChart($('.card-body', c), t); count++;
      });
      if (!count) body.innerHTML = '<div class="card empty">This sheet has no chartable data — see “All tables”.</div>';
      // key tables right under highlights
      const keyTables = [...new Set([...logs.slice(0, 1)])];
      if (keyTables.length) {
        const h = document.createElement('div'); h.className = 'section-title'; h.innerHTML = '<h2>Match log</h2><span>Grouped by month and day — click a day to see its entries, or switch to “All rows” for one flat list</span>';
        body.appendChild(h);
        keyTables.forEach((t) => body.appendChild(tableCard(t, { forceTable: true })));
      }
    }
    function renderAll(body, focusIdx) {
      redraws = [];
      body.innerHTML = '';
      const tools = document.createElement('div'); tools.className = 'tbl-tools'; tools.style.marginBottom = '14px';
      tools.innerHTML = `<div class="seg" id="kindSeg"><button class="on" data-k="all">All</button><button data-k="log">Match logs</button><button data-k="board">Leaderboards</button><button data-k="table">Other</button></div>`;
      body.appendChild(tools);
      const list = document.createElement('div'); list.className = 'grid'; body.appendChild(list);
      const draw = (k) => {
        redraws = []; list.innerHTML = '';
        s.tables.filter((t) => k === 'all' || t.kind === k).forEach((t) => list.appendChild(tableCard(t)));
        if (!list.children.length) list.innerHTML = '<div class="card empty">No tables of this kind in this sheet.</div>';
      };
      tools.addEventListener('click', (e) => { const b = e.target.closest('button'); if (!b) return; $$('button', tools).forEach((x) => x.classList.toggle('on', x === b)); draw(b.dataset.k); });
      draw('all');
      if (focusIdx != null) { const el = $(`#t-${focusIdx}`, list); if (el) { el.scrollIntoView({ block: 'start' }); el.style.boxShadow = '0 0 0 2px var(--accent)'; } }
    }
    const tabBody = $('#tabBody');
    const tabs = $('.tabs', main);
    const select = (tab, f) => { $$('button', tabs).forEach((b) => b.classList.toggle('on', b.dataset.tab === tab)); tab === 'all' ? renderAll(tabBody, f) : renderHigh(tabBody); };
    tabs.addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) select(b.dataset.tab); });
    select(focus != null ? 'all' : 'high', focus);
  }

  /* ================= soccer sheet page ================= */
  const SECTIONS = [
    ['standings', 'Standings', 'The overall record of each side: wins, draws, losses, goals and points.'],
    ['results', 'Match results', 'Every match that was played, grouped by day or by season.'],
    ['season', 'Seasons', 'Everything that belongs to one season together: the league table, its fixtures, the cup and the teams each player picked.'],
    ['league', 'Season tables', 'The league table of each season, numbered in the order they appear in the sheet.'],
    ['cup', 'Cups', 'Cup matches, numbered in the order they appear in the sheet.'],
    ['tournament', 'Tournaments', 'Each tournament with its matches, its final table and, where there was one, the final.'],
    ['medals', 'Medals & rankings', 'Gold, silver and bronze finishes and the overall rankings.'],
    ['players', 'Players & squads', 'Goals, assists, awards and squad lists.'],
    ['other', 'Other tables', 'Smaller tables from the sheet that do not fit the groups above.'],
  ];

  function parseRosters(notes) {
    const teams = []; const rest = [];
    notes.forEach((n) => {
      const parts = n.split(' · ').map((p) => /^([^:]{1,20}):\s*(.+)$/.exec(p.trim()));
      if (parts.length >= 2 && parts.every(Boolean)) parts.forEach((m) => teams.push({ team: norm(m[1]), members: m[2].split(/\s*(?:&|,)\s*/).map(norm).filter(Boolean) }));
      else rest.push(n);
    });
    return { teams, rest };
  }

  // champion of a league table: position 1, else most points
  function tableLeader(t) {
    if (t.empty) return null;
    const pos = t.cols.find((c) => /^(POSITION|POS|POZICIJA)$/.test(key(c.name)) && c.type === 'num');
    const pts = t.cols.find((c) => /^(POINTS|P|POENI|BODOVI)$/.test(key(c.name)) && c.type === 'num');
    let rows = t.body.filter((r) => r[0] != null);
    if (pos) { const one = rows.filter((r) => r[pos.j] === 1); if (one.length === 1) return { name: plain(one[0][0]), pts: pts ? one[0][pts.j] : null }; }
    if (pts) { rows = rows.slice().sort((a, b) => (b[pts.j] || 0) - (a[pts.j] || 0)); if (rows[0] && rows[0][pts.j] > 0 && (!rows[1] || rows[1][pts.j] < rows[0][pts.j])) return { name: plain(rows[0][0]), pts: rows[0][pts.j] }; }
    return null;
  }
  function tournamentWinner(parts) {
    const fin = parts.find((p) => p.part === 'Final');
    if (fin) {
      const r = fin.body.find((x) => isScore(x[2]) && x[2].s[0] !== x[2].s[1]);
      if (r) return { name: plain(r[2].s[0] > r[2].s[1] ? r[0] : r[1]), how: `won the final ${r[2].s[0]}–${r[2].s[1]}`.replace(/(\d+)–(\d+)/, (m, a, b) => `${Math.max(a, b)}–${Math.min(a, b)}`) };
    }
    const st = parts.find((p) => p.part === 'Standings');
    if (st && st.body[0] && st.body[0][0] != null) {
      const ptsJ = st.columns.findIndex((c) => key(c) === 'BODOVI');
      return { name: plain(st.body[0][0]), how: `top of the table${ptsJ >= 0 && st.body[0][ptsJ] != null ? ` (${st.body[0][ptsJ]} pts)` : ''}` };
    }
    return null;
  }

  function keyFacts(t) {
    const rows = t.body.map((r) => ({ r, m: matchOf(t, r) })).filter((x) => x.m && x.m.played);
    if (!rows.length) return [];
    const facts = [];
    const goals = rows.reduce((a, x) => a + scoreNum(x.m.hs) + scoreNum(x.m.as), 0);
    const when = (r) => t.dateCol && isDate(r[t.dateCol.j]) ? fmtDate(r[t.dateCol.j].d) : '';
    const line = (x) => { const a = scoreNum(x.m.hs), b = scoreNum(x.m.as); return a >= b ? `${x.m.home} ${a}–${b} ${x.m.away}` : `${x.m.away} ${b}–${a} ${x.m.home}`; };
    const hasET = t.cols.some((c) => /^(ET|ET1|ET2|PEN|P)$/.test(key(c.name)));
    facts.push({ label: 'Matches played', value: fmtNum(rows.length), hint: `${fmtNum(goals)} goals in total` });
    facts.push({ label: 'Goals per match', value: (goals / rows.length).toFixed(1), hint: 'average of both sides' });
    const big = rows.slice().sort((a, b) => Math.abs(scoreNum(b.m.hs) - scoreNum(b.m.as)) - Math.abs(scoreNum(a.m.hs) - scoreNum(a.m.as)))[0];
    facts.push({ label: 'Biggest win', value: `${Math.max(scoreNum(big.m.hs), scoreNum(big.m.as))}–${Math.min(scoreNum(big.m.hs), scoreNum(big.m.as))}`, hint: `${line(big)}${when(big.r) ? ' · ' + when(big.r) : ''}` });
    const high = rows.slice().sort((a, b) => (scoreNum(b.m.hs) + scoreNum(b.m.as)) - (scoreNum(a.m.hs) + scoreNum(a.m.as)))[0];
    facts.push({ label: 'Most goals in one match', value: fmtNum(scoreNum(high.m.hs) + scoreNum(high.m.as)), hint: `${line(high)}${when(high.r) ? ' · ' + when(high.r) : ''}` });
    const draws = rows.filter((x) => scoreNum(x.m.hs) === scoreNum(x.m.as)).length;
    facts.push({ label: 'Draws', value: fmtNum(draws), hint: `${Math.round(draws / rows.length * 100)}% of matches${hasET ? ' (before extra time)' : ''}` });
    if (t.winnerCol && !t.sheet.seasonView) { // the season view lists games by pairing, not in time order
      const seq = winnerStats(t).seq; const labels = winnerStats(t).counts;
      let best = { k: null, n: 0 }, cur = { k: null, n: 0 };
      seq.forEach((k) => { if (k === 'DRAW') { cur = { k: null, n: 0 }; return; } cur = cur.k === k ? { k, n: cur.n + 1 } : { k, n: 1 }; if (cur.n > best.n) best = { ...cur }; });
      if (best.k) facts.push({ label: 'Longest winning streak', value: `${best.n} in a row`, hint: labels.get(best.k).label });
    }
    const motm = t.cols.find((c) => key(c.name) === 'MOTM');
    if (motm) {
      const c = new Map(); t.body.forEach((r) => { const v = r[motm.j]; if (v == null || /^x$/i.test(norm(v))) return; const k = key(v); c.set(k, { v: norm(v), n: (c.get(k)?.n || 0) + 1 }); });
      const top = [...c.values()].sort((a, b) => b.n - a.n)[0];
      if (top) facts.push({ label: 'Most “man of the match”', value: top.v, hint: `${top.n} times` });
    }
    return facts;
  }

  function h2hPanel(container, tables, rosters) {
    const card = document.createElement('section'); card.className = 'card h2h fade-in'; container.appendChild(card);
    let cur = 0;
    function draw() {
      const t = tables[cur];
      const col = (re) => t.cols.find((c) => re.test(key(c.name)) && c.type === 'num');
      const W = col(/^W$/), D = col(/^D$/), L = col(/^L$/), GS = col(/^GS$/), GC = col(/^(GT|GC)$/), PT = col(/^(POINTS|P|POENI)$/), ELO = col(/^ELO$/);
      const [r1, r2] = t.body;
      const name = (r) => norm(plain(r[0]));
      const val = (r, c) => c && isNum(r[c.j]) ? r[c.j] : null;
      const team = (r, side) => {
        const ro = rosters.find((x) => key(x.team) === key(name(r)));
        return `<div class="h2h-team ${side}"><div class="h2h-name">${esc(name(r))}</div>${ro ? `<div class="h2h-roster">${ro.members.map((m) => `<span>${esc(m)}</span>`).join('')}</div>` : ''}<div class="h2h-big">${val(r, W) ?? '–'}<small>wins</small></div></div>`;
      };
      const played = (val(r1, W) || 0) + (val(r2, W) || 0) + (D ? val(r1, D) || 0 : 0);
      const cmp = (label, c, tipText) => {
        if (!c) return '';
        const a = val(r1, c) || 0, b = val(r2, c) || 0, tot = Math.abs(a) + Math.abs(b) || 1;
        return `<div class="cmp" title="${esc(tipText || label)}"><span class="cv${a > b ? ' lead' : ''}">${fmtNum(a)}</span><div class="cmp-mid"><div class="cmp-label">${esc(label)}</div><div class="cmp-bar"><span style="width:${Math.abs(a) / tot * 100}%;background:var(--series-1)"></span><span style="width:${Math.abs(b) / tot * 100}%;background:var(--series-2)"></span></div></div><span class="cv${b > a ? ' lead' : ''}">${fmtNum(b)}</span></div>`;
      };
      card.innerHTML = `
        <div class="card-head"><div><h3>Head to head</h3><div class="sub">${esc(t.name)}${played ? ` · ${fmtNum(played)} matches` : ''}</div></div><span class="spacer"></span>
          ${tables.length > 1 ? `<div class="seg">${tables.map((x, i) => `<button data-i="${i}" class="${i === cur ? 'on' : ''}">${esc(x.name.replace(/^Standings:?\s*/, ''))}</button>`).join('')}</div>` : ''}</div>
        <div class="card-body">
          <div class="h2h-top">${team(r1, 'left')}<div class="h2h-vs"><span>vs</span>${D ? `<small>${fmtNum(val(r1, D) || 0)} draws</small>` : ''}</div>${team(r2, 'right')}</div>
          <div class="cmps">${cmp('Wins', W)}${cmp('Goals scored', GS)}${cmp('Goals conceded', GC)}${cmp('Points', PT)}${cmp('ELO rating', ELO)}</div>
        </div>`;
    }
    card.addEventListener('click', (e) => { const b = e.target.closest('[data-i]'); if (b) { cur = +b.dataset.i; draw(); } });
    draw();
  }

  /* ---------- cups written as "A - B | score" rows with a FINALE marker ---------- */
  function parseCup(t) {
    const rounds = [{ name: 'Semi-finals', games: [] }, { name: 'Final', games: [] }];
    let cur = 0;
    t.body.forEach((r) => {
      const label = norm(plain(r[0] ?? ''));
      if (/^FINAL/i.test(label)) { cur = 1; return; }
      if (!label) return;
      const nums = r.slice(1).filter((v) => typeof v === 'number');
      const [a, b] = label.split(/\s+-\s+/);
      rounds[cur].games.push({ a: a || label, b: b || '', sa: nums.length >= 2 ? nums[0] : null, sb: nums.length >= 2 ? nums[1] : null });
    });
    const fin = rounds[1].games.find((g) => g.sa != null);
    const winner = fin ? (fin.sa > fin.sb ? fin.a : fin.sb > fin.sa ? fin.b : null) : null;
    return { rounds: rounds.filter((x) => x.games.length), winner, played: rounds.some((x) => x.games.some((g) => g.sa != null)) };
  }
  function bracketHTML(cup) {
    const game = (g, fin) => {
      if (g.sa == null) return `<div class="bk-game unplayed"><span>${esc(g.a)}</span>${g.b ? `<span class="muted">vs</span><span>${esc(g.b)}</span>` : ''}<span class="muted np">not played</span></div>`;
      const aw = g.sa > g.sb, bw = g.sb > g.sa;
      return `<div class="bk-game${fin ? ' fin' : ''}"><span class="tm${aw ? ' won' : ''}">${esc(g.a)}</span><span class="board"><span class="sc${aw ? ' w' : ''}">${g.sa}</span><span class="dash">–</span><span class="sc${bw ? ' w' : ''}">${g.sb}</span></span><span class="tm${bw ? ' won' : ''}">${esc(g.b)}</span></div>`;
    };
    return `<div class="bracket mt-wrap">${cup.rounds.map((rd) => `<div class="bk-round"><div class="bk-title">${rd.name}</div>${rd.games.map((g) => game(g, rd.name === 'Final')).join('')}</div>`).join('')}
      ${cup.winner ? `<div class="bk-winner">🏆 <b>${esc(cup.winner)}</b> won the cup</div>` : ''}</div>`;
  }

  /* ---------- league table computed from a GAME log ---------- */
  function seasonTable(t, rows) {
    const T = new Map();
    const get = (n) => { const k = key(n); if (!T.has(k)) T.set(k, { name: n, P: 0, W: 0, D: 0, L: 0, GS: 0, GC: 0 }); return T.get(k); };
    rows.forEach((r) => {
      const m = matchOf(t, r); if (!m) return;
      const A = get(m.home), B = get(m.away);
      if (!m.played) return;
      const a = scoreNum(m.hs), b = scoreNum(m.as);
      A.P++; B.P++; A.GS += a; A.GC += b; B.GS += b; B.GC += a;
      if (a > b) { A.W++; B.L++; } else if (b > a) { B.W++; A.L++; } else { A.D++; B.D++; }
    });
    return [...T.values()].map((x) => ({ ...x, GD: x.GS - x.GC, Pts: x.W * 3 + x.D }))
      .sort((x, y) => y.Pts - x.Pts || y.GD - x.GD || y.GS - x.GS);
  }
  function leagueHTML(list) {
    return `<table class="data mini"><thead><tr><th>#</th><th>Team</th><th class="num" title="Played">P</th><th class="num" title="Wins">W</th><th class="num" title="Draws">D</th><th class="num" title="Losses">L</th><th class="num" title="Goals scored : conceded">Goals</th><th class="num" title="Goal difference">+/−</th><th class="num" title="Points (3 for a win, 1 for a draw)">Pts</th></tr></thead><tbody>
      ${list.map((x, i) => `<tr class="${i === 0 ? 'lead' : ''}"><td>${i === 0 ? '🏆' : i + 1}</td><td><b>${esc(x.name)}</b></td><td class="num">${x.P}</td><td class="num">${x.W}</td><td class="num">${x.D}</td><td class="num">${x.L}</td><td class="num">${x.GS}:${x.GC}</td><td class="num ${x.GD < 0 ? 'neg' : ''}">${x.GD > 0 ? '+' : ''}${x.GD}</td><td class="num"><b>${x.Pts}</b></td></tr>`).join('')}
    </tbody></table>`;
  }

  /* ---------- season-by-season view (FIFA 17 OLD) ---------- */
  function seasonView(container, s, t) {
    const groups = buildSectionGroups(t).map((g) => ({ ...g, n: +((/\d+/.exec(g.label) || [])[0] || 0) }));
    const played = groups.filter((g) => g.rows.some((r) => (matchOf(t, r) || {}).played));
    const waiting = groups.filter((g) => !played.includes(g));
    const cups = new Map(s.tables.filter((x) => x.bracket).map((x) => [x.season, parseCup(x)]));
    let cur = played.length - 1;
    const root = document.createElement('div'); root.className = 'sv'; container.appendChild(root);
    function draw() {
      const g = played[cur];
      const table = seasonTable(t, g.rows);
      const cup = cups.get(g.n);
      const wins = (r) => { const m = matchOf(t, r); return m; };
      // matches grouped by pairing, in the order they were played
      const pairs = new Map();
      g.rows.forEach((r) => { const m = wins(r); if (!m) return; const k = [key(m.home), key(m.away)].sort().join('|'); if (!pairs.has(k)) pairs.set(k, { home: m.home, away: m.away, rows: [] }); pairs.get(k).rows.push(r); });
      const motmCol = t.cols.find((c) => key(c.name) === 'MOTM');
      const pairHTML = [...pairs.values()].map((p) => {
        const rec = { [key(p.home)]: 0, [key(p.away)]: 0, d: 0 };
        p.rows.forEach((r) => { const m = matchOf(t, r); if (!m.played) return; const a = scoreNum(m.hs), b = scoreNum(m.as); if (a === b) rec.d++; else rec[key(a > b ? m.home : m.away)]++; });
        const summary = `${esc(p.home)} <b>${rec[key(p.home)]}</b> · draws <b>${rec.d}</b> · ${esc(p.away)} <b>${rec[key(p.away)]}</b>`;
        return `<div class="sv-pair"><div class="sv-pair-head"><h4>${esc(p.home)} <span class="muted">vs</span> ${esc(p.away)}</h4><span class="sv-rec" title="Wins and draws in this pairing">${summary}</span></div>
          ${p.rows.map((r, i) => { const m = matchOf(t, r); const mo = motmCol && r[motmCol.j]; const showMo = mo && !/^x$/i.test(norm(mo));
            return `<div class="sv-game"><span class="sv-no">Game ${i + 1}</span>${matchHTML(t, r)}<span class="sv-motm">${m.played && showMo ? `<span title="Man of the match">⭐ ${esc(mo)}</span>` : m.played ? '<span class="muted" title="No man of the match recorded">–</span>' : ''}</span></div>`; }).join('')}
        </div>`;
      }).join('');
      root.innerHTML = `
        <div class="sv-nav">
          <span class="muted">Season</span>
          <div class="seg">${played.map((x, i) => `<button data-s="${i}" class="${i === cur ? 'on' : ''}">${x.n}</button>`).join('')}</div>
          ${waiting.length ? `<span class="muted sv-wait">Seasons ${waiting[0].n}–${waiting[waiting.length - 1].n} have not been played yet</span>` : ''}
        </div>
        <div class="sv-head">
          <div><h3>${esc(g.label)}</h3><div class="sub">${fmtNum(g.rows.filter((r) => matchOf(t, r).played).length)} league matches · every team plays each other 4 times</div></div>
          <span class="spacer"></span>
          <div class="sv-badges">
            ${table[0] ? `<span class="sv-badge"><small>League champion</small>🏆 ${esc(table[0].name)}</span>` : ''}
            ${cup && cup.winner ? `<span class="sv-badge"><small>Cup winner</small>🏆 ${esc(cup.winner)}</span>` : ''}
          </div>
        </div>
        <div class="sv-grid">
          <section class="card"><div class="card-head"><div><h3>League table</h3><div class="sub">Win = 3 points, draw = 1 point</div></div></div><div class="card-body">${leagueHTML(table)}</div></section>
          ${cup ? `<section class="card"><div class="card-head"><div><h3>National-team cup</h3><div class="sub">Played alongside the league${cup.played ? '' : ' · not played yet'}</div></div></div><div class="card-body">${bracketHTML(cup)}</div></section>` : ''}
        </div>
        <div class="section-title"><h2>Matches</h2><span>Grouped by pairing, in the order they were played. The winner’s score is green.</span></div>
        <div class="sv-pairs">${pairHTML}</div>`;
    }
    root.addEventListener('click', (e) => { const b = e.target.closest('[data-s]'); if (b) { cur = +b.dataset.s; draw(); } });
    draw();
  }

  /* ---------- squads from a players table ("Name|rating|") ---------- */
  const POS_ORDER = ['GK', 'LB', 'LWB', 'CB', 'RB', 'RWB', 'CDM', 'CM', 'LM', 'RM', 'CAM', 'LW', 'RW', 'CF', 'ST'];
  function squadsHTML(t) {
    const H = t.columns.map(key);
    const jT = 0, jP = H.indexOf('IGRAČ'), jG = H.indexOf('GOL'), jPos = H.indexOf('POS');
    const teams = []; let cur = null; const seen = new Set();
    t.body.forEach((r) => {
      if (r[jT] != null) { const k = key(r[jT]); cur = teams.find((x) => key(x.name) === k); if (!cur) { cur = { name: norm(r[jT]), players: [] }; teams.push(cur); } else cur.late = true; if (seen.has(k)) cur.lateNow = true; seen.add(k); }
      if (!cur || r[jP] == null) return;
      const m = /^([^|]+)\|(\d{2})\|$/.exec(String(r[jP]).trim());
      cur.players.push({ name: m ? m[1] : String(r[jP]), rating: m ? +m[2] : null, goals: isNum(r[jG]) ? r[jG] : 0, pos: r[jPos] ? String(r[jPos]) : '', late: !!cur.lateNow });
    });
    teams.forEach((x) => delete x.lateNow);
    return `<div class="squads">${teams.map((tm) => {
      const goals = tm.players.reduce((a, p) => a + p.goals, 0);
      const ps = tm.players.slice().sort((a, b) => (POS_ORDER.indexOf(a.pos) - POS_ORDER.indexOf(b.pos)) || b.rating - a.rating);
      const top = tm.players.slice().sort((a, b) => b.goals - a.goals)[0];
      return `<div class="squad"><div class="squad-head"><b>${esc(tm.name)}</b><span class="muted">${tm.players.length} players · ${goals} goals${top && top.goals ? ` · top scorer ${esc(top.name)} (${top.goals})` : ''}</span></div>
        <table class="data mini"><thead><tr><th title="Position">Pos</th><th>Player</th><th class="num" title="FIFA rating">Rating</th><th class="num">Goals</th></tr></thead><tbody>
        ${ps.map((p) => `<tr><td><span class="pos">${esc(p.pos)}</span></td><td>${esc(p.name)}${p.late ? ' <span class="late" title="Listed separately at the bottom of the sheet — joined later">new</span>' : ''}</td><td class="num"><span class="rating">${p.rating ?? ''}</span></td><td class="num">${p.goals ? `<b>${p.goals}</b>` : '<span class="muted">0</span>'}</td></tr>`).join('')}
        </tbody></table></div>`;
    }).join('')}</div>`;
  }

  function viewSoccer(main, s, focus) {
    const cat = CAT_META[s.category];
    const live = s.tables.filter((t) => !t.empty);
    const empties = s.tables.filter((t) => t.empty);
    const results = live.filter((t) => t.section === 'results');
    const { teams: rosters, rest: otherNotes } = parseRosters(s.notes);
    const matchCount = results.reduce((a, t) => a + (t.match ? t.body.filter((r) => (matchOf(t, r) || {}).played).length : t.body.length), 0);
    const grouping = results.some((t) => t.dateCol) ? 'by month and day' : results.some(hasSeasonGroups) ? 'by season' : '';
    main.innerHTML = `
      <div class="page-head fade-in">
        <div>
          <div class="eyebrow"><a href="#/">Overview</a> <span>/</span> <span style="color:${cat.color}">${esc(s.category)}</span></div>
          <h1>${esc(s.name)}</h1>
          <div class="chips" style="margin-top:12px">
            ${matchCount ? `<span class="chip">${ICON.trophy}${fmtNum(matchCount)} matches</span>` : ''}
            ${s.first ? `<span class="chip">${ICON.cal}${fmtDate(s.first)} – ${fmtDate(s.last)}</span>` : ''}
            <span class="chip">${ICON.table}${live.length} tables${empties.length ? ` (+${empties.length} empty)` : ''}</span>
          </div>
        </div>
      </div>
      <section class="card about fade-in">
        <div class="about-icon" style="background:${cat.color}"><svg viewBox="0 0 24 24">${cat.icon}</svg></div>
        <div class="about-body">
          <h3>About this sheet</h3>
          <p>${esc(SHEET_INFO[s.id] || '')}</p>
          ${rosters.length ? `<div class="rosters">${rosters.map((r) => `<div class="roster"><b>${esc(r.team)}</b>${r.members.map((m) => `<span>${esc(m)}</span>`).join('')}</div>`).join('')}</div>` : ''}
          ${otherNotes.length ? `<div class="notes" style="margin-top:10px">${otherNotes.map((n) => `<div class="note">${ICON.info}<span>${esc(n)}</span></div>`).join('')}</div>` : ''}
          <details class="howto"><summary>How to read these tables</summary><ul>
            <li><b>Scores</b> are shown as <span class="mt inline"><span class="board"><span class="sc w">3</span><span class="dash">–</span><span class="sc">1</span></span></span>: the first number belongs to the side on the left, and the winner’s number is green.</li>
            <li><b>Column names</b> are written out in plain words. The original abbreviation from the spreadsheet is shown in small grey letters under the name — hover a heading for more.</li>
            ${grouping ? `<li><b>Matches</b> are grouped ${grouping}. Click a group to open it, or use “All rows” for one long list you can sort.</li>` : ''}
            <li><b>Filter</b> any table by typing a name, team or date into its filter box. Click a column heading to sort.</li>
            ${empties.length ? `<li><b>Empty tables</b> (no games played yet) are hidden. Open “All tables” and use “Show empty tables” to see them.</li>` : ''}
            <li>Open the <b>Glossary</b> (top right) for every abbreviation.</li>
          </ul></details>
        </div>
      </section>
      <div class="tabs" role="tablist">
        <button class="on" data-tab="high">Overview</button>
        ${results.length ? `<button data-tab="matches">Matches<span class="n">${fmtNum(matchCount)}</span></button>` : ''}
        <button data-tab="all">All tables<span class="n">${live.length}</span></button>
      </div>
      <div id="tabBody"></div>`;

    function renderHigh(body) {
      redraws = []; body.innerHTML = '';
      // head to head
      const pairs = live.filter((t) => t.section === 'standings' && t.body.length === 2 && t.cols.some((c) => key(c.name) === 'W'));
      if (pairs.length) h2hPanel(body, pairs, rosters);
      if (s.seasonView) {
        // overall table + titles per season, from the match list and the cups
        const t = results[0];
        const seasons = buildSectionGroups(t).filter((g) => g.rows.some((r) => (matchOf(t, r) || {}).played));
        const all = seasonTable(t, seasons.flatMap((g) => g.rows));
        const cups = s.tables.filter((x) => x.bracket).map((x) => ({ n: x.season, cup: parseCup(x) }));
        const titles = seasons.map((g) => { const n = +(/\d+/.exec(g.label) || [0])[0]; const c = cups.find((x) => x.n === n); return { n, champ: seasonTable(t, g.rows)[0], cup: c && c.cup.winner }; });
        const wrap = document.createElement('div'); wrap.className = 'grid cols-2'; body.appendChild(wrap);
        wrap.innerHTML = `
          <section class="card fade-in"><div class="card-head"><div><h3>All-time league table</h3><div class="sub">All ${fmtNum(all.reduce((a, x) => a + x.P, 0) / 2)} league matches of seasons ${titles[0].n}–${titles[titles.length - 1].n} · win = 3 pts, draw = 1</div></div></div><div class="card-body">${leagueHTML(all)}</div></section>
          <section class="card fade-in"><div class="card-head"><div><h3>Titles per season</h3><div class="sub">League champion and national-team cup winner</div></div></div><div class="card-body">
            <table class="data mini"><thead><tr><th>Season</th><th>League champion</th><th>Cup winner</th></tr></thead><tbody>
            ${titles.map((x) => `<tr><td>Season ${x.n}</td><td>🏆 <b>${esc(x.champ ? x.champ.name : '–')}</b> <span class="muted">${x.champ ? x.champ.Pts + ' pts' : ''}</span></td><td>${x.cup ? `🏆 ${esc(x.cup)}` : '<span class="muted">–</span>'}</td></tr>`).join('')}
            </tbody></table>
            <p class="muted" style="margin:12px 0 0;font-size:12.5px">Open the <b>Matches</b> tab to see every season’s table, cup and games.</p></div></section>`;
      }
      // key facts per results log
      results.filter((t) => t.match).forEach((t) => {
        const facts = keyFacts(t); if (!facts.length) return;
        const h = document.createElement('div'); h.className = 'section-title';
        h.innerHTML = `<h2>Key facts</h2><span>${results.length > 1 ? esc(t.name) : 'calculated from every match in this sheet'}</span>`;
        body.appendChild(h);
        const g = document.createElement('div'); g.className = 'grid facts'; body.appendChild(g);
        g.innerHTML = facts.map((f) => `<div class="card fact"><div class="label">${esc(f.label)}</div><div class="value">${esc(f.value)}</div><div class="hint">${esc(f.hint || '')}</div></div>`).join('');
      });
      // champions per season / tournament
      const seasonTables = live.filter((t) => t.section === 'season' && t.role === 'table').concat(live.filter((t) => t.section === 'league'));
      const champs = seasonTables.map((t, i) => ({ t, i, lead: tableLeader(t) })).filter((x) => x.lead);
      const tours = [...new Set(live.filter((t) => t.tournament).map((t) => t.tournament))];
      const tourW = tours.map((n) => ({ n, w: tournamentWinner(live.filter((t) => t.tournament === n)) })).filter((x) => x.w);
      const grid = document.createElement('div'); grid.className = 'grid cols-2'; grid.style.marginTop = '16px'; body.appendChild(grid);
      if (champs.length && !s.seasonView) {
        const c = document.createElement('section'); c.className = 'card fade-in';
        const label = (x) => x.t.season ? `Season ${x.t.season}` : `Season table ${x.i - seasonTables.filter((y) => y.season).length + 1}`;
        const counts = new Map(); champs.forEach((x) => counts.set(key(x.lead.name), (counts.get(key(x.lead.name)) || 0) + 1));
        c.innerHTML = `<div class="card-head"><div><h3>Champions</h3><div class="sub">Winner of each league table${counts.size ? ` · ${[...counts.entries()].sort((a, b) => b[1] - a[1]).map(([k, n]) => `${champs.find((x) => key(x.lead.name) === k).lead.name} ${n}×`).join(', ')}` : ''}</div></div></div>
          <div class="card-body"><div class="lb">${champs.map((x) => `<div class="lb-row"><span class="lb-pos">🏆</span><div><div class="lb-name">${esc(x.lead.name)}</div><div class="lb-sub">${esc(label(x))}</div></div><span class="lb-val">${x.lead.pts != null ? `${fmtNum(x.lead.pts)} pts` : ''}</span></div>`).join('')}</div></div>`;
        grid.appendChild(c);
      }
      if (tourW.length) {
        const c = document.createElement('section'); c.className = 'card fade-in';
        c.innerHTML = `<div class="card-head"><div><h3>Tournament winners</h3><div class="sub">From each tournament’s final or final table</div></div></div>
          <div class="card-body"><div class="lb">${tourW.map((x) => `<div class="lb-row"><span class="lb-pos">🏆</span><div><div class="lb-name">${esc(x.w.name)}</div><div class="lb-sub">${esc(x.n.replace(/^BAJRAMSKI TURNIR$/i, 'Bajram tournament').replace(/^TURNIR/i, 'Tournament'))}</div></div><span class="lb-val muted" style="font-weight:500">${esc(x.w.how)}</span></div>`).join('')}</div></div>`;
        grid.appendChild(c);
      }
      // who wins + race for the biggest results log
      results.filter((t) => t.winnerCol).sort((a, b) => b.body.length - a.body.length).slice(0, 1).forEach((t) => {
        const ws = winnerStats(t); if (!ws.list.length) return;
        const items = colorize(ws.list);
        const c1 = document.createElement('section'); c1.className = 'card fade-in';
        c1.innerHTML = `<div class="card-head"><div><h3>Who wins?</h3><div class="sub">${fmtNum(ws.seq.length)} results${t.dateCol ? ' · ' + dateSpan(t) : ''}</div></div></div><div class="card-body"></div>`;
        grid.appendChild(c1); donut($('.card-body', c1), items, { centerLabel: 'results', metric: 'Wins' });
        const contenders = items.filter((d) => !d.label.startsWith('Other') && d.label !== 'Draw').slice(0, 4);
        if (contenders.length && ws.seq.length >= 4) {
          const series = contenders.map((d) => { let acc = 0; return { name: d.label, color: d.color, values: ws.seq.map((k) => (acc += k === key(d.label) ? 1 : 0)) }; });
          const c2 = document.createElement('section'); c2.className = 'card fade-in';
          c2.innerHTML = `<div class="card-head"><div><h3>Wins race</h3><div class="sub">Total wins after each match — the line that climbs fastest is winning most</div></div></div><div class="card-body"></div>`;
          grid.appendChild(c2);
          lines($('.card-body', c2), ws.seq.map((_, i) => i + 1), series, { xLabel: (x) => `#${x}`, tipLabel: (x) => `After match #${x}`, title: 'Cumulative wins' });
        }
      });
      // player & medal leaderboards
      live.filter((t) => t.chartable && /^(players|medals)$/.test(t.section)).slice(0, 4).forEach((t) => {
        const c = document.createElement('section'); c.className = 'card fade-in';
        c.innerHTML = `<div class="card-head"><div><h3>${esc(t.name)}</h3><div class="sub">${t.body.length} entries · choose what to compare</div></div></div><div class="card-body"></div>`;
        grid.appendChild(c); boardChart($('.card-body', c), t);
      });
    }

    function bracketCard(t) {
      const c = document.createElement('section'); c.className = 'card fade-in'; c.id = `t-${t.idx}`;
      c.innerHTML = `<div class="card-head"><div><h3>National-team cup</h3><div class="sub">Semi-finals and final · sheet range ${esc(t.ref)}</div></div></div><div class="card-body">${bracketHTML(parseCup(t))}</div>`;
      return c;
    }
    function squadCard(t) {
      const c = document.createElement('section'); c.className = 'card fade-in'; c.id = `t-${t.idx}`;
      c.innerHTML = `<div class="card-head"><div><h3>Squads</h3><div class="sub">Every player with position, FIFA rating and goals · sorted by position</div></div><span class="spacer"></span><div class="seg"><button class="on" data-v="sq">By team</button><button data-v="tb">Table</button></div></div><div class="card-body sq-body">${squadsHTML(t)}</div>`;
      $('.seg', c).addEventListener('click', (e) => {
        const b = e.target.closest('button'); if (!b) return;
        $$('.seg button', c).forEach((x) => x.classList.toggle('on', x === b));
        const bd = $('.sq-body', c); bd.innerHTML = '';
        if (b.dataset.v === 'sq') bd.innerHTML = squadsHTML(t); else { bd.className = 'sq-body'; tableView(bd, t, {}); }
      });
      return c;
    }

    function renderMatches(body) {
      redraws = []; body.innerHTML = '';
      if (s.seasonView && results[0]) {
        const t = results[0];
        const tools = document.createElement('div'); tools.className = 'tbl-tools'; tools.style.marginBottom = '14px';
        tools.innerHTML = '<div class="seg"><button class="on" data-m="season">Season by season</button><button data-m="list">One list of all matches</button></div>';
        const holder = document.createElement('div');
        body.append(tools, holder);
        const show = (m) => { holder.innerHTML = ''; redraws = []; $$('button', tools).forEach((b) => b.classList.toggle('on', b.dataset.m === m)); if (m === 'season') seasonView(holder, s, t); else results.forEach((x) => holder.appendChild(tableCard(x))); };
        tools.addEventListener('click', (e) => { const b = e.target.closest('[data-m]'); if (b) show(b.dataset.m); });
        show('season');
        return;
      }
      results.forEach((t) => body.appendChild(tableCard(t)));
    }

    function renderAll(body, focusIdx) {
      redraws = []; body.innerHTML = '';
      let showEmpty = focusIdx != null && empties.some((t) => t.idx === focusIdx);
      const tools = document.createElement('div'); tools.className = 'tbl-tools'; tools.style.marginBottom = '14px';
      body.appendChild(tools);
      const holder = document.createElement('div'); body.appendChild(holder);
      const lazy = (det, build) => { let done = false; const go = () => { if (!done && det.open) { done = true; build(); } }; det.addEventListener('toggle', go); go(); };
      const tourLabel = (n) => n.replace(/^BAJRAMSKI TURNIR$/i, 'Bajram tournament').replace(/^TURNIR\s*/i, 'Tournament ');
      function draw() {
        redraws = []; holder.innerHTML = '';
        tools.innerHTML = `<button class="btn sm" data-x="open">Open all sections</button><button class="btn sm" data-x="close">Close all</button>` +
          (empties.length ? `<span class="spacer" style="flex:1"></span><label class="check"><input type="checkbox" ${showEmpty ? 'checked' : ''}> Show empty tables (${empties.length})</label>` : '');
        const pool = showEmpty ? s.tables : live;
        let openLeft = 2;
        SECTIONS.forEach(([id, title, text]) => {
          const ts = pool.filter((t) => t.section === id);
          if (!ts.length) return;
          const det = document.createElement('details'); det.className = 'sect'; det.dataset.sect = id;
          const containsFocus = focusIdx != null && ts.some((t) => t.idx === focusIdx);
          det.open = containsFocus || (focusIdx == null && openLeft-- > 0);
          det.innerHTML = `<summary><svg class="chev" viewBox="0 0 24 24"><path d="m9 6 6 6-6 6"/></svg><span class="sect-title">${esc(title)}</span><span class="sect-count">${ts.length}</span><span class="sect-text">${esc(text)}</span></summary><div class="sect-body"></div>`;
          holder.appendChild(det);
          const sb = $('.sect-body', det);
          const sub = (label, extra, items, openIt) => {
            const d = document.createElement('details'); d.className = 'sub-sect'; d.open = !!openIt;
            d.innerHTML = `<summary><svg class="chev" viewBox="0 0 24 24"><path d="m9 6 6 6-6 6"/></svg><b>${esc(label)}</b>${extra ? `<span class="muted">${extra}</span>` : ''}<span class="sect-count">${items.length} ${items.length === 1 ? 'table' : 'tables'}</span></summary><div class="grid"></div>`;
            sb.appendChild(d);
            lazy(d, () => items.forEach((t) => $('.grid', d).appendChild(t.bracket ? bracketCard(t) : tableCard(t))));
          };
          lazy(det, () => {
            if (id === 'season') {
              const nums = [...new Set(ts.map((t) => t.season))].sort((a, b) => a - b);
              const roleOrder = { table: 0, fixtures: 1, cup: 2, picks: 3 };
              nums.forEach((n, k) => {
                const items = ts.filter((t) => t.season === n).sort((a, b) => roleOrder[a.role] - roleOrder[b.role] || a.idx - b.idx);
                const champ = items.find((t) => t.role === 'table') && tableLeader(items.find((t) => t.role === 'table'));
                sub(`Season ${n}`, champ ? `🏆 ${esc(champ.name)}` : '', items, items.some((t) => t.idx === focusIdx) || (focusIdx == null && k === 0));
              });
            } else if (id === 'tournament') {
              const names = [...new Set(ts.map((t) => t.tournament))];
              const order = { Matches: 1, Standings: 0, Final: 2 };
              names.forEach((n, k) => {
                const items = ts.filter((t) => t.tournament === n).sort((a, b) => order[a.part] - order[b.part]);
                const w = tournamentWinner(items);
                sub(tourLabel(n), w ? `🏆 ${esc(w.name)}` : '', items, items.some((t) => t.idx === focusIdx) || (focusIdx == null && k === 0));
              });
            } else {
              const g = document.createElement('div'); g.className = 'grid'; sb.appendChild(g);
              ts.forEach((t) => g.appendChild(t.squad ? squadCard(t) : tableCard(t)));
            }
            if (focusIdx != null) { const el = $(`#t-${focusIdx}`, holder); if (el) { setTimeout(() => el.scrollIntoView({ block: 'start' }), 30); el.style.boxShadow = '0 0 0 2px var(--accent)'; } }
          });
        });
      }
      tools.addEventListener('click', (e) => {
        const b = e.target.closest('[data-x]'); if (!b) return;
        $$('details.sect', holder).forEach((d) => { d.open = b.dataset.x === 'open'; });
      });
      tools.addEventListener('change', (e) => { if (e.target.type === 'checkbox') { showEmpty = e.target.checked; focusIdx = null; draw(); } });
      draw();
    }

    const tabBody = $('#tabBody');
    const tabs = $('.tabs', main);
    const select = (tab, f) => {
      $$('button', tabs).forEach((b) => b.classList.toggle('on', b.dataset.tab === tab));
      if (tab === 'all') renderAll(tabBody, f); else if (tab === 'matches') renderMatches(tabBody); else renderHigh(tabBody);
    };
    tabs.addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) select(b.dataset.tab); });
    if (focus != null) {
      const ft = s.tables.find((t) => t.idx === focus);
      if (ft && ft.section === 'results') { select('matches'); setTimeout(() => { const el = $(`#t-${focus}`); if (el) el.scrollIntoView({ block: 'start' }); }, 30); }
      else select('all', focus);
    } else select('high');
  }

  /* =====================================================================
     Rocket League 2v2 — dedicated page built from the parsed match log (s.rl)
     ===================================================================== */
  const RL_TEAM_COLOR = { NGO: 'var(--series-1)', ABIH: 'var(--series-2)' };
  const RL_PLAYER_COLOR = { 'Džano': 'var(--series-1)', 'Ajdin': 'var(--series-3)', 'Benjo': 'var(--series-2)', 'Mirza': 'var(--series-4)' };
  const rlPts = (g, a, sv) => g * 2 + a * 1.5 + sv * 1.25;
  const fmt1 = (v) => (Math.round(v * 10) / 10).toLocaleString('en-US', { maximumFractionDigits: 1 });
  const fmt2 = (v) => (Math.round(v * 100) / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  function rlPrep(s) {
    const rl = s.rl; const T = rl.teams; const teams = Object.keys(T);
    const teamOf = {}; teams.forEach((t) => T[t].forEach((p) => { teamOf[p] = t; }));
    const players = teams.flatMap((t) => T[t]);
    const matches = []; let no = 0;
    rl.sessions.forEach((ss) => ss.matches.forEach((m) => {
      no++;
      const [a, b] = m.s; const w = a > b ? teams[0] : teams[1];
      matches.push({ ...m, no, session: ss.n, w, margin: Math.abs(a - b), total: a + b });
    }));
    const P = {};
    players.forEach((p) => { P[p] = { name: p, team: teamOf[p], mate: T[teamOf[p]].find((x) => x !== p), gp: 0, g: 0, a: 0, s: 0, wins: 0, mvp: 0, dist: [0, 0, 0, 0], best: null, perSession: [] }; });
    matches.forEach((m) => players.forEach((p) => {
      const v = m.p[p]; if (!v) return;
      const x = P[p]; x.gp++; x.g += v[0]; x.a += v[1]; x.s += v[2]; if (m.w === x.team) x.wins++;
      x.dist[v[0] === 0 ? 0 : v[0] <= 2 ? 1 : v[0] === 3 ? 2 : 3]++;
      const pts = rlPts(...v);
      if (!x.best || pts > x.best.pts) x.best = { pts, m, v };
    }));
    const sessions = rl.sessions.map((ss) => {
      const ms = matches.filter((m) => m.session === ss.n);
      const wins = Object.fromEntries(teams.map((t) => [t, ms.filter((m) => m.w === t).length]));
      const goals = Object.fromEntries(teams.map((t, i) => [t, ms.reduce((a, m) => a + m.s[i], 0)]));
      const pl = Object.fromEntries(players.map((p) => {
        const z = [0, 0, 0]; ms.forEach((m) => { const v = m.p[p]; if (v) { z[0] += v[0]; z[1] += v[1]; z[2] += v[2]; } });
        return [p, { g: z[0], a: z[1], s: z[2], pts: rlPts(...z), gp: ms.filter((m) => m.p[p]).length }];
      }));
      const winner = wins[teams[0]] > wins[teams[1]] ? teams[0] : wins[teams[1]] > wins[teams[0]] ? teams[1] : null;
      const dates = [...new Set(ms.map((m) => m.d))];
      return { n: ss.n, mvp: ss.mvp, matches: ms, wins, goals, pl, winner, dates, ot: ms.filter((m) => m.ot).length };
    });
    sessions.forEach((ss) => { players.forEach((p) => P[p].perSession.push(ss.pl[p].pts)); if (P[ss.mvp]) P[ss.mvp].mvp++; });
    players.forEach((p) => { const x = P[p]; x.pts = rlPts(x.g, x.a, x.s); });
    const team = Object.fromEntries(teams.map((t, i) => [t, {
      name: t, players: T[t], wins: matches.filter((m) => m.w === t).length,
      otWins: matches.filter((m) => m.w === t && m.ot).length,
      goals: matches.reduce((a, m) => a + m.s[i], 0), conceded: matches.reduce((a, m) => a + m.s[1 - i], 0),
      assists: T[t].reduce((a, p) => a + P[p].a, 0), saves: T[t].reduce((a, p) => a + P[p].s, 0),
      sessions: sessions.filter((x) => x.winner === t).length,
    }]));
    let best = { t: null, n: 0 }, cur = { t: null, n: 0 };
    matches.forEach((m) => { cur = cur.t === m.w ? { ...cur, n: cur.n + 1, to: m } : { t: m.w, n: 1, from: m, to: m }; if (cur.n > best.n) best = { ...cur }; });
    return { teams, T, teamOf, players, matches, P, sessions, team, streak: best };
  }

  function rlMatchHTML(R, m) {
    const [a, b] = m.s, [t1, t2] = R.teams;
    const aw = a > b, bw = b > a;
    const chips = (t) => R.T[t].map((p) => {
      const v = m.p[p] || [0, 0, 0];
      return `<span class="rl-chip" title="${esc(p)}: ${v[0]} goals, ${v[1]} assists, ${v[2]} saves"><b>${esc(p)}</b>${v[0]}<i>G</i>${v[1]}<i>A</i>${v[2]}<i>S</i></span>`;
    }).join('');
    return `<div class="rl-match">
      <span class="rl-no">#${m.no}</span>
      <span class="mt"><span class="tm home${aw ? ' won' : ''}">${t1}</span><span class="board"><span class="sc${aw ? ' w' : ''}">${a}</span><span class="dash">–</span><span class="sc${bw ? ' w' : ''}">${b}</span></span><span class="tm away${bw ? ' won' : ''}">${t2}</span></span>
      <span class="rl-ot">${m.ot ? '<span class="badge-ot" title="Level after regular time, decided by a golden goal in overtime">OT</span>' : ''}</span>
      <span class="rl-chips"><span class="rl-side">${chips(t1)}</span><span class="rl-side">${chips(t2)}</span></span>
    </div>`;
  }

  function viewRL(main, s, focus) {
    const cat = CAT_META[s.category];
    const R = rlPrep(s);
    const [t1, t2] = R.teams;
    const A = R.team[t1], B = R.team[t2];
    const first = R.matches[0].d, last = R.matches[R.matches.length - 1].d;
    const roster = (t) => `<div class="roster"><b style="color:${RL_TEAM_COLOR[t]}">${t}</b>${R.T[t].map((p) => `<span>${esc(p)}</span>`).join('')}</div>`;
    main.innerHTML = `
      <div class="page-head fade-in"><div>
        <div class="eyebrow"><a href="#/">Overview</a> <span>/</span> <span style="color:${cat.color}">${esc(s.category)}</span></div>
        <h1>Rocket League 2v2</h1>
        <div class="chips" style="margin-top:12px">
          <span class="chip">${ICON.trophy}${fmtNum(R.matches.length)} matches</span>
          <span class="chip">${ICON.cal}${fmtDate(first)} – ${fmtDate(last)}</span>
          <span class="chip">${ICON.rows}${R.sessions.length} sessions</span>
          <span class="chip">${ICON.table}4 players · 2 teams</span>
        </div>
      </div></div>
      <section class="card about fade-in">
        <div class="about-icon" style="background:${cat.color}"><svg viewBox="0 0 24 24">${cat.icon}</svg></div>
        <div class="about-body">
          <h3>About this sheet</h3>
          <p>The 2020 Rocket League 2v2 season between two fixed teams. Games were played in ${R.sessions.length} numbered <b>sessions</b> (an evening of matches, sometimes continued over a few days), from ${fmtDate(first)} to ${fmtDate(last)}. For every match the sheet records the score and each player’s goals, assists and saves, and each session names its MVP.</p>
          <div class="rosters">${roster(t1)}${roster(t2)}</div>
          <details class="howto"><summary>How to read these statistics</summary><ul>
            <li><b>G / A / S</b> = goals, assists and saves of a player in one match.</li>
            <li><b>OT</b> marks a match that was level after regular time and was decided by a golden goal in overtime (written as “2(1)” in the sheet). The score shown includes that goal.</li>
            <li><b>Rating points</b> use the sheet’s own formula: goal = 2, assist = 1.5, save = 1.25. They turn a player’s whole contribution into one number.</li>
            <li><b>MVP</b> is the most valuable player of a session, as chosen in the sheet.</li>
            <li>A team <b>wins a session</b> when it wins more of that session’s matches.</li>
            <li>Everything on this page is calculated from the ${R.matches.length} individual matches, so the numbers always add up. The sheet’s own hand-kept totals are under “Sheet tables”.</li>
          </ul></details>
        </div>
      </section>
      <div class="tabs" role="tablist">
        <button class="on" data-tab="high">Overview</button>
        <button data-tab="sessions">Sessions<span class="n">${R.sessions.length}</span></button>
        <button data-tab="players">Players<span class="n">4</span></button>
        <button data-tab="matches">Matches<span class="n">${R.matches.length}</span></button>
        <button data-tab="sheet">Sheet tables<span class="n">${s.tables.length}</span></button>
      </div>
      <div id="tabBody"></div>`;

    /* ---------- overview ---------- */
    function renderHigh(body) {
      redraws = []; body.innerHTML = '';
      const cmp = (label, a, b, tipText) => {
        const tot = a + b || 1;
        return `<div class="cmp" title="${esc(tipText || label)}"><span class="cv${a > b ? ' lead' : ''}">${fmtNum(a)}</span><div class="cmp-mid"><div class="cmp-label">${esc(label)}</div><div class="cmp-bar"><span style="width:${a / tot * 100}%;background:${RL_TEAM_COLOR[t1]}"></span><span style="width:${b / tot * 100}%;background:${RL_TEAM_COLOR[t2]}"></span></div></div><span class="cv${b > a ? ' lead' : ''}">${fmtNum(b)}</span></div>`;
      };
      const team = (t, side) => `<div class="h2h-team ${side}"><div class="h2h-name">${t}</div><div class="h2h-roster">${R.T[t].map((p) => `<span>${esc(p)}</span>`).join('')}</div><div class="h2h-big" style="color:${RL_TEAM_COLOR[t]}">${R.team[t].wins}<small>wins</small></div></div>`;
      const h = document.createElement('section'); h.className = 'card h2h fade-in';
      h.innerHTML = `<div class="card-head"><div><h3>Head to head</h3><div class="sub">${R.matches.length} matches · ${R.sessions.length} sessions</div></div></div>
        <div class="card-body"><div class="h2h-top">${team(t1, 'left')}<div class="h2h-vs"><span>vs</span><small>${Math.round(A.wins / R.matches.length * 100)}% – ${Math.round(B.wins / R.matches.length * 100)}%</small></div>${team(t2, 'right')}</div>
        <div class="cmps">${cmp('Match wins', A.wins, B.wins)}${cmp('Sessions won', A.sessions, B.sessions, 'Sessions in which the team won more matches')}${cmp('Overtime wins', A.otWins, B.otWins)}${cmp('Goals scored', A.goals, B.goals)}${cmp('Assists', A.assists, B.assists)}${cmp('Saves', A.saves, B.saves)}</div></div>`;
      body.appendChild(h);

      const goals = R.matches.reduce((a, m) => a + m.total, 0);
      const big = R.matches.slice().sort((a, b) => b.margin - a.margin || b.total - a.total)[0];
      const high = R.matches.slice().sort((a, b) => b.total - a.total)[0];
      const line = (m) => { const [a, b] = m.s; return a >= b ? `${t1} ${a}–${b} ${t2}` : `${t2} ${b}–${a} ${t1}`; };
      const mvpTop = R.players.slice().sort((a, b) => R.P[b].mvp - R.P[a].mvp)[0];
      const bestGame = R.players.map((p) => ({ p, ...R.P[p].best })).sort((a, b) => b.pts - a.pts)[0];
      const shut = R.matches.filter((m) => m.s.includes(0)).length;
      const facts = [
        ['Matches played', fmtNum(R.matches.length), `${fmtNum(goals)} goals in total`],
        ['Goals per match', fmt1(goals / R.matches.length), 'both teams together'],
        ['Overtime matches', fmtNum(R.matches.filter((m) => m.ot).length), `${t1} won ${A.otWins}, ${t2} won ${B.otWins}`],
        ['Biggest win', `${Math.max(...big.s)}–${Math.min(...big.s)}`, `${line(big)} · ${fmtDate(big.d)}`],
        ['Most goals in one match', fmtNum(high.total), `${line(high)} · ${fmtDate(high.d)}`],
        ['Longest winning streak', `${R.streak.n} in a row`, `${R.streak.t} · matches #${R.streak.from.no}–#${R.streak.to.no}`],
        ['Most session MVPs', mvpTop, `${R.P[mvpTop].mvp} of ${R.sessions.length} sessions`],
        ['Best single game', `${fmt1(bestGame.pts)} pts`, `${bestGame.p}: ${bestGame.v[0]} G, ${bestGame.v[1]} A, ${bestGame.v[2]} S · match #${bestGame.m.no}`],
        ['Clean sheets', fmtNum(shut), 'matches where one team did not score'],
      ];
      const ht = document.createElement('div'); ht.className = 'section-title'; ht.innerHTML = '<h2>Key facts</h2><span>calculated from every match</span>'; body.appendChild(ht);
      const fg = document.createElement('div'); fg.className = 'grid facts'; body.appendChild(fg);
      fg.innerHTML = facts.map(([l, v, hnt]) => `<div class="card fact"><div class="label">${esc(l)}</div><div class="value">${esc(v)}</div><div class="hint">${esc(hnt)}</div></div>`).join('');

      const grid = document.createElement('div'); grid.className = 'grid cols-2'; grid.style.marginTop = '16px'; body.appendChild(grid);
      const card = (title, sub) => { const c = document.createElement('section'); c.className = 'card fade-in'; c.innerHTML = `<div class="card-head"><div><h3>${title}</h3><div class="sub">${sub}</div></div></div><div class="card-body"></div>`; grid.appendChild(c); return $('.card-body', c); };
      const race = R.teams.map((t) => { let acc = 0; return { name: t, color: RL_TEAM_COLOR[t], values: R.matches.map((m) => (acc += m.w === t ? 1 : 0)) }; });
      lines(card('Wins race', 'Total wins after each match — the higher line is ahead'), R.matches.map((m) => m.no), race,
        { xLabel: (x) => `#${x}`, tipLabel: (x, i) => `After match #${x} · ${fmtDate(R.matches[i].d)} · session ${R.matches[i].session}`, title: 'Cumulative wins' });
      columns(card('Wins per session', 'Matches won by each team in each session — hover a column for details'), R.sessions.map((x) => `#${x.n}`),
        R.teams.map((t) => ({ name: t, color: RL_TEAM_COLOR[t], values: R.sessions.map((x) => x.wins[t]) })),
        { height: 240, tipLabel: (l) => { const x = R.sessions.find((q) => `#${q.n}` === l); return `Session ${l} · ${x.dates.length > 1 ? `${fmtDate(x.dates[0])} – ${fmtDate(x.dates[x.dates.length - 1])}` : fmtDate(x.dates[0])} · MVP ${x.mvp}`; } });
      const lb = card('Player leaderboard', 'Choose what to compare');
      const metrics = [
        ['Rating points', (x) => x.pts], ['Goals', (x) => x.g], ['Assists', (x) => x.a], ['Saves', (x) => x.s],
        ['Goals per match', (x) => +(x.g / x.gp).toFixed(2)], ['Rating points per match', (x) => +(x.pts / x.gp).toFixed(2)], ['Session MVPs', (x) => x.mvp],
      ];
      lb.innerHTML = `<div class="tbl-tools"><label class="muted" style="font-size:12.5px">Metric</label><select class="select">${metrics.map((m, i) => `<option value="${i}">${m[0]}</option>`).join('')}</select></div><div style="margin-top:12px"></div>`;
      const lbDraw = () => {
        const holder = lb.lastElementChild; holder.innerHTML = ''; const [name, f] = metrics[+$('select', lb).value];
        hBar(holder, R.players.map((p) => ({ label: p, value: f(R.P[p]), color: RL_PLAYER_COLOR[p], sub: `Team ${R.P[p].team}` })).sort((a, b) => b.value - a.value), { metric: name });
      };
      $('select', lb).addEventListener('change', lbDraw); lbDraw();
      const dist = card('How many goals per match?', 'Share of each player’s matches with 0, 1–2, 3 or 4+ goals — hover for counts');
      const bands = ['0 goals', '1–2 goals', '3 goals', '4+ goals'];
      const bandColor = ['#c6dbef', '#6baed6', '#2171b5', '#08306b'];
      dist.innerHTML = `<div class="rl-dist">${R.players.map((p) => { const x = R.P[p]; return `<div class="rl-dist-row"><span class="rl-dist-name">${esc(p)}</span><div class="rl-dist-bar">${x.dist.map((v, i) => v ? `<span style="width:${v / x.gp * 100}%;background:${bandColor[i]};color:${i < 1 ? '#08306b' : '#fff'}" title="${esc(p)}: ${v} matches with ${bands[i]} (${Math.round(v / x.gp * 100)}%)">${v / x.gp > 0.08 ? v : ''}</span>` : '').join('')}</div></div>`; }).join('')}</div>
        <div class="legend" style="margin-top:12px">${bands.map((b, i) => `<span style="display:inline-flex;gap:6px;align-items:center"><span class="sw" style="background:${bandColor[i]}"></span>${b}</span>`).join('')}</div>`;
    }

    /* ---------- sessions ---------- */
    function sessionBody(x) {
      const rows = R.players.map((p) => ({ p, ...x.pl[p] })).sort((a, b) => b.pts - a.pts);
      return `<div class="rl-sess-grid">
        <div><div class="bk-title">Players in this session</div>
          <table class="data mini"><thead><tr><th>Player</th><th class="num" title="Goals">G</th><th class="num" title="Assists">A</th><th class="num" title="Saves">S</th><th class="num" title="Rating points: goal 2, assist 1.5, save 1.25">Points</th><th class="num" title="Rating points per match">Per match</th></tr></thead><tbody>
          ${rows.map((r) => `<tr><td><span class="sw" style="background:${RL_PLAYER_COLOR[r.p]}"></span> <b>${esc(r.p)}</b> <span class="muted">${R.teamOf[r.p]}</span>${r.p === x.mvp ? ' <span class="mvp" title="Session MVP from the sheet">MVP</span>' : ''}</td><td class="num">${r.g}</td><td class="num">${r.a}</td><td class="num">${r.s}</td><td class="num"><b>${fmt1(r.pts)}</b></td><td class="num">${fmt2(r.pts / (r.gp || 1))}</td></tr>`).join('')}
          </tbody></table></div>
        <div><div class="bk-title">Matches</div>${x.matches.map((m) => rlMatchHTML(R, m)).join('')}</div>
      </div>`;
    }
    function renderSessions(body) {
      redraws = []; body.innerHTML = '';
      let newest = false;
      const bar = document.createElement('div'); bar.className = 'grp-bar'; bar.style.padding = '0 0 12px';
      bar.innerHTML = `<span class="muted">${R.sessions.length} sessions · click one to see its players and matches</span><span class="spacer"></span><div class="seg"><button data-o="old" class="on">First session first</button><button data-o="new">Latest first</button></div>`;
      const list = document.createElement('div'); body.append(bar, list);
      const draw = () => {
        const order = newest ? R.sessions.slice().reverse() : R.sessions;
        list.innerHTML = order.map((x) => {
          const when = x.dates.length > 1 ? `${fmtDate(x.dates[0])} – ${fmtDate(x.dates[x.dates.length - 1])}` : fmtDate(x.dates[0]);
          const res = x.winner ? `<b style="color:${RL_TEAM_COLOR[x.winner]}">${x.winner}</b> won ${Math.max(x.wins[t1], x.wins[t2])}–${Math.min(x.wins[t1], x.wins[t2])}` : `<b>Tied</b> ${x.wins[t1]}–${x.wins[t2]}`;
          return `<details class="sub-sect rl-sess" data-n="${x.n}"><summary><svg class="chev" viewBox="0 0 24 24"><path d="m9 6 6 6-6 6"/></svg>
            <b>Session ${x.n}</b><span class="muted">${when}</span>
            <span class="rl-sess-res">${res} <span class="muted">in matches · goals ${x.goals[t1]}–${x.goals[t2]}</span></span>
            ${x.ot ? `<span class="badge-ot" title="Matches decided in overtime">${x.ot} OT</span>` : ''}
            <span class="spacer" style="flex:1"></span>
            <span class="rl-split" title="${t1} ${x.wins[t1]} – ${x.wins[t2]} ${t2}"><span style="flex:${x.wins[t1] || 0.001};background:${RL_TEAM_COLOR[t1]}"></span><span style="flex:${x.wins[t2] || 0.001};background:${RL_TEAM_COLOR[t2]}"></span></span>
            <span class="sect-count">${x.matches.length} matches</span>
            <span class="mvp" title="Session MVP">MVP ${esc(x.mvp)}</span>
          </summary><div class="rl-sess-body"></div></details>`;
        }).join('');
        $$('details', list).forEach((d) => d.addEventListener('toggle', () => { const b = $('.rl-sess-body', d); if (d.open && !b.innerHTML) b.innerHTML = sessionBody(R.sessions.find((x) => x.n === +d.dataset.n)); }));
      };
      bar.addEventListener('click', (e) => { const b = e.target.closest('[data-o]'); if (!b) return; newest = b.dataset.o === 'new'; $$('[data-o]', bar).forEach((x) => x.classList.toggle('on', x === b)); draw(); });
      draw();
    }

    /* ---------- players ---------- */
    function renderPlayers(body) {
      redraws = []; body.innerHTML = '';
      const cols = [
        ['Player', (x) => x.name, 'text'], ['Team', (x) => x.team, 'text'], ['Matches', (x) => x.gp], ['Wins', (x) => x.wins], ['Win %', (x) => Math.round(x.wins / x.gp * 100)],
        ['Goals', (x) => x.g], ['Assists', (x) => x.a], ['Saves', (x) => x.s], ['Points', (x) => x.pts],
        ['Goals / match', (x) => x.g / x.gp], ['Assists / match', (x) => x.a / x.gp], ['Saves / match', (x) => x.s / x.gp], ['Points / match', (x) => x.pts / x.gp], ['MVPs', (x) => x.mvp],
      ];
      const st = { sort: 8, dir: -1 };
      const tc = document.createElement('section'); tc.className = 'card fade-in';
      tc.innerHTML = '<div class="card-head"><div><h3>Compare players</h3><div class="sub">Click a column to sort · the best value in each column is green</div></div></div><div class="tbl-wrap"></div>';
      body.appendChild(tc);
      const drawT = () => {
        const list = R.players.map((p) => R.P[p]).sort((a, b) => { const f = cols[st.sort][1], x = f(a), y = f(b); return (typeof x === 'number' ? x - y : String(x).localeCompare(y)) * st.dir; });
        const best = cols.map((c) => { if (c[2] === 'text') return null; const vs = R.players.map((p) => c[1](R.P[p])); return Math.min(...vs) === Math.max(...vs) ? null : Math.max(...vs); });
        const show = (c, v) => c[2] === 'text' ? esc(v) : Number.isInteger(v) ? fmtNum(v) : fmt2(v);
        $('.tbl-wrap', tc).innerHTML = `<table class="data"><thead><tr>${cols.map((c, i) => `<th class="${c[2] === 'text' ? '' : 'num'} ${st.sort === i ? 'sorted' : ''}" data-i="${i}">${c[0]}<span class="arr">${st.sort === i ? (st.dir > 0 ? '▲' : '▼') : '↕'}</span></th>`).join('')}</tr></thead><tbody>
          ${list.map((x) => `<tr>${cols.map((c, i) => { const v = c[1](x); return `<td class="${c[2] === 'text' ? '' : 'num'}">${i === 0 ? `<span class="sw" style="background:${RL_PLAYER_COLOR[x.name]}"></span> <b>${esc(v)}</b>` : best[i] != null && v === best[i] ? `<span class="best">${show(c, v)}</span>` : show(c, v)}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
      };
      tc.addEventListener('click', (e) => { const th = e.target.closest('th[data-i]'); if (!th) return; const i = +th.dataset.i; if (st.sort === i) st.dir *= -1; else { st.sort = i; st.dir = cols[i][2] === 'text' ? 1 : -1; } drawT(); });
      drawT();

      const g = document.createElement('div'); g.className = 'grid cols-2'; g.style.marginTop = '16px'; body.appendChild(g);
      R.players.forEach((p) => {
        const x = R.P[p];
        const c = document.createElement('section'); c.className = 'card fade-in rl-player';
        const stat = (l, v, h) => `<div class="rl-stat"><div class="v">${v}</div><div class="l">${l}</div>${h ? `<div class="h">${h}</div>` : ''}</div>`;
        const teamGoals = R.team[x.team].goals;
        c.innerHTML = `<div class="card-head"><div class="rl-avatar" style="background:${RL_PLAYER_COLOR[p]}">${esc(p[0])}</div><div><h3>${esc(p)}</h3><div class="sub">Team ${x.team} · plays with ${esc(x.mate)}</div></div><span class="spacer"></span>${x.mvp ? `<span class="mvp">${x.mvp}× MVP</span>` : ''}</div>
          <div class="card-body">
            <div class="rl-stats">${stat('Goals', fmtNum(x.g), `${fmt2(x.g / x.gp)} per match`)}${stat('Assists', fmtNum(x.a), `${fmt2(x.a / x.gp)} per match`)}${stat('Saves', fmtNum(x.s), `${fmt2(x.s / x.gp)} per match`)}${stat('Rating points', fmt1(x.pts), `${fmt2(x.pts / x.gp)} per match`)}</div>
            <div class="rl-lines">
              <div><span class="muted">Share of ${x.team}’s goals</span><b>${Math.round(x.g / teamGoals * 100)}%</b></div>
              <div><span class="muted">Involved in ${x.team}’s goals (scored or assisted)</span><b>${Math.round((x.g + x.a) / teamGoals * 100)}%</b></div>
              <div><span class="muted">Matches won</span><b>${x.wins} of ${x.gp} (${Math.round(x.wins / x.gp * 100)}%)</b></div>
              <div><span class="muted">Best game</span><b>${x.best.v[0]} G, ${x.best.v[1]} A, ${x.best.v[2]} S — match #${x.best.m.no}, ${fmtDate(x.best.m.d)}</b></div>
              <div><span class="muted">Hat-tricks (3+ goals in a match)</span><b>${x.dist[2] + x.dist[3]}</b></div>
            </div>
            <div class="bk-title" style="margin-top:14px">Rating points per session (#1 – #${R.sessions.length}) · hover for values</div>
            <div class="rl-spark" title="${x.perSession.map((v, i) => `Session ${i + 1}: ${fmt1(v)}`).join('\n')}">${sparkline(x.perSession, RL_PLAYER_COLOR[p])}</div>
          </div>`;
        g.appendChild(c);
      });
    }

    /* ---------- matches ---------- */
    function renderMatches(body) {
      redraws = []; body.innerHTML = '';
      const st = { q: '', f: 'all', newest: false, open: new Set() };
      const bar = document.createElement('div'); bar.className = 'tbl-tools'; bar.style.marginBottom = '12px';
      bar.innerHTML = `<div class="seg"><button data-f="all" class="on">All</button><button data-f="${t1}">${t1} wins</button><button data-f="${t2}">${t2} wins</button><button data-f="ot">Overtime</button><button data-f="big">Won by 4+</button></div>
        <input class="input" type="search" placeholder="Filter: player, date, score…" aria-label="Filter matches">
        <span class="spacer" style="flex:1"></span>
        <div class="seg"><button data-o="old" class="on">Oldest first</button><button data-o="new">Newest first</button></div>
        <button class="btn sm" data-a="open">Expand all</button><button class="btn sm" data-a="close">Collapse all</button>`;
      const list = document.createElement('div'); const foot = document.createElement('div'); foot.className = 'muted'; foot.style.cssText = 'font-size:12.5px;margin-top:10px';
      body.append(bar, list, foot);
      const pass = (m) => {
        if (st.f === 'ot' && !m.ot) return false; if (st.f === 'big' && m.margin < 4) return false; if ((st.f === t1 || st.f === t2) && m.w !== st.f) return false;
        if (!st.q) return true;
        const txt = `#${m.no} ${fmtDate(m.d)} ${m.s[0]}-${m.s[1]} ${m.s[0]}–${m.s[1]} ${m.w} session ${m.session} ${Object.entries(m.p).filter(([, v]) => v[0] > 0).map(([p]) => p).join(' ')}`.toLowerCase();
        return txt.includes(st.q.toLowerCase());
      };
      const filtering = () => st.f !== 'all' || !!st.q;
      const draw = () => {
        let shown = 0;
        const order = st.newest ? R.sessions.slice().reverse() : R.sessions;
        list.innerHTML = order.map((x) => {
          let ms = x.matches.filter(pass); if (!ms.length) return '';
          if (st.newest) ms = ms.slice().reverse();
          shown += ms.length;
          const open = filtering() || st.open.has(x.n);
          const w1 = ms.filter((m) => m.w === t1).length, w2 = ms.length - w1;
          return `<div class="rl-group${open ? ' open' : ''}"><button class="rl-group-head" data-n="${x.n}" aria-expanded="${open}"><svg class="chev" viewBox="0 0 24 24"><path d="m9 6 6 6-6 6"/></svg><b>Session ${x.n}</b><span class="muted">${x.dates.map((d) => fmtDate(d)).join(', ')}</span><span class="spacer" style="flex:1"></span><span class="pill" title="${t1} wins"><span class="sw" style="background:${RL_TEAM_COLOR[t1]}"></span>${t1}<b>${w1}</b></span><span class="pill" title="${t2} wins"><span class="sw" style="background:${RL_TEAM_COLOR[t2]}"></span>${t2}<b>${w2}</b></span><span class="sect-count">${ms.length} ${ms.length === 1 ? 'match' : 'matches'}</span></button>
            ${open ? `<div class="rl-group-body">${ms.map((m, i) => (i === 0 || ms[i - 1].d !== m.d ? `<div class="rl-day">${fmtDate(m.d)} <span class="muted">${WEEKDAYS[new Date(m.d + 'T12:00').getDay()]}</span></div>` : '') + rlMatchHTML(R, m)).join('')}</div>` : ''}</div>`;
        }).join('') || '<div class="card empty">No matches match this filter.</div>';
        foot.textContent = `${shown} of ${R.matches.length} matches shown · G = goals, A = assists, S = saves · the winner’s score is green`;
      };
      bar.addEventListener('click', (e) => {
        const b = e.target.closest('button'); if (!b) return;
        if (b.dataset.f) { st.f = b.dataset.f; $$('[data-f]', bar).forEach((x) => x.classList.toggle('on', x === b)); }
        if (b.dataset.o) { st.newest = b.dataset.o === 'new'; $$('[data-o]', bar).forEach((x) => x.classList.toggle('on', x === b)); }
        if (b.dataset.a === 'open') R.sessions.forEach((x) => st.open.add(x.n));
        if (b.dataset.a === 'close') st.open.clear();
        draw();
      });
      $('input', bar).addEventListener('input', (e) => { st.q = e.target.value.trim(); draw(); });
      list.addEventListener('click', (e) => { const hd = e.target.closest('.rl-group-head'); if (!hd) return; const n = +hd.dataset.n; st.open.has(n) ? st.open.delete(n) : st.open.add(n); draw(); });
      draw();
    }

    function renderSheet(body) {
      redraws = [];
      body.innerHTML = '<div class="tbl-note" style="margin:0 0 14px">These are the tables exactly as they are kept in the spreadsheet. In them, “P” = wins in regular time, “O” = wins in overtime, “I” = losses, “ODB” = saves, and “GR” = goal difference. A few hand-kept totals differ slightly from the sum of the individual matches (for example Benjo has 294 goals in the sheet’s total but 296 in the matches); the other tabs always use the match-by-match numbers.</div>';
      const g = document.createElement('div'); g.className = 'grid'; body.appendChild(g);
      s.tables.forEach((t) => g.appendChild(tableCard(t)));
    }

    const tabBody = $('#tabBody'); const tabs = $('.tabs', main);
    const views = { high: renderHigh, sessions: renderSessions, players: renderPlayers, matches: renderMatches, sheet: renderSheet };
    const select = (tab) => { $$('button', tabs).forEach((b) => b.classList.toggle('on', b.dataset.tab === tab)); views[tab](tabBody); };
    tabs.addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) select(b.dataset.tab); });
    select(focus != null ? 'sheet' : 'high');
    if (focus != null) setTimeout(() => { const el = $(`#t-${focus}`); if (el) el.scrollIntoView({ block: 'start' }); }, 30);
  }

  function viewSearch(main, q) {
    const ql = q.toLowerCase();
    const groups = [];
    let total = 0;
    DATA.sheets.forEach((s) => s.tables.forEach((t) => {
      const hits = t.body.filter((r) => r.some((v) => v != null && plain(v).toLowerCase().includes(ql)));
      if (hits.length) { groups.push({ s, t, hits }); total += hits.length; }
    }));
    const sheetsHit = new Set(groups.map((g) => g.s.id)).size;
    main.innerHTML = `<div class="page-head fade-in"><div><div class="eyebrow">Search</div><h1>“${esc(q)}”</h1><p>${fmtNum(total)} matching rows in ${groups.length} tables across ${sheetsHit} sheets.</p></div></div><div id="res" class="grid"></div>`;
    const res = $('#res');
    if (!groups.length) { res.innerHTML = '<div class="card empty">Nothing found. Try a shorter name, a team (e.g. “M5”) or a year (e.g. “2015”).</div>'; return; }
    // per-sheet summary chart
    const perSheet = {}; groups.forEach((g) => perSheet[g.s.id] = (perSheet[g.s.id] || 0) + g.hits.length);
    if (Object.keys(perSheet).length > 1) {
      const c = document.createElement('section'); c.className = 'card';
      c.innerHTML = '<div class="card-head"><div><h3>Where it appears</h3><div class="sub">Matching rows per sheet</div></div></div><div class="card-body"></div>';
      res.appendChild(c);
      hBar($('.card-body', c), Object.entries(perSheet).sort((a, b) => b[1] - a[1]).map(([id, v]) => { const s = sheetById(id); return { label: s.name, value: v, color: CAT_META[s.category].color }; }), { metric: 'Matching rows' });
    }
    groups.sort((a, b) => b.hits.length - a.hits.length).slice(0, 40).forEach(({ s, t, hits }) => {
      const sub = { ...t, rows: hits, body: hits };
      const card = document.createElement('section'); card.className = 'card';
      card.innerHTML = `<div class="card-head"><div><h3><span class="sw" style="background:${CAT_META[s.category].color}"></span> ${esc(s.name)} · ${esc(t.name)}</h3><div class="sub">${hits.length} matching ${hits.length === 1 ? 'row' : 'rows'}</div></div><span class="spacer"></span><a class="btn sm" href="#/game/${s.id}/${t.idx}">Open table →</a></div>`;
      res.appendChild(card);
      tableView(card, sub, { q, pageSize: 10 });
    });
  }

  /* ---------------- router ---------------- */
  function route() {
    const main = $('#main');
    redraws = []; hideTip();
    const h = decodeURIComponent(location.hash.replace(/^#\/?/, ''));
    const [kind, a, b] = h.split('/');
    if (kind === 'game' && sheetById(a)) {
      const s = sheetById(a); setActive(s.id); document.title = `${s.name} · Game Stats Hub`;
      (s.rl ? viewRL : isSoccer(s) ? viewSoccer : viewGame)(main, s, b != null && b !== '' ? +b : null);
    } else if (kind === 'search' && a) {
      setActive(null); document.title = `Search: ${a} · Game Stats Hub`;
      if ($('#globalSearch').value !== a) $('#globalSearch').value = a;
      viewSearch(main, a);
    } else {
      setActive('home'); document.title = 'Game Stats Hub';
      viewHome(main);
    }
    if (kind !== 'search') window.scrollTo(0, 0);
  }

  /* ---------------- glossary modal ---------------- */
  function renderGlossary(filter = '') {
    const f = filter.toLowerCase();
    $('#glossaryList').innerHTML = Object.entries(GLOSSARY).sort((a, b) => a[0].localeCompare(b[0]))
      .filter(([k, v]) => !f || k.toLowerCase().includes(f) || v.toLowerCase().includes(f))
      .map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join('');
  }
  $('#glossaryBtn').addEventListener('click', () => { renderGlossary(); $('#glossaryFilter').value = ''; $('#glossary').showModal(); });
  $('#glossaryFilter').addEventListener('input', (e) => renderGlossary(e.target.value));

  /* ---------------- theme ---------------- */
  $('#themeBtn').addEventListener('click', () => {
    const cur = document.documentElement.dataset.theme || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
    const next = cur === 'dark' ? 'light' : 'dark';
    document.documentElement.dataset.theme = next; localStorage.setItem('gsh-theme', next);
  });

  /* ---------------- global search ---------------- */
  const gs = $('#globalSearch');
  let prevHash = '#/';
  gs.addEventListener('input', () => {
    clearTimeout(gs.t);
    gs.t = setTimeout(() => {
      const q = gs.value.trim();
      if (q.length >= 2) {
        if (!location.hash.startsWith('#/search/')) prevHash = location.hash || '#/';
        location.hash = '#/search/' + encodeURIComponent(q);
      } else if (!q && location.hash.startsWith('#/search/')) location.hash = prevHash;
    }, 220);
  });
  addEventListener('keydown', (e) => {
    if (e.key === '/' && !/input|textarea|select/i.test(document.activeElement.tagName)) { e.preventDefault(); gs.focus(); gs.select(); }
    if (e.key === 'Escape' && document.activeElement === gs) { gs.value = ''; gs.dispatchEvent(new Event('input')); gs.blur(); }
  });

  buildNav();
  addEventListener('hashchange', route);
  route();
})();
