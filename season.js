// Picks which season to show and adds a season menu to the header.
// data.js provides ALL_SEASONS = { "2026": [...games], "2027": [...] }.
// The chosen season travels between pages in the URL (?season=2026).

const SEASON_LIST = Object.keys(ALL_SEASONS).sort().reverse();   // newest first

const SEASON = (function pickSeason() {
  const asked = new URLSearchParams(window.location.search).get('season');
  if (asked && ALL_SEASONS[asked]) return asked;
  return SEASON_LIST[0] || String(new Date().getFullYear());     // default: newest season
})();

const GAMES = ALL_SEASONS[SEASON] || [];

// Adds ?season=YYYY to a link, unless it's the default (newest) season.
function withSeason(url) {
  if (SEASON === SEASON_LIST[0]) return url;
  return url + (url.includes('?') ? '&' : '?') + 'season=' + SEASON;
}

(function seasonUi() {
  // keep the season on the header links (Back to All Games, Analytics)
  document.querySelectorAll('header a[href$=".html"]').forEach(a => {
    a.setAttribute('href', withSeason(a.getAttribute('href')));
  });

  // season menu, only once there's more than one season
  if (SEASON_LIST.length < 2) return;
  const header = document.querySelector('.header-inner');
  if (!header) return;
  const sel = document.createElement('select');
  sel.setAttribute('aria-label', 'Season');
  sel.style.cssText = 'font-family:var(--font-display);font-size:1rem;letter-spacing:0.05em;' +
    'background:rgba(255,255,255,0.15);color:#fff;border:1px solid rgba(255,255,255,0.25);' +
    'border-radius:8px;padding:0.45rem 0.75rem;cursor:pointer;';
  SEASON_LIST.forEach(y => {
    const o = document.createElement('option');
    o.value = y; o.textContent = y + ' SEASON'; o.style.color = '#1a1a2e';
    if (y === SEASON) o.selected = true;
    sel.appendChild(o);
  });
  sel.addEventListener('change', () => {
    const page = window.location.pathname.split('/').pop() || 'index.html';
    // a game page belongs to one season, so switching seasons goes back to the schedule
    const target = page.startsWith('game') ? 'index.html' : page;
    window.location.href = target + (sel.value === SEASON_LIST[0] ? '' : '?season=' + sel.value);
  });
  header.appendChild(sel);
})();
