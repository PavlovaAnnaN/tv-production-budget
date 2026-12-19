"""Статический дашборд сметы для GitHub Pages (один HTML-файл + Chart.js)."""
from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

TEMPLATE = """<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__ — смета сезона __SEASON__</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
  :root { --navy:#1F3A5F; --ink:#1d2430; --muted:#6b7280; --line:#e5e7eb; --bg:#f6f7f9; --ok:#2e7d32; --bad:#c62828; }
  * { box-sizing:border-box; }
  body { margin:0; font:15px/1.5 -apple-system,"Segoe UI",Roboto,Arial,sans-serif; color:var(--ink); background:var(--bg); }
  header { background:var(--navy); color:#fff; padding:28px 32px 22px; }
  header h1 { margin:0 0 4px; font-size:24px; }
  header p { margin:0; opacity:.8; }
  header a.btn { display:inline-block; margin-top:14px; padding:8px 14px; background:#fff; color:var(--navy);
                 border-radius:6px; text-decoration:none; font-weight:600; }
  main { max-width:1200px; margin:0 auto; padding:24px 20px 48px; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:12px; margin-bottom:20px; }
  .kpi, .card { background:#fff; border:1px solid var(--line); border-radius:10px; padding:16px 18px; }
  .kpi span { color:var(--muted); font-size:13px; }
  .kpi b { display:block; font-size:22px; color:var(--navy); margin-top:2px; }
  .grid { display:grid; grid-template-columns:1fr 1fr; gap:16px; margin-bottom:16px; }
  @media (max-width:860px) { .grid { grid-template-columns:1fr; } }
  h2 { font-size:16px; margin:0 0 12px; }
  .chart { position:relative; height:300px; }
  table { width:100%; border-collapse:collapse; font-size:14px; }
  th, td { padding:7px 8px; border-bottom:1px solid var(--line); text-align:left; }
  th { font-weight:600; color:var(--muted); font-size:12px; text-transform:uppercase; letter-spacing:.03em; }
  td.n, th.n { text-align:right; font-variant-numeric:tabular-nums; }
  .ok { color:var(--ok); font-weight:600; } .bad { color:var(--bad); font-weight:600; }
  select { padding:6px 8px; border:1px solid var(--line); border-radius:6px; font:inherit; }
  footer { color:var(--muted); font-size:13px; text-align:center; margin-top:24px; }
</style>
</head>
<body>
<header>
  <h1>__TITLE__</h1>
  <p>Смета производства · сезон __SEASON__ · демонстрационные данные</p>
  <a class="btn" href="__XLSX__" download>⬇ Скачать смету (.xlsx)</a>
</header>
<main>
  <div class="kpis" id="kpis"></div>
  <div class="grid">
    <div class="card"><h2>Бюджет по городам</h2><div class="chart"><canvas id="cities"></canvas></div></div>
    <div class="card"><h2>Структура расходов</h2><div class="chart"><canvas id="groups"></canvas></div></div>
  </div>
  <div class="card" style="margin-bottom:16px"><h2>Бюджет по месяцам</h2><div class="chart" style="height:260px"><canvas id="months"></canvas></div></div>
  <div class="card" style="margin-bottom:16px"><h2>Города и лимиты</h2><table id="ctable"></table></div>
  <div class="card"><h2 style="display:flex;justify-content:space-between;align-items:center">Мероприятия
    <select id="cityFilter"><option value="">Все города</option></select></h2><table id="etable"></table></div>
  <footer>Сгенерировано автоматически __BUILT__ · GitHub Actions</footer>
</main>
<script>
const D = __DATA__;
const fmt = v => new Intl.NumberFormat('ru-RU',{maximumFractionDigits:0}).format(v);
const mln = v => (v/1e6).toLocaleString('ru-RU',{maximumFractionDigits:1}) + ' млн';
const pal = ['#1F3A5F','#3E6A9A','#6E97C2','#A7C3DF','#E0A458','#C9733D','#8C8C8C','#5B8E7D'];
document.getElementById('kpis').innerHTML = [
  ['Бюджет с налогами', mln(D.total_gross) + ' ' + D.currency],
  ['Без налогов', mln(D.total_net) + ' ' + D.currency],
  ['Налоги', mln(D.total_tax) + ' ' + D.currency],
  ['Городов', D.cities_count], ['Мероприятий', D.events_count]
].map(([k,v]) => `<div class="kpi"><span>${k}</span><b>${v}</b></div>`).join('');

Chart.defaults.font.family = getComputedStyle(document.body).fontFamily;
new Chart(cities, {type:'bar', data:{labels:D.cities.map(c=>c.city), datasets:[
   {label:'Бюджет', data:D.cities.map(c=>c.gross), backgroundColor:'#1F3A5F'},
   {label:'Лимит', data:D.cities.map(c=>c.limit), backgroundColor:'#d7dee8'}]},
  options:{indexAxis:'y', maintainAspectRatio:false, plugins:{tooltip:{callbacks:{label:c=>c.dataset.label+': '+fmt(c.raw)}}},
           scales:{x:{ticks:{callback:v=>mln(v)}}}}});
new Chart(groups, {type:'doughnut', data:{labels:D.groups.map(g=>g.group), datasets:[{data:D.groups.map(g=>g.net), backgroundColor:pal}]},
  options:{maintainAspectRatio:false, plugins:{legend:{position:'right'}, tooltip:{callbacks:{label:c=>c.label+': '+fmt(c.raw)}}}}});
new Chart(months, {type:'bar', data:{labels:D.months.map(m=>m.month), datasets:[{data:D.months.map(m=>m.gross), backgroundColor:'#3E6A9A'}]},
  options:{maintainAspectRatio:false, plugins:{legend:{display:false}, tooltip:{callbacks:{label:c=>fmt(c.raw)}}},
           scales:{y:{ticks:{callback:v=>mln(v)}}}}});

document.getElementById('ctable').innerHTML = '<tr><th>Город</th><th class="n">Мероприятий</th><th class="n">Без налогов</th><th class="n">С налогами</th><th class="n">Доля</th><th class="n">Лимит</th><th class="n">Остаток</th><th>Статус</th></tr>' +
  D.cities.map(c => `<tr><td>${c.city}</td><td class="n">${c.events}</td><td class="n">${fmt(c.net)}</td><td class="n">${fmt(c.gross)}</td>
   <td class="n">${(c.share*100).toFixed(1)}%</td><td class="n">${c.limit?fmt(c.limit):'—'}</td><td class="n">${c.left!=null?fmt(c.left):'—'}</td>
   <td class="${c.left!=null&&c.left<0?'bad':'ok'}">${c.limit==null?'—':(c.left<0?'Превышен':'В лимите')}</td></tr>`).join('');

const sel = document.getElementById('cityFilter');
D.cities.forEach(c => sel.insertAdjacentHTML('beforeend', `<option>${c.city}</option>`));
function renderEvents() {
  const rows = D.events.filter(e => !sel.value || e.city === sel.value);
  document.getElementById('etable').innerHTML = '<tr><th>Дата</th><th>Город</th><th>Мероприятие</th><th>Площадка</th><th class="n">С налогами</th></tr>' +
    rows.map(e => `<tr><td>${e.date.split('-').reverse().join('.')}</td><td>${e.city}</td><td>${e.name}</td><td>${e.venue}</td><td class="n">${fmt(e.gross)}</td></tr>`).join('');
}
sel.onchange = renderEvents; renderEvents();
</script>
</body>
</html>
"""


def build_dashboard(summary: dict, out: str | Path, xlsx_name: str) -> Path:
    html = (TEMPLATE
            .replace("__TITLE__", summary["project"])
            .replace("__SEASON__", str(summary["season"]))
            .replace("__XLSX__", xlsx_name)
            .replace("__BUILT__", datetime.now().strftime("%d.%m.%Y %H:%M"))
            .replace("__DATA__", json.dumps(summary, ensure_ascii=False)))
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8")
    return out
