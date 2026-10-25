// "Show me": pick some fields and get the visuals that suit them, best first, each with a reason.
// Fields are read by meaning (a number to total or average, a date, a place, a coordinate, a
// category and how many values it has), never by their names in a particular file.

import type { FieldRef, Visual, VisualType } from './types';
import type { Model } from './model';
import { profileWorkbook, type ColumnProfile } from './understand';

export interface Suggestion { type: VisualType; score: number; title: string; why: string; visual: Omit<Visual, 'id' | 'layout'> }

type Role = 'value' | 'date' | 'place' | 'lat' | 'lon' | 'dim';
interface Read { f: FieldRef; role: Role; label: string; distinct: number; profile?: ColumnProfile; column: boolean }

/** What each picked field is. */
export function readFields(model: Model, fields: FieldRef[]): Read[] {
  const profiles = profileWorkbook(model);
  return fields.map(f => {
    const label = model.fieldLabel({ ...f, agg: undefined, dateLevel: undefined, label: undefined });
    if (f.measure) return { f, role: 'value', label, distinct: 0, column: false };
    const p = profiles.find(x => x.table.id === f.table)?.columns.find(c => c.name === f.column);
    const type = model.columnType(f);
    const distinct = p?.distinct ?? 0;
    if (p?.geo === 'lat' || p?.geo === 'lon') return { f, role: p.geo, label, distinct, profile: p, column: true };
    if (p?.geo === 'country' || p?.geo === 'state' || p?.geo === 'area' || p?.geo === 'city') return { f, role: 'place', label, distinct, profile: p, column: true };
    if (type === 'date') return { f, role: 'date', label, distinct, profile: p, column: true };
    if (type === 'number' && p?.role !== 'id' && p?.role !== 'category' && p?.role !== 'bucket') return { f, role: 'value', label, distinct, profile: p, column: true };
    return { f, role: 'dim', label, distinct, profile: p, column: true };
  });
}

const asValue = (r: Read): FieldRef => (r.f.measure ? { measure: r.f.measure, calcItem: r.f.calcItem } : { table: r.f.table, column: r.f.column, agg: r.role === 'value' ? (r.profile?.agg ?? 'sum') : 'count' });
const asDim = (r: Read, level: FieldRef['dateLevel'] = 'yearMonth'): FieldRef => ({ table: r.f.table, column: r.f.column, ...(r.role === 'date' ? { dateLevel: r.f.dateLevel ?? level } : {}) });

/** Visuals that suit the picked fields, best first. */
export function showMe(model: Model, fields: FieldRef[]): Suggestion[] {
  const rs = readFields(model, fields);
  if (!rs.length) return [];
  const values = rs.filter(r => r.role === 'value'), dates = rs.filter(r => r.role === 'date'), places = rs.filter(r => r.role === 'place');
  const dims = rs.filter(r => r.role === 'dim'), lat = rs.find(r => r.role === 'lat'), lon = rs.find(r => r.role === 'lon');
  const out: Suggestion[] = [];
  const add = (type: VisualType, score: number, title: string, why: string, v: Partial<Omit<Visual, 'id' | 'layout'>>) => {
    if (out.some(s => s.type === type)) return;
    out.push({ type, score, title, why, visual: { type, title, category: [], values: [], filters: [], format: { showLegend: true }, ...v } });
  };
  const val = values[0], v2 = values[1];
  // with nothing to measure, rows are counted
  const count = (r: Read): FieldRef => ({ table: r.f.table, column: r.f.column, agg: 'count', label: 'Count of rows' });
  const main: FieldRef | undefined = val ? asValue(val) : (dims[0] ?? places[0] ?? dates[0]) ? count((dims[0] ?? places[0] ?? dates[0])!) : undefined;
  const mainLabel = val ? val.label : 'Rows';
  const cat = dims[0], cat2 = dims[1];

  // places and coordinates
  if (places[0] && main) {
    const p = places[0];
    const cityLevel = p.profile?.geo === 'city';
    add('filledMap', cityLevel ? 80 : 96, `${mainLabel} by ${p.label}`, `${p.label} names ${p.profile?.geo === 'state' ? 'US states' : p.profile?.geo === 'area' ? 'states or provinces' : p.profile?.geo === 'city' ? 'cities' : 'countries'}, so a shaded map shows where ${mainLabel.toLowerCase()} is high and low.`, { category: [asDim(p)], values: [main] });
    add('map', cityLevel ? 97 : 84, `${mainLabel} by ${p.label}, as bubbles`, 'Bubbles sized by the value sit on each place; easier to compare small places than shading.', { category: [asDim(p)], values: [main] });
    if (!cat && !dates.length) add('bar', 82, `Top ${p.label} by ${mainLabel}`, `Bars rank every ${p.label} by ${mainLabel.toLowerCase()}, with exact values.`, { category: [asDim(p)], values: [main], sort: { by: 'value', dir: 'desc' }, topN: 15, format: { showLegend: true, showLabels: true } });
  }
  if (lat && lon) {
    const detail = dims[0] ?? places[0];
    add('map', 97, `${main && val ? mainLabel : 'Points'} on a map`, `${lat.label} and ${lon.label} are coordinates, so each ${detail ? detail.label : 'point'} is placed on the map.`, { category: detail ? [asDim(detail)] : [], values: main && val ? [main] : [], secondary: [{ table: lat.f.table, column: lat.f.column, agg: 'avg' }, { table: lon.f.table, column: lon.f.column, agg: 'avg' }] });
  }

  // two dates and something to list: a schedule
  if (dates.length >= 2 && (cat || places[0])) {
    const task = cat ?? places[0];
    add('gantt', 95, `${task.label} timeline`, `${dates[0].label} and ${dates[1].label} are a start and an end, so each ${task.label} becomes a bar on a timeline.`, { category: [asDim(task)], values: [{ table: dates[0].f.table, column: dates[0].f.column, agg: 'min' }], secondary: [{ table: dates[1].f.table, column: dates[1].f.column, agg: 'max' }], series: cat2 ? asDim(cat2) : undefined });
  }

  // time
  if (dates[0] && main) {
    const d = dates[0];
    if (cat) {
      add('line', 92, `${mainLabel} by month for each ${cat.label}`, `A line per ${cat.label} over ${d.label} shows who is rising or falling.`, { category: [asDim(d)], series: asDim(cat), values: [main] });
      add('ribbon', 78, `Rank of each ${cat.label} over time`, `A ribbon chart shows which ${cat.label} leads in each period and when the order changes.`, { category: [asDim(d)], series: asDim(cat), values: [main] });
      add('stackedColumn', 72, `${mainLabel} by month and ${cat.label}`, 'Stacked columns show the total and what makes it up each month.', { category: [asDim(d)], series: asDim(cat), values: [main] });
      add('heatmap', 62, `${cat.label} by month`, 'A highlight table makes strong and weak months easy to spot for every group.', { category: [asDim(cat)], series: asDim(d, 'month'), values: [main] });
    } else {
      add('line', 95, `${mainLabel} over time`, `${d.label} is a date, so a line shows the trend; the analytics pane adds a forecast.`, { category: [asDim(d)], values: [main], format: { showLegend: true, trend: true } });
      add('area', 76, `${mainLabel} over time, filled`, 'An area chart stresses the volume under the trend.', { category: [asDim(d)], values: [main] });
      add('column', 70, `${mainLabel} by month`, 'Columns compare months side by side.', { category: [asDim(d)], values: [main] });
      if (v2) add('combo', 74, `${mainLabel} and ${v2.label} over time`, 'Columns for one number and a line for the other, on the same months.', { category: [asDim(d)], values: [main], secondary: [asValue(v2)] });
      add('kpi', 60, `${mainLabel} this period`, 'The latest month against the month before, with a sparkline.', { category: [asDim(d)], values: [main] });
    }
  }

  // categories
  if (cat && main && !dates.length) {
    const n = cat.distinct;
    if (cat2) {
      add('heatmap', 86, `${mainLabel} by ${cat.label} and ${cat2.label}`, 'A highlight table colours every combination, so the hot spots stand out.', { category: [asDim(cat)], series: asDim(cat2), values: [main] });
      add('stackedBar', 80, `${cat.label} split by ${cat2.label}`, `Each ${cat.label} bar is split by ${cat2.label}.`, { category: [asDim(cat)], series: asDim(cat2), values: [main], sort: { by: 'value', dir: 'desc' } });
      add('sankey', 74, `How ${cat.label} flows into ${cat2.label}`, `A Sankey diagram shows how ${mainLabel.toLowerCase()} flows from each ${cat.label} to each ${cat2.label}.`, { category: [asDim(cat), asDim(cat2)], values: [main] });
      add('matrix', 70, `${cat.label} by ${cat2.label}`, 'A matrix gives the exact numbers with totals.', { category: [asDim(cat)], series: asDim(cat2), values: [main] });
      add('percentColumn', 60, `Mix of ${cat2.label} in each ${cat.label}`, 'Shares within each group, ignoring size.', { category: [asDim(cat)], series: asDim(cat2), values: [main] });
    }
    if (v2) {
      add('scatter', 88, `${val!.label} against ${v2.label}`, `One dot per ${cat.label}: do the two numbers move together? The analytics pane can group the dots into clusters.`, { category: [asDim(cat)], values: [main], secondary: [asValue(v2)] });
      add('bullet', 72, `${val!.label} against ${v2.label} for each ${cat.label}`, `A bullet chart reads ${v2.label} as the target for ${val!.label}.`, { category: [asDim(cat)], values: [main], secondary: [asValue(v2)] });
      add('combo', 68, `${val!.label} and ${v2.label} by ${cat.label}`, 'Columns and a line on one axis of categories.', { category: [asDim(cat)], values: [main], secondary: [asValue(v2)] });
      if (values.length >= 3 && n <= 12) add('radar', 58, `Profile of each ${cat.label}`, 'A radar compares several numbers at once for a few groups.', { category: [asDim(cat)], values: values.slice(0, 6).map(asValue) });
    }
    add(n > 7 ? 'bar' : 'column', 90, `${mainLabel} by ${cat.label}`, n > 7 ? `${cat.label} has ${n} values; horizontal bars keep long names readable.` : `${cat.label} has ${n} values, easy to compare as columns.`, { category: [asDim(cat)], values: [main], sort: { by: 'value', dir: 'desc' }, format: { showLegend: true, showLabels: true } });
    if (n > 1 && n <= 6 && !v2) add('donut', 70, `Share of ${mainLabel} by ${cat.label}`, `With ${n} groups the share of each one reads well as a donut.`, { category: [asDim(cat)], values: [main] });
    if (n > 3 && !v2) add('treemap', 64, `${mainLabel} by ${cat.label}, by size`, 'A treemap shows the biggest groups by area.', { category: [asDim(cat)], values: [main] });
    if (val?.column && !v2) add('boxPlot', 66, `Spread of ${val.label} in each ${cat.label}`, `A box plot shows the typical range and the outliers of ${val.label} in every ${cat.label}, not only the total.`, { category: [asDim(cat)], values: [{ table: val.f.table, column: val.f.column }] });
    if (n >= 3 && n <= 12 && !v2 && values.length < 3) add('radar', 45, `${mainLabel} by ${cat.label} on a radar`, 'A radar draws each group as a spoke.', { category: [asDim(cat)], values: [main] });
    if (n >= 3 && n <= 10 && !v2) add('funnel', 40, `${mainLabel} by ${cat.label}, as a funnel`, 'A funnel suits stages that narrow down.', { category: [asDim(cat)], values: [main], sort: { by: 'value', dir: 'desc' } });
  }

  // a number column with things that might explain it
  if (val?.column && (dims.length || places.length)) {
    const by = [...dims, ...places, ...values.slice(1).filter(v => v.column)].map(r => (r.role === 'value' ? { table: r.f.table, column: r.f.column } : asDim(r)));
    add('keyInfluencers', 63, `What raises or lowers ${val.label}`, `Compares ${val.label} across every value of ${by.length === 1 ? rs.find(r => r !== val)?.label : 'the other fields'} and lists the ones that make the biggest difference.`, { values: [{ table: val.f.table, column: val.f.column }], category: by });
  }

  // one number on its own
  if (values.length && !cat && !dates.length && !places.length && !(lat && lon)) {
    if (values.length === 1) {
      add('card', 90, mainLabel, 'One number on its own reads best as a card.', { values: [main!] });
      if (val!.column) {
        add('histogram', 78, `How ${val!.label} is spread`, `A histogram counts the rows in each range of ${val!.label}, showing its shape and outliers.`, { values: [{ table: val!.f.table, column: val!.f.column }] });
        add('boxPlot', 60, `Spread of ${val!.label}`, 'A box plot gives the median, the middle half and the outliers.', { values: [{ table: val!.f.table, column: val!.f.column }] });
      }
      add('gauge', 40, `${mainLabel} against a target`, 'A gauge shows progress towards a maximum you set.', { values: [main!] });
    } else {
      add('multiCard', 88, 'Key numbers', 'Several numbers side by side.', { values: values.map(asValue) });
      add('bullet', 64, `${values[0].label} against ${values[1].label}`, `${values[1].label} works as the target for ${values[0].label}.`, { values: [asValue(values[0])], secondary: [asValue(values[1])] });
    }
  }

  // only categories: count rows, or follow the flow between them
  if (!values.length && dims.length >= 2 && !dates.length) add('sankey', 78, `${dims[0].label} to ${dims[1].label}`, 'A Sankey diagram shows how many rows go from each value to the next.', { category: dims.slice(0, 3).map(r => asDim(r)), values: [count(dims[0])] });
  if (!values.length && dims.length === 1 && !dates.length && !places.length) add('slicer', 55, `Filter by ${dims[0].label}`, 'A slicer lets you pick values to filter the page.', { category: [asDim(dims[0])] });
  add('table', 30, 'Table', 'A table always works and gives exact numbers.', { category: [...dims, ...places, ...dates].map(r => asDim(r, 'day')), values: values.map(asValue) });
  return out.sort((a, b) => b.score - a.score);
}
