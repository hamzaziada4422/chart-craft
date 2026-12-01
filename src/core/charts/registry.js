// Every chart type the app offers, with sample data for new charts.

import { layoutCartesian } from './cartesian.js';
import { layoutPie } from './pie.js';
import { layoutScatter } from './scatter.js';
import { layoutGantt } from './gantt.js';
import { layoutFootball, layoutButterfly } from './special.js';
import { layoutRadar } from './radar.js';
import { layoutSunburst } from './sunburst.js';

const years = [
  ['', '2021', '2022', '2023', '2024', '2025'],
  ['Hardware', '42', '48', '51', '58', '63'],
  ['Software', '23', '29', '38', '47', '61'],
  ['Services', '15', '17', '21', '24', '30'],
];

const points = [
  ['Label', 'Revenue growth (%)', 'EBITDA margin (%)', 'Revenue ($m)', 'Segment'],
  ['Alpha', '4', '12', '320', 'Incumbent'],
  ['Bravo', '7', '18', '540', 'Incumbent'],
  ['Cobalt', '11', '15', '210', 'Incumbent'],
  ['Delta', '19', '9', '130', 'Challenger'],
  ['Echo', '24', '22', '260', 'Challenger'],
  ['Foxtrot', '31', '6', '90', 'Challenger'],
  ['Gamma', '15', '27', '410', 'Challenger'],
];

const type = (id, label, group, layout, sheet, extra = {}) => ({ id, label, group, layout, sheet, ...extra });

export const CHART_TYPES = [
  type('stacked', 'Stacked column', 'Column & bar', layoutCartesian, years),
  type('clustered', 'Clustered column', 'Column & bar', layoutCartesian, years),
  type('percent', '100% column', 'Column & bar', layoutCartesian, years),
  type('stackedBar', 'Stacked bar', 'Column & bar', layoutCartesian, years, { base: 'stacked', orientation: 'h' }),
  type('clusteredBar', 'Clustered bar', 'Column & bar', layoutCartesian, years, { base: 'clustered', orientation: 'h' }),
  type('percentBar', '100% bar', 'Column & bar', layoutCartesian, years, { base: 'percent', orientation: 'h' }),
  type('line', 'Line', 'Line & area', layoutCartesian, years),
  type('area', 'Stacked area', 'Line & area', layoutCartesian, years),
  type('area100', '100% area', 'Line & area', layoutCartesian, years),
  type('combo', 'Combination', 'Line & area', layoutCartesian, [
    ['', '2021', '2022', '2023', '2024', '2025'],
    ['Revenue', '80', '94', '110', '129', '154'],
    ['Margin (%)', '11', '13', '12', '16', '19'],
  ], { options: { seriesOpts: { 'Margin (%)': { type: 'line', axis: 2 } }, legend: 'top' } }),
  type('waterfall', 'Waterfall (build-up)', 'Waterfall', layoutCartesian, [
    ['', 'Revenue 2024', 'Volume', 'Price', 'Mix', 'FX', 'Churn', 'Revenue 2025'],
    ['Bridge', '420', '64', '38', '-12', '-18', '-27', 'e'],
  ]),
  type('waterfallDown', 'Waterfall (build-down)', 'Waterfall', layoutCartesian, [
    ['', 'Revenue', 'COGS', 'Gross profit', 'SG&A', 'R&D', 'D&A', 'EBIT'],
    ['P&L', '500', '-210', 'e', '-96', '-54', '-31', 'e'],
  ], { base: 'waterfall' }),
  type('mekko', 'Mekko (% axis)', 'Mekko', layoutCartesian, [
    ['', 'North America', 'Europe', 'Asia Pacific', 'MEA'],
    ['Us', '120', '60', '45', '12'],
    ['Competitor A', '90', '85', '70', '14'],
    ['Competitor B', '60', '40', '110', '9'],
    ['Others', '50', '45', '65', '25'],
  ]),
  type('mekkoUnit', 'Mekko (unit axis)', 'Mekko', layoutCartesian, [
    ['', 'Enterprise', 'Mid-market', 'SMB', 'Consumer'],
    ['Width', '42', '28', '18', '12'],
    ['Core', '60', '44', '30', '16'],
    ['Add-ons', '25', '22', '14', '8'],
    ['Services', '18', '12', '6', '2'],
  ]),
  type('pie', 'Pie', 'Pie', layoutPie, [
    ['', 'Direct', 'Partners', 'Online', 'Retail', 'Other'],
    ['Share', '38', '27', '18', '12', '5'],
  ]),
  type('doughnut', 'Doughnut', 'Pie', layoutPie, [
    ['', 'Cloud', 'Licences', 'Support', 'Consulting'],
    ['Revenue', '145', '82', '56', '37'],
  ]),
  type('scatter', 'Scatter', 'Scatter & bubble', layoutScatter, points),
  type('bubble', 'Bubble', 'Scatter & bubble', layoutScatter, points),
  type('gantt', 'Gantt timeline', 'Timeline', layoutGantt, [
    ['Task', 'Start', 'End', 'Type', 'Owner', 'Progress'],
    ['Discovery', '', '', 'group', '', ''],
    ['Stakeholder interviews', '2026-01-05', '2026-01-30', 'task', 'AL', '100%'],
    ['Market sizing', '2026-01-19', '2026-02-20', 'task', 'MK', '80%'],
    ['Steering committee', '2026-02-24', '', 'milestone', '', ''],
    ['Delivery', '', '', 'group', '', ''],
    ['Design', '2026-02-23', '2026-03-27', 'task', 'JS', '40%'],
    ['Pilot', '2026-03-23', '2026-05-08', 'task', 'RT', '0%'],
    ['Rollout', '2026-05-04', '2026-06-26', 'task', 'AL', '0%'],
    ['Go-live', '2026-06-29', '', 'milestone', '', ''],
  ]),
  type('football', 'Football field', 'Special', layoutFootball, [
    ['', 'Trading comps', 'Precedent deals', 'DCF', '52-week range', 'LBO'],
    ['Low', '38', '46', '44', '31', '35'],
    ['High', '55', '68', '63', '52', '49'],
    ['Midpoint', '46', '57', '53', '41', '42'],
  ]),
  type('radar', 'Radar', 'Special', layoutRadar, [
    ['', 'Price', 'Quality', 'Service', 'Reach', 'Brand', 'Speed'],
    ['Us', '7', '9', '8', '6', '7', '9'],
    ['Market', '8', '6', '5', '8', '6', '5'],
  ]),
  type('sunburst', 'Sunburst', 'Pie', layoutSunburst, [
    ['Region', 'Country', 'Revenue'],
    ['Europe', 'Germany', '42'],
    ['Europe', 'France', '31'],
    ['Europe', 'Spain', '18'],
    ['Americas', 'United States', '66'],
    ['Americas', 'Brazil', '21'],
    ['Asia', 'Japan', '28'],
    ['Asia', 'India', '24'],
  ]),
  type('butterfly', 'Butterfly', 'Special', layoutButterfly, [
    ['', '18–24', '25–34', '35–44', '45–54', '55+'],
    ['Women', '14', '31', '26', '18', '11'],
    ['Men', '17', '28', '24', '19', '12'],
  ]),
];

export const typeInfo = (id) => CHART_TYPES.find((t) => t.id === id);

/** Gallery entries such as "stackedBar" are a base type plus an orientation. */
export const baseType = (id) => typeInfo(id)?.base || id;

export function layoutFor(id) {
  const info = typeInfo(id);
  if (!info) throw new Error(`Unknown chart type "${id}"`);
  return info.layout;
}
