// The MeeVisuals: report visuals that other BI tools sell as paid custom visuals, built in here.
// Names, a line on what each shows, and the field wells it fills.

import type { VisualType } from '../../engine/types';

export interface MeeVisualInfo { type: VisualType; name: string; classic: string; text: string; words: string }

export const MEE_VISUALS: MeeVisualInfo[] = [
  { type: 'dial', name: 'MeeDial', classic: 'Speedometer gauge', text: 'A dial with a needle and red, amber and green bands against a target.', words: 'speedometer dial gauge needle meter tachometer' },
  { type: 'wordCloud', name: 'MeeWords', classic: 'Word cloud', text: 'Words sized by how often they appear or by a value.', words: 'word cloud tag cloud text frequency' },
  { type: 'tornado', name: 'MeeTornado', classic: 'Tornado chart', text: 'Two values back to back for each category, such as this year against last year.', words: 'tornado butterfly back to back comparison sensitivity' },
  { type: 'sunburst', name: 'MeeHalo', classic: 'Sunburst', text: 'Rings for each level of a hierarchy, sized by a value.', words: 'sunburst rings hierarchy radial treemap' },
  { type: 'chord', name: 'MeeLinks', classic: 'Chord diagram', text: 'Flows between categories drawn as ribbons around a circle.', words: 'chord flows relationships between circle ribbons' },
  { type: 'candlestick', name: 'MeeCandle', classic: 'Candlestick (stock) chart', text: 'Open, high, low and close for each period.', words: 'candlestick stock ohlc open high low close price trading' },
  { type: 'calendar', name: 'MeeCalendar', classic: 'Calendar heatmap', text: 'One square per day, coloured by a value, laid out by week.', words: 'calendar heatmap days activity github contributions daily' },
  { type: 'pareto', name: 'MeePareto', classic: 'Pareto (80/20) chart', text: 'Bars from largest to smallest with the running share as a line.', words: 'pareto 80 20 cumulative abc analysis' },
  { type: 'controlChart', name: 'MeeSPC', classic: 'Control chart', text: 'A line with its average and upper and lower control limits; points outside are flagged.', words: 'control chart spc statistical process control limits six sigma quality' },
  { type: 'dumbbell', name: 'MeeDumbbell', classic: 'Dumbbell chart', text: 'Two values per category joined by a line, showing the gap.', words: 'dumbbell gap before after connected dot' },
  { type: 'lollipop', name: 'MeeLollipop', classic: 'Lollipop chart', text: 'A thin bar topped with a dot, easier to read than many thick bars.', words: 'lollipop dot stick ranking' },
  { type: 'radialBar', name: 'MeeOrbit', classic: 'Radial bar chart', text: 'Bars bent into rings, longest on the outside.', words: 'radial bar circular bar ring progress' },
  { type: 'waffle', name: 'MeeWaffle', classic: 'Waffle chart', text: 'A grid of 100 squares showing each category\'s share.', words: 'waffle grid percent share squares infographic' },
  { type: 'liquid', name: 'MeeFill', classic: 'Liquid fill gauge', text: 'A circle filled to the share of the target reached.', words: 'liquid fill progress tank level percent target' },
  { type: 'marimekko', name: 'MeeMosaic', classic: 'Marimekko (mosaic) chart', text: 'Column widths show each category\'s size; the stacks show the split inside it.', words: 'marimekko mosaic mekko variable width stacked market map' },
  { type: 'slope', name: 'MeeSlope', classic: 'Slope chart', text: 'Each category\'s change between two points in time as a sloped line.', words: 'slope chart change two periods before after ranking' },
  { type: 'bubbles', name: 'MeeBubbles', classic: 'Packed bubble chart', text: 'Circles sized by a value, packed together.', words: 'packed bubbles circle packing bubble cloud' },
  { type: 'bump', name: 'MeeBump', classic: 'Bump chart', text: 'How each item\'s rank changes from one period to the next.', words: 'bump chart rank ranking over time position league table' },
];

export const MEE_VISUAL_TYPES: VisualType[] = MEE_VISUALS.map(v => v.type);
