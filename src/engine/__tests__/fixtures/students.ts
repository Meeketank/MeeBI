// Made-up student records shaped like a school results file: location is often blank, math_level
// is blank for students who did not sit the placement test.

let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

export const STUDENT_HEADERS = ['student_id', 'location', 'category', 'ethnicity', 'gender', 'math_level', 'attendance', 'study_hours', 'grade'];

export function studentRows(n = 600): unknown[][] {
  seed = 7;
  const rows: unknown[][] = [STUDENT_HEADERS];
  for (let i = 0; i < n; i++) {
    const loc = rnd() < 0.6 ? '' : rnd() < 0.97 ? 'On Campus' : 'Off Campus';
    const cat = pick(['Undergraduate', 'Graduate', 'Exchange']);
    const eth = pick(['Asian', 'Black', 'Hispanic', 'White', 'Other']);
    const tested = rnd() < 0.8;
    const level = tested ? 1 + Math.floor(rnd() * 5) : '';
    const hours = 2 + Math.floor(rnd() * 20);
    const att = Math.round(60 + rnd() * 40);
    const grade = Math.round(40 + hours * 1.5 + (tested ? Number(level) * 3 : 0) + rnd() * 20);
    rows.push([`S${1000 + i}`, loc, cat, eth, rnd() < 0.5 ? 'Female' : 'Male', level, att, hours, grade]);
  }
  return rows;
}
