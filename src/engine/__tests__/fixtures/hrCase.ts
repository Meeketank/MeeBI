// Made-up employee data shaped like the HR case study: one row per employee, with joining and
// leaving dates, satisfaction scores, pay and training. Patterns are planted so answers can be checked.

let seed = 11;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

export const HR_HEADERS = ['EmployeeNumber', 'Age', 'Attrition', 'Department', 'JobRole', 'JobLevel', 'Gender', 'MaritalStatus', 'EducationField',
  'Dateofjoining', 'Dateofliving', 'MonthlyIncome', 'SalarySlab', 'PercentSalaryHike', 'StockOptionLevel', 'PerformanceRating', 'OverTime',
  'JobSatisfaction', 'EnvironmentSatisfaction', 'RelationshipSatisfaction', 'WorkLifeBalance', 'TrainingTimesLastYear', 'YearsSinceLastPromotion'];

export function hrCaseRows(n = 900): unknown[][] {
  seed = 11;
  const rows: unknown[][] = [HR_HEADERS];
  for (let i = 0; i < n; i++) {
    const dept = pick(['Sales', 'Research & Development', 'Research & Development', 'Human Resources']);
    const role = dept === 'Sales' ? pick(['Sales Executive', 'Sales Representative']) : dept === 'Human Resources' ? 'Human Resources' : pick(['Research Scientist', 'Laboratory Technician', 'Manager']);
    const level = 1 + Math.floor(rnd() * rnd() * 5);
    const gender = rnd() < 0.4 ? 'Female' : 'Male';
    const ot = rnd() < 0.28 ? 'Yes' : 'No';
    const js = 1 + Math.floor(rnd() * 4), es = 1 + Math.floor(rnd() * 4), rs = 1 + Math.floor(rnd() * 4), wl = 1 + Math.floor(rnd() * 4);
    const joinY = 2012 + Math.floor(rnd() * 12);
    const join = serial(joinY, 1 + Math.floor(rnd() * 12), 1 + Math.floor(rnd() * 28));
    let p = 0.08 + (ot === 'Yes' ? 0.18 : 0) + (js === 1 ? 0.12 : 0) + (level === 1 ? 0.08 : 0) + (dept === 'Sales' ? 0.05 : 0);
    if (ot === 'Yes' && js === 1) p += 0.2;
    const left = rnd() < p;
    const leave = left ? Math.min(serial(2025, 12, 31), join + 200 + Math.floor(rnd() * 2400)) : null;
    const income = Math.round((2000 + level * 3200 + rnd() * 1500) * (gender === 'Female' ? 0.94 : 1));
    rows.push([1000 + i, 20 + Math.floor(rnd() * 38), left ? 'Yes' : 'No', dept, role, level, gender, pick(['Single', 'Married', 'Divorced']),
      pick(['Life Sciences', 'Medical', 'Marketing', 'Technical Degree', 'Other']), join, leave, income,
      income < 5000 ? 'Upto 5k' : income < 10000 ? '5k-10k' : income < 15000 ? '10k-15k' : '15k+', 11 + Math.floor(rnd() * 14), Math.floor(rnd() * 4),
      rnd() < 0.15 ? 4 : 3, ot, js, es, rs, wl, Math.floor(rnd() * 7), Math.floor(rnd() * 8)]);
  }
  return rows;
}
