// Made-up data for the analyst tests, shared by several test files.
// Made-up data shaped like two well-known teaching datasets: an HR attrition
// table and a global superstore order table. Patterns are planted on purpose
// so the answers can be checked.
let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

export function hrRows(n = 1200): unknown[][] {
  const rows: unknown[][] = [['EmployeeNumber', 'Age', 'Attrition', 'BusinessTravel', 'Department', 'DistanceFromHome', 'EnvironmentSatisfaction', 'Gender', 'JobInvolvement', 'JobLevel', 'JobRole', 'JobSatisfaction', 'MaritalStatus', 'MonthlyIncome', 'OverTime', 'PercentSalaryHike', 'PerformanceRating', 'TrainingTimesLastYear', 'WorkLifeBalance', 'YearsAtCompany', 'YearsSinceLastPromotion']];
  for (let i = 0; i < n; i++) {
    const dept = pick(['Sales', 'Research & Development', 'Research & Development', 'Human Resources']);
    const level = 1 + Math.floor(rnd() * rnd() * 5);
    const ot = rnd() < 0.28 ? 'Yes' : 'No';
    const js = 1 + Math.floor(rnd() * 4), es = 1 + Math.floor(rnd() * 4), ji = 1 + Math.floor(rnd() * 4), wl = 1 + Math.floor(rnd() * 4);
    const years = Math.floor(rnd() * rnd() * 25);
    const gender = rnd() < 0.4 ? 'Female' : 'Male';
    const perf = rnd() < 0.15 ? 4 : 3;
    // women paid about 6% less at the same level (a planted gap)
    const income = Math.round((2000 + level * 3200 + rnd() * 1500) * (gender === 'Female' ? 0.94 : 1));
    const training = Math.floor(rnd() * 7);
    let p = 0.06 + (ot === 'Yes' ? 0.18 : 0) + (js === 1 ? 0.12 : 0) + (years <= 2 ? 0.12 : 0) + (level === 1 ? 0.08 : 0) + (dept === 'Sales' ? 0.04 : 0);
    if (ot === 'Yes' && js === 1 && years <= 2) p += 0.25;
    rows.push([1000 + i, 20 + Math.floor(rnd() * 38), rnd() < p ? 'Yes' : 'No', pick(['Travel_Rarely', 'Travel_Rarely', 'Travel_Frequently', 'Non-Travel']), dept, 1 + Math.floor(rnd() * 29), es, gender, ji, level,
      dept === 'Sales' ? pick(['Sales Executive', 'Sales Representative']) : dept === 'Human Resources' ? 'Human Resources' : pick(['Research Scientist', 'Laboratory Technician', 'Manager']), js, pick(['Single', 'Married', 'Divorced']),
      income, ot, 11 + Math.floor(rnd() * 14), perf, training, wl, years, Math.min(years, Math.floor(rnd() * 8))]);
  }
  return rows;
}

export function storeRows(n = 6000): unknown[][] {
  const rows: unknown[][] = [['Row ID', 'Order ID', 'Order Date', 'Ship Date', 'Ship Mode', 'Customer ID', 'Customer Name', 'Segment', 'Country', 'Market', 'Category', 'Sub-Category', 'Sales', 'Quantity', 'Discount', 'Profit', 'Shipping Cost', 'Order Priority']];
  const countries: [string, string][] = [['United States', 'US'], ['Canada', 'Canada'], ['France', 'EU'], ['Germany', 'EU'], ['Turkey', 'EMEA'], ['Nigeria', 'Africa'], ['India', 'APAC'], ['China', 'APAC'], ['Mexico', 'LATAM'], ['Brazil', 'LATAM']];
  const subs: [string, string][] = [['Tables', 'Furniture'], ['Chairs', 'Furniture'], ['Bookcases', 'Furniture'], ['Phones', 'Technology'], ['Copiers', 'Technology'], ['Machines', 'Technology'], ['Binders', 'Office Supplies'], ['Paper', 'Office Supplies'], ['Storage', 'Office Supplies']];
  const customers = Array.from({ length: 400 }, (_, k) => `CU-${String(10000 + k)}`);
  for (let i = 0; i < n; i++) {
    const y = 2011 + Math.floor(rnd() * 4), growth = 1 + (y - 2011) * 0.15;
    const m = 1 + Math.floor(rnd() * 12), d = 1 + Math.floor(rnd() * 28);
    if (rnd() > growth / 1.45) continue;   // later years have more orders
    const [country, market] = pick(countries);
    const [sub, cat] = pick(subs);
    const prio = pick(['Critical', 'High', 'Medium', 'Medium', 'Low']);
    const mode = prio === 'Critical' ? pick(['Same Day', 'First Class', 'First Class', 'Standard Class']) : prio === 'Low' ? pick(['Standard Class', 'Standard Class', 'Second Class', 'First Class']) : pick(['Second Class', 'Standard Class', 'Standard Class', 'First Class']);
    const shipDays = mode === 'Same Day' ? 0 : mode === 'First Class' ? 2 : mode === 'Second Class' ? 3 : 5;
    const disc = sub === 'Tables' ? pick([0.2, 0.3, 0.4, 0.5]) : country === 'Turkey' || country === 'Nigeria' ? pick([0.4, 0.5, 0.6]) : pick([0, 0, 0, 0.1, 0.2]);
    const sales = Math.round((50 + rnd() * 900) * (cat === 'Technology' ? 1.6 : 1) * (1 + (m >= 11 ? 0.4 : 0)) * 100) / 100;
    const profit = Math.round(sales * (0.28 - disc * 0.9 + (rnd() - 0.5) * 0.1) * 100) / 100;
    const cust = customers[Math.floor(rnd() * rnd() * customers.length)];
    rows.push([i + 1, `ORD-${y}-${10000 + i}`, `${String(d).padStart(2, '0')}-${String(m).padStart(2, '0')}-${y}`, `${String(Math.min(28, d + shipDays)).padStart(2, '0')}-${String(m).padStart(2, '0')}-${y}`, mode, cust, `Customer ${cust.slice(3)}`, pick(['Consumer', 'Consumer', 'Corporate', 'Home Office']), country, market, cat, sub, sales, 1 + Math.floor(rnd() * 6), disc, profit, Math.round(sales * (mode === 'Same Day' ? 0.12 : mode === 'First Class' ? 0.09 : mode === 'Second Class' ? 0.06 : 0.04) * 100) / 100, prio]);
  }
  return rows;
}

