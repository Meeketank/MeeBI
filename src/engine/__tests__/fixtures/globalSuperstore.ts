// Made-up order lines shaped like the Global Superstore teaching file (Jan 2022 to Dec 2025,
// 7 markets, the same columns and the same traps: Order IDs reused across customers, Region
// names repeated across markets, product names with a trailing space, Postal Code mostly blank).
// Patterns are planted so answers can be checked:
//  - sales grow every year, profit grows slower
//  - margins fall with discount and turn negative in the 21-40% band
//  - Tables lose money everywhere; Furniture loses money in EMEA and Africa
//  - Second Class misses its delivery target far more often than other ship modes in every market

let seed = 2026;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const serial = (t: number) => Math.round((t - Date.UTC(1899, 11, 30)) / 86400000);
const DAY = 86400000;

const PLACES: [string, string, string, string, string][] = [
  // city, state, country, market, region
  ['New York City', 'New York', 'United States', 'US', 'East'], ['Los Angeles', 'California', 'United States', 'US', 'West'],
  ['Houston', 'Texas', 'United States', 'US', 'Central'], ['Atlanta', 'Georgia', 'United States', 'US', 'South'],
  ['Toronto', 'Ontario', 'Canada', 'Canada', 'Canada'], ['Vancouver', 'British Columbia', 'Canada', 'Canada', 'Canada'],
  ['Paris', 'Ile-de-France', 'France', 'EU', 'Central'], ['Berlin', 'Berlin', 'Germany', 'EU', 'Central'],
  ['London', 'England', 'United Kingdom', 'EU', 'North'], ['Madrid', 'Madrid', 'Spain', 'EU', 'South'], ['Rome', 'Lazio', 'Italy', 'EU', 'South'],
  ['Istanbul', 'Istanbul', 'Turkey', 'EMEA', 'EMEA'], ['Tehran', 'Tehran', 'Iran', 'EMEA', 'EMEA'],
  ['Lagos', 'Lagos', 'Nigeria', 'Africa', 'Africa'], ['Cairo', 'Cairo', 'Egypt', 'Africa', 'Africa'], ['Johannesburg', 'Gauteng', 'South Africa', 'Africa', 'Africa'],
  ['Mumbai', 'Maharashtra', 'India', 'APAC', 'Central Asia'], ['Shanghai', 'Shanghai', 'China', 'APAC', 'North Asia'],
  ['Sydney', 'New South Wales', 'Australia', 'APAC', 'Oceania'], ['Jakarta', 'Jakarta', 'Indonesia', 'APAC', 'Southeast Asia'],
  ['Mexico City', 'Distrito Federal', 'Mexico', 'LATAM', 'North'], ['Sao Paulo', 'Sao Paulo', 'Brazil', 'LATAM', 'South'], ['Guatemala City', 'Guatemala', 'Guatemala', 'LATAM', 'Central'],
];
const SUBS: [string, string, number][] = [
  ['Tables', 'Furniture', 900], ['Chairs', 'Furniture', 500], ['Bookcases', 'Furniture', 600], ['Furnishings', 'Furniture', 120],
  ['Phones', 'Technology', 700], ['Copiers', 'Technology', 1100], ['Machines', 'Technology', 800], ['Accessories', 'Technology', 250],
  ['Binders', 'Office Supplies', 60], ['Paper', 'Office Supplies', 40], ['Storage', 'Office Supplies', 220], ['Art', 'Office Supplies', 50],
  ['Appliances', 'Office Supplies', 400], ['Labels', 'Office Supplies', 25], ['Envelopes', 'Office Supplies', 45], ['Fasteners', 'Office Supplies', 20], ['Supplies', 'Office Supplies', 70],
];
const BRANDS = ['Hon', 'Bretford', 'Apple', 'Samsung', 'Cisco', 'Canon', 'Avery', 'Eldon', 'Fellowes', 'Novimex', 'Stanley', 'Acco'];
const TARGET: Record<string, number> = { 'Same Day': 1, 'First Class': 5, 'Second Class': 9, 'Standard Class': 15 };

export const SUPERSTORE_HEADERS = ['Row ID', 'Order ID', 'Order Date', 'Ship Date', 'Delivery Date', 'Ship Mode', 'Customer ID', 'Customer Name', 'Segment', 'City', 'State', 'Country', 'Postal Code', 'Market', 'Region', 'Product ID', 'Product Name', 'Category', 'Sub-Category', 'Sales', 'Quantity', 'Discount', 'Profit', 'Shipping Cost', 'Order Priority'];

/** About `orders` orders of 1 to 4 lines each, as rows with a heading row first. Dates are Excel serials. */
export function globalSuperstore(orders = 2500): unknown[][] {
  seed = 2026;
  const rows: unknown[][] = [SUPERSTORE_HEADERS];
  const customers = Array.from({ length: 600 }, (_, k) => {
    const first = pick(['Aaron', 'Maria', 'Ravi', 'Chen', 'Fatima', 'John', 'Lucia', 'Omar', 'Priya', 'Sven', 'Yuki', 'Zoe']);
    const last = pick(['Bergman', 'Garcia', 'Patel', 'Wong', 'Hassan', 'Smith', 'Rossi', 'Ali', 'Nair', 'Larsen', 'Sato', 'King']);
    return { id: `${first[0]}${last[0]}-${10000 + k * 7}`, name: `${first} ${last}`, seg: pick(['Consumer', 'Consumer', 'Consumer', 'Corporate', 'Corporate', 'Home Office']), place: pick(PLACES) };
  });
  // products: some names end with a space, some IDs carry two names
  const products = Array.from({ length: 160 }, (_, k) => {
    const [sub, cat, price] = SUBS[k % SUBS.length];
    const name = `${pick(BRANDS)} ${sub.replace(/s$/, '')} ${100 + k}${k === 3 || k === 40 || k === 77 ? ' ' : ''}`;
    return { id: `${cat.slice(0, 3).toUpperCase()}-${sub.slice(0, 2).toUpperCase()}-${10000 + (k % 150)}`, name, sub, cat, price: price * (0.6 + rnd() * 0.8) };
  });
  let rowId = 1;
  for (let o = 0; o < orders; o++) {
    const u = rnd(), y = u < 0.2 ? 2022 : u < 0.43 ? 2023 : u < 0.69 ? 2024 : 2025;   // more orders each year
    const t = Date.UTC(y, Math.floor(rnd() * 12), 1 + Math.floor(rnd() * 28));
    const cust = pick(customers);
    const [city, state, country, market, region] = cust.place;
    const prio = pick(['Critical', 'High', 'High', 'Medium', 'Medium', 'Medium', 'Low']);
    const mode = prio === 'Critical' ? pick(['Same Day', 'First Class', 'First Class']) : prio === 'High' ? pick(['First Class', 'Second Class', 'Standard Class']) : pick(['Second Class', 'Standard Class', 'Standard Class', 'Standard Class']);
    const shipDays = mode === 'Same Day' ? 0 : mode === 'First Class' ? 1 + Math.floor(rnd() * 3) : mode === 'Second Class' ? 2 + Math.floor(rnd() * 3) : 4 + Math.floor(rnd() * 3);
    // transit: Second Class runs over its 9 day target about a third of the time, in every market
    const transit = mode === 'Same Day' ? (rnd() < 0.05 ? 1 : 0) : mode === 'First Class' ? 1 + Math.floor(rnd() * 4) : mode === 'Second Class' ? 3 + Math.floor(rnd() * 7) : 4 + Math.floor(rnd() * 9);
    const orderId = `${country.slice(0, 2).toUpperCase()}-${y}-${100000 + (o % 2300)}`;   // reused across customers
    const lines = 1 + Math.floor(rnd() * rnd() * 4);
    for (let l = 0; l < lines; l++) {
      const p = pick(products);
      const qty = 1 + Math.floor(rnd() * 6);
      const heavy = market === 'EMEA' || market === 'Africa' || country === 'Turkey';
      const disc = p.sub === 'Tables' ? pick([0.2, 0.3, 0.4, 0.5]) : heavy ? pick([0, 0.2, 0.4, 0.5, 0.6]) : pick([0, 0, 0, 0.1, 0.15, 0.2, 0.3]);
      const growth = 1 + (y - 2022) * 0.12;
      const sales = Math.round(p.price * qty * (1 - disc) * growth * (0.85 + rnd() * 0.3) * 100) / 100;
      const base = p.cat === 'Technology' ? 0.3 : p.cat === 'Office Supplies' ? 0.26 : 0.22;
      // profit grows slower than sales: the margin drifts down each year
      const margin = base - (p.sub === 'Tables' ? 0.15 : 0) - disc * 1.05 - (y - 2022) * 0.012 + (rnd() - 0.5) * 0.12;
      const profit = Math.round(sales * margin * 100) / 100;
      rows.push([rowId++, orderId, serial(t), serial(t + shipDays * DAY), serial(t + (shipDays + transit) * DAY), mode, cust.id, cust.name, cust.seg, city, state, country,
        country === 'United States' ? (rnd() < 0.5 ? '02134' : String(10000 + Math.floor(rnd() * 89999))) : null, market, region, p.id, p.name, p.cat, p.sub, sales, qty, disc, profit,
        Math.round(sales * (mode === 'Same Day' ? 0.14 : mode === 'First Class' ? 0.1 : mode === 'Second Class' ? 0.07 : 0.05) * 100) / 100, prio]);
    }
  }
  return rows;
}

export { TARGET as SUPERSTORE_TARGET_DAYS };
