// One sentence to a business kit. Runs on the device, no network. The same file is copied into MeeCut and MeeBI
// (keep the three identical) so every Mee app reads the same kit from the link hash: #kit=<base64url json>.
export interface Kit {
  v: 1; name: string; type: string; city: string; tagline: string;
  palette: { primary: string; accent: string; soft: string };
  /** what the shop sells or offers, as category names the owner will edit */
  items: string[];
  /** the word for a customer's request: order, booking, enquiry */
  request: 'order' | 'booking' | 'enquiry';
  /** short lines for a promo video */
  promo: string[];
}
interface Kind { id: string; label: string; words: RegExp; items: string[]; request: Kit['request']; palette: Kit['palette']; tagline: string }
const K = (id: string, label: string, words: RegExp, items: string[], request: Kit['request'], primary: string, accent: string, soft: string, tagline: string): Kind =>
  ({ id, label, words, items, request, palette: { primary, accent, soft }, tagline });
export const KINDS: Kind[] = [
  K('bakery', 'Bakery', /\b(bakery|baker|bakes?|baking|cakes?|pastr(?:y|ies)|bread)\b/i, ['Cakes', 'Breads', 'Pastries', 'Cookies', 'Custom order'], 'order', '#b45309', '#f59e0b', '#fef3c7', 'Baked fresh, every day'),
  K('cafe', 'Cafe', /\b(caf[eé]|coffee|tea (?:shop|stall)|chai)\b/i, ['Hot drinks', 'Cold drinks', 'Snacks', 'Desserts'], 'order', '#7c2d12', '#ea580c', '#ffedd5', 'Your daily cup'),
  K('restaurant', 'Restaurant', /\b(restaurants?|dhaba|hotel|kitchen|tiffin|catering|caterer|food|biryani|pizza)\b/i, ['Starters', 'Main course', 'Breads and rice', 'Desserts', 'Drinks'], 'order', '#b91c1c', '#f97316', '#fee2e2', 'Good food, made with care'),
  K('salon', 'Salon', /\b(salon|parlou?r|barber|beauty|spa|makeup|mehndi|nail)\b/i, ['Haircut', 'Colour', 'Facial', 'Makeup', 'Spa'], 'booking', '#be185d', '#ec4899', '#fce7f3', 'Look good, feel good'),
  K('gym', 'Gym', /\b(gym|fitness|yoga|zumba|trainer|pilates|martial)\b/i, ['Membership', 'Personal training', 'Group class', 'Trial session'], 'enquiry', '#15803d', '#22c55e', '#dcfce7', 'Stronger every week'),
  K('tutor', 'Classes', /\b(tutor|tuition|coaching|classes|teach(?:er|es|ing)?|academy|school|institute|trainer)\b/i, ['Class booking', 'Demo class', 'Course enquiry'], 'booking', '#1d4ed8', '#3b82f6', '#dbeafe', 'Learn with confidence'),
  K('clinic', 'Clinic', /\b(clinic|doctor|dentist|dental|physio|therapist|hospital|pharmacy|vet)\b/i, ['Consultation', 'Follow-up', 'Check-up'], 'booking', '#0e7490', '#06b6d4', '#cffafe', 'Care that listens'),
  K('boutique', 'Boutique', /\b(boutique|clothes|clothing|garments?|fashion|saree|tailor|jewell?ery|shop|store|retail)\b/i, ['New arrivals', 'Ethnic wear', 'Western wear', 'Accessories', 'Custom stitching'], 'order', '#6d28d9', '#a855f7', '#ede9fe', 'Made to be worn'),
  K('services', 'Services', /\b(plumb\w*|electric\w*|repair\w*|clean\w*|carpent\w*|painter|mechanic|photograph\w*|studio|freelanc\w*|consult\w*|agency|design\w*)\b/i, ['Service visit', 'Quote request', 'Annual contract'], 'enquiry', '#0f766e', '#14b8a6', '#ccfbf1', 'Done right, on time'),
];
const GENERIC: Kind = K('business', 'Business', /$^/, ['Product', 'Service', 'Custom request'], 'enquiry', '#4338ca', '#6366f1', '#e0e7ff', 'Welcome');
const title = (s: string) => s.trim().replace(/\s+/g, ' ').split(' ').map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');
const cut = /\b(?:in|at|near|from|based in|located in)\s+([A-Za-z][A-Za-z .'-]{1,30}?)(?=$|[.,;!?]|\s+(?:and|where|since|with|for|that|which|called|named)\b)/i;
const named = /\b(?:called|named|name is|it'?s|brand is)\s+["“']?([A-Za-z0-9][A-Za-z0-9 &'.-]{1,40}?)["”']?(?=$|[.,;!?]|\s+(?:in|at|and|where|near)\b)/i;

/** Reads a sentence such as "I run a bakery in Pune called Sweet Crumbs". Never throws; falls back to a generic kit. */
export function readBusiness(sentence: string): Kit {
  const s = sentence.trim().slice(0, 400);
  const kind = KINDS.find(k => k.words.test(s)) ?? GENERIC;
  const city = title((s.match(cut)?.[1] ?? '').replace(/\.$/, ''));
  const given = s.match(named)?.[1]?.trim();
  const name = given ? title(given) : [city, kind.label].filter(Boolean).join(' ') || 'My Business';
  const items = kind.items.slice();
  return {
    v: 1, name, type: kind.id, city, tagline: kind.tagline, palette: kind.palette, items, request: kind.request,
    promo: [name, kind.tagline, city ? `Find us in ${city}` : 'Visit us today', items.slice(0, 3).join('  ·  '), kind.request === 'order' ? 'Order now' : kind.request === 'booking' ? 'Book your slot' : 'Get in touch'],
  };
}

const b64 = (s: string) => btoa(String.fromCharCode(...new TextEncoder().encode(s))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64 = (s: string) => new TextDecoder().decode(Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0)));
export const kitToHash = (k: Kit) => `#kit=${b64(JSON.stringify(k))}`;
/** Reads and checks a kit from a link hash. Returns null for anything that is not a well-formed kit (never trust the link). */
export function kitFromHash(hash: string): Kit | null {
  try {
    const m = /[#&]kit=([A-Za-z0-9_-]+)/.exec(hash); if (!m) return null;
    const k = JSON.parse(unb64(m[1]!)); const hex = (x: unknown) => typeof x === 'string' && /^#[0-9a-fA-F]{6}$/.test(x);
    const str = (x: unknown, n: number) => typeof x === 'string' && x.length <= n;
    if (k?.v !== 1 || !str(k.name, 80) || !str(k.type, 20) || !str(k.city, 60) || !str(k.tagline, 120)) return null;
    if (!hex(k.palette?.primary) || !hex(k.palette?.accent) || !hex(k.palette?.soft)) return null;
    if (!Array.isArray(k.items) || k.items.length > 12 || !k.items.every((x: unknown) => str(x, 60))) return null;
    if (!Array.isArray(k.promo) || k.promo.length > 12 || !k.promo.every((x: unknown) => str(x, 120))) return null;
    if (!['order', 'booking', 'enquiry'].includes(k.request)) return null;
    return k as Kit;
  } catch { return null; }
}
