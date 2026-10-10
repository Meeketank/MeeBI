import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { FUNCTION_HELP } from '../formula/help';
import { detectLanguage } from '../formula/functions-365';
import { cellImage, imageCss } from '../cellImage';
import { Matrix } from '../formula/evaluator';
import type { Workbook } from '../types';

// Every worksheet function in Excel 365 (Microsoft's alphabetical list, current channel, 2026).
const EXCEL_365 = `ABS ACCRINT ACCRINTM ACOS ACOSH ACOT ACOTH ADDRESS AGGREGATE AMORDEGRC AMORLINC AND ARABIC AREAS ARRAYTOTEXT ASC ASIN ASINH ATAN ATAN2 ATANH
AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BAHTTEXT BASE BESSELI BESSELJ BESSELK BESSELY BETA.DIST BETA.INV BETADIST BETAINV BIN2DEC BIN2HEX BIN2OCT
BINOM.DIST BINOM.DIST.RANGE BINOM.INV BINOMDIST BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CALL CEILING CEILING.MATH CEILING.PRECISE CELL CHAR
CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHITEST CHOOSE CHOOSECOLS CHOOSEROWS CLEAN CODE COLUMN COLUMNS COMBIN COMBINA
COMPLEX CONCAT CONCATENATE CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT COPILOT CORREL COS COSH COT COTH COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COUPDAYBS
COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD COVAR COVARIANCE.P COVARIANCE.S CRITBINOM CSC CSCH CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER
CUBESET CUBESETCOUNT CUBEVALUE CUMIPMT CUMPRINC DATE DATEDIF DATEVALUE DAVERAGE DAY DAYS DAYS360 DB DBCS DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX DEC2OCT DECIMAL
DEGREES DELTA DETECTLANGUAGE DEVSQ DGET DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR DPRODUCT DROP DSTDEV DSTDEVP DSUM DURATION DVAR DVARP ECMA.CEILING EDATE EFFECT
ENCODEURL EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EUROCONVERT EVEN EXACT EXP EXPAND EXPON.DIST EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST
FACT FACTDOUBLE FALSE FDIST FIELDVALUE FILTER FILTERXML FIND FINDB FINV FISHER FISHERINV FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FORECAST FORECAST.ETS
FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT FREQUENCY FTEST FV FVSCHEDULE GAMMA GAMMA.DIST GAMMA.INV GAMMADIST
GAMMAINV GAMMALN GAMMALN.PRECISE GAUSS GCD GEOMEAN GESTEP GETPIVOTDATA GROUPBY GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR HSTACK HYPERLINK HYPGEOM.DIST
HYPGEOMDIST IF IFERROR IFNA IFS IMABS IMAGE IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPORTCSV IMPORTTEXT
IMPOWER IMPRODUCT IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMSUM IMTAN INDEX INDIRECT INFO INT INTERCEPT INTRATE IPMT IRR ISBLANK ISERR ISERROR ISEVEN
ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING ISODD ISOMITTED ISOWEEKNUM ISPMT ISREF ISTEXT JIS KURT LAMBDA LARGE LCM LEFT LEFTB LEN LENB LET LINEST
LN LOG LOG10 LOGEST LOGINV LOGNORM.DIST LOGNORM.INV LOGNORMDIST LOOKUP LOWER MAKEARRAY MAP MATCH MAX MAXA MAXIFS MDETERM MDURATION MEDIAN MID MIDB MIN MINA
MINIFS MINUTE MINVERSE MIRR MMULT MOD MODE MODE.MULT MODE.SNGL MONTH MROUND MULTINOMIAL MUNIT N NA NEGBINOM.DIST NEGBINOMDIST NETWORKDAYS NETWORKDAYS.INTL
NOMINAL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST NORMINV NORMSDIST NORMSINV NOT NOW NPER NPV NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD ODDFPRICE
ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PDURATION PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC PERMUT
PERMUTATIONA PHI PHONETIC PI PIVOTBY PMT POISSON POISSON.DIST POWER PPMT PRICE PRICEDISC PRICEMAT PROB PRODUCT PROPER PV PY QUARTILE QUARTILE.EXC QUARTILE.INC
QUOTIENT RADIANS RAND RANDARRAY RANDBETWEEN RANK RANK.AVG RANK.EQ RATE RECEIVED REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST REGISTER.ID REPLACE REPLACEB REPT
RIGHT RIGHTB ROMAN ROUND ROUNDDOWN ROUNDUP ROW ROWS RRI RSQ RTD SCAN SEARCH SEARCHB SEC SECH SECOND SEQUENCE SERIESSUM SHEET SHEETS SIGN SIN SINH SKEW SKEW.P
SLN SLOPE SMALL SORT SORTBY SQRT SQRTPI STANDARDIZE STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA STEYX STOCKHISTORY SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS
SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 SWITCH SYD T T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TDIST
TEXT TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TIME TIMEVALUE TINV TOCOL TODAY TOROW TRANSLATE TRANSPOSE TREND TRIM TRIMMEAN TRIMRANGE TRUE TRUNC TTEST TYPE
UNICHAR UNICODE UNIQUE UPPER VALUE VALUETOTEXT VAR VAR.P VAR.S VARA VARP VARPA VDB VLOOKUP VSTACK WEBSERVICE WEEKDAY WEEKNUM WEIBULL WEIBULL.DIST WORKDAY
WORKDAY.INTL WRAPCOLS WRAPROWS XIRR XLOOKUP XMATCH XNPV XOR YEAR YEARFRAC YIELD YIELDDISC YIELDMAT Z.TEST ZTEST`.split(/\s+/).filter(Boolean);

// functions that need a service MeeBI does not call; they answer #N/A and say why
const OFFLINE = new Set(['CALL', 'REGISTER.ID', 'RTD', 'STOCKHISTORY', 'WEBSERVICE', 'TRANSLATE', 'COPILOT', 'FIELDVALUE', 'PY', 'IMPORTCSV', 'IMPORTTEXT',
  'CUBEKPIMEMBER', 'CUBEMEMBER', 'CUBEMEMBERPROPERTY', 'CUBERANKEDMEMBER', 'CUBESET', 'CUBESETCOUNT', 'CUBEVALUE']);

function engine(rows: unknown[][] = []) {
  const wb: Workbook = { ...createWorkbook(), sheets: [createSheet('S', rows as never)] };
  const e = new CalcEngine(wb);
  const sid = wb.sheets[0].id;
  const ev = (f: string) => { const r = e.evaluateFormula(f, sid, 50, 50); return r instanceof Matrix ? r.rows : r; };
  return { e, sid, ev, wb };
}

describe('Excel 365 function list', () => {
  it('has every function, each with help', () => {
    const { ev } = engine();
    const missing: string[] = [];
    for (const f of EXCEL_365) {
      const a = ev(`=${f}(1)`) as { code?: string }, b = ev(`=${f}()`) as { code?: string };
      if (a?.code === '#NAME?' && b?.code === '#NAME?') missing.push(f);
    }
    expect(missing).toEqual([]);
    expect(EXCEL_365.filter(f => !FUNCTION_HELP[f])).toEqual([]);
    expect(EXCEL_365.length).toBeGreaterThan(500);
  });

  it('explains the ones that need an online service', () => {
    const { ev } = engine();
    for (const f of OFFLINE) {
      const r = ev(`=${f}("a")`) as { code?: string; detail?: string };
      expect(r?.code, f).toBe('#N/A');
      expect(r?.detail, f).toBeTruthy();
    }
  });

  it('runs the newest functions', () => {
    const { ev } = engine([['Region', 'Units'], ['North', 5], ['South', 3], ['North', 2], [null, null]]);
    expect(ev('=GROUPBY(A2:A4,B2:B4,SUM)')).toEqual([['North', 7], ['South', 3], ['Total', 10]]);
    const pv = ev('=PIVOTBY(A2:A4,A2:A4,B2:B4,SUM)') as unknown[][];
    expect(pv[0]).toEqual(['', 'North', 'South', 'Total']);
    expect(ev('=ROWS(TRIMRANGE(A1:B10))')).toBe(4);
    expect(ev('=REGEXTEST("abc-123","\\d+")')).toBe(true);
    expect(ev('=REGEXEXTRACT("abc-123","\\d+")')).toBe('123');
    expect(ev('=REGEXREPLACE("a1b2","\\d","#")')).toBe('a#b#');
    expect(ev('=PERCENTOF(B2:B3,B2:B4)')).toBe(0.8);
    expect(ev('=IMAGE("https://example.com/logo.png","Logo")')).toBe('Logo');
    expect(ev('=ECMA.CEILING(4.3,2)')).toBe(6);
    expect(ev('=DETECTLANGUAGE("Bonjour, je suis très content de vous voir")')).toBe('fr');
  });

  it('runs LET, LAMBDA and the LAMBDA helpers', () => {
    const { ev } = engine();
    expect(ev('=LET(x,2,y,x*3,x+y)')).toBe(8);
    expect(ev('=LAMBDA(a,b,a*b)(3,4)')).toBe(12);
    expect(ev('=MAP({1;2;3},LAMBDA(v,v*10))')).toEqual([[10], [20], [30]]);
    expect(ev('=REDUCE(0,{1,2,3,4},LAMBDA(acc,v,acc+v))')).toBe(10);
    expect(ev('=SCAN(0,{1,2,3},LAMBDA(acc,v,acc+v))')).toEqual([[1, 3, 6]]);
    expect(ev('=MAKEARRAY(2,3,LAMBDA(r,c,r*c))')).toEqual([[1, 2, 3], [2, 4, 6]]);
    expect(ev('=BYROW({1,2;3,4},LAMBDA(r,SUM(r)))')).toEqual([[3], [7]]);
    expect(ev('=BYCOL({1,2;3,4},LAMBDA(c,SUM(c)))')).toEqual([[4, 6]]);
    expect(ev('=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5)')).toBe(5);
  });

  it('calls named LAMBDAs from the Name Manager', () => {
    const wb: Workbook = { ...createWorkbook(), sheets: [createSheet('S', [[4, '=Hyp(3,A1)', '=Fact2(5)']])], names: [{ name: 'Hyp', ref: 'LAMBDA(a,b,SQRT(a^2+b^2))' }, { name: 'Fact2', ref: 'LAMBDA(n,IF(n<=1,1,n*Fact2(n-1)))' }] };
    const e = new CalcEngine(wb);
    expect(e.getValue(wb.sheets[0].id, 0, 1)).toBe(5);
    expect(e.getValue(wb.sheets[0].id, 0, 2)).toBe(120);
  });

  it('draws IMAGE pictures in their cells', () => {
    const { e, sid } = engine([['https://example.com/a.png', 40]]);
    const ev = (f: string) => e.evaluateFormula(f, sid, 0, 2);
    expect(cellImage('=IMAGE(A1,"Logo",3,B1,60)', ev)).toEqual({ src: 'https://example.com/a.png', alt: 'Logo', sizing: 3, height: 40, width: 60 });
    expect(cellImage('=IMAGE("data:image/png;base64,AAAA")', ev)).toMatchObject({ sizing: 0, alt: '' });
    expect(cellImage('=IMAGE("file:///etc/passwd")', ev)).toBeNull();
    expect(cellImage('=SUM(1)', ev)).toBeNull();
    expect(imageCss({ src: '', alt: '', sizing: 0 }, 100, 20)).toMatchObject({ maxWidth: 98, maxHeight: 18, objectFit: 'contain' });
  });

  it('detects languages offline', () => {
    expect(detectLanguage('The quick brown fox jumps over the lazy dog and runs away')).toBe('en');
    expect(detectLanguage('Der Hund ist nicht sehr groß und die Katze auch nicht')).toBe('de');
    expect(detectLanguage('¿Dónde está la estación de tren? Gracias')).toBe('es');
    expect(detectLanguage('Eu não sei se você está em casa')).toBe('pt');
    expect(detectLanguage('नमस्ते आप कैसे हैं')).toBe('hi');
    expect(detectLanguage('今日は良い天気ですね')).toBe('ja');
    expect(detectLanguage('你好，世界')).toBe('zh-Hans');
    expect(detectLanguage('Привет, как дела?')).toBe('ru');
    expect(detectLanguage('مرحبا كيف حالك')).toBe('ar');
    expect(detectLanguage('123')).toBe(null);
  });
});
