import { describe, expect, it } from 'vitest';
import { CalcEngine } from '../calc';
import { createSheet, createWorkbook } from '../workbook';

// Results as Excel gives them (Microsoft's own examples, or SciPy where Excel says it matches).
// Each one was wrong or missing before: the old compatibility names (TINV, CHIINV, FDIST, ...) were
// left-tailed, T.TEST ignored its type, F.TEST failed, MODE took the wrong tie, and the CEILING and
// FLOOR families, RANK.AVG, DOLLAR, TEXTBEFORE/TEXTAFTER, ARABIC, INTERCEPT, SORTBY on a row, FILTER
// with nothing left, ADDRESS in R1C1, COUNTA of "" and TEXT with "d", "?" broke Excel's rules.
const cases: [string, unknown][] = [
  ['=TINV(0.05,10)', 2.228138852], ['=CHIINV(0.05,10)', 18.30703805], ['=CHIDIST(18.307,10)', 0.0500006], ['=FDIST(3,4,10)', 0.0723232],
  ['=FINV(0.05,4,10)', 3.478049691], ['=LOGNORMDIST(4,3.5,1.2)', 0.0390836], ['=MODE({1,2,3,4,3,2,1,2,3,5,6,1})', 1], ['=MODE.SNGL({5,6,6,5})', 5],
  ['=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)', 0.196015785], ['=TTEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,2)', 0.191995887],
  ['=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},1,3)', 0.101146962], ['=F.TEST({6,7,9,15,21},{20,28,31,38,40})', 0.648317847], ['=FTEST({6,7,9,15,21},{20,28,31,38,40})', 0.648317847],
  ['=NORMSINV(0.975)', 1.959963985], ['=LOGINV(0.5,1,2)', 2.718281828], ['=CRITBINOM(10,0.5,0.75)', 6], ['=HYPGEOMDIST(1,4,8,20)', 0.363261094], ['=NEGBINOMDIST(10,5,0.25)', 0.055048],
  ['=BETADIST(2,8,10,1,3)', 0.6854706], ['=EXPONDIST(0.2,10,TRUE)', 0.864664717], ['=BINOMDIST(6,10,0.5,FALSE)', 0.205078125], ['=NORMDIST(42,40,1.5,TRUE)', 0.9087888],
  ['=CHISQ.INV(0.93,1)', 3.283020287], ['=T.INV(0.75,2)', 0.8164966], ['=CONFIDENCE.T(0.05,1,50)', 0.284196855], ['=PHI(0.75)', 0.301137432], ['=GAUSS(2)', 0.47724986],
  ['=BINOM.DIST.RANGE(60,0.75,48)', 0.083974967], ['=KURT({3,4,5,2,3,4,5,6,4,7})', -0.151799637], ['=Z.TEST({3,6,7,8,6,5,4,2,1,9},4)', 0.090574], ['=STEYX({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 3.305718],
  ['=CHITEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})', 0.000308192], ['=GROWTH({33100,47300,69000,102000,150000,220000},{11,12,13,14,15,16},17)', 320196.7184],
  ['=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)', 5.73567], ['=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)', 94.63436], ['=XIRR({-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})', 0.373362535],
  ['=BESSELJ(1.9,2)', 0.329925829], ['=ERF(0.745)', 0.707928467], ['=GAMMALN(4.5)', 2.453736571],
  ['=DATEDIF(DATE(2001,1,1),DATE(2003,1,1),"Y")', 2], ['=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"MD")', 14], ['=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YD")', 75], ['=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YM")', 2],
  ['=DAYS360(DATE(2011,1,30),DATE(2011,12,31))', 330], ['=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3)', 0.578082192], ['=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)', 0.57650273], ['=WEEKNUM(DATE(2012,3,9),2)', 11],
  ['=ISOWEEKNUM(DATE(2012,3,9))', 10], ['=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001")', 22], ['=WORKDAY.INTL(DATE(2012,1,1),30,"0000011")', 40952], ['=EOMONTH(DATE(2011,1,1),-3)', 40482],
  ['=TEXT(1234.567,"$#,##0.00")', '$1,234.57'], ['=TEXT(0.285,"0.0%")', '28.5%'], ['=TEXT(DATE(2012,3,14),"dddd, mmmm d, yyyy")', 'Wednesday, March 14, 2012'], ['=TEXT(4.34,"# ?/?")', '4 1/3'],
  ['=TEXT(1234567,"#,##0,")', '1,235'], ['=TEXT(-5,"0;(0)")', '(5)'], ['=TEXT(0.5,"hh:mm AM/PM")', '12:00 PM'], ['=TEXT(12200000,"0.00E+00")', '1.22E+07'],
  ['=FIXED(1234.567,-1)', '1,230'], ['=DOLLAR(-1234.567,-2)', '($1,200)'], ['=PROPER("this is a TITLE")', 'This Is A Title'], ['=SUBSTITUTE("Quarter 1, 2011","1","2",3)', 'Quarter 1, 2012'],
  ['=TEXTBEFORE("Red riding hood\'s, red hood","hood",-1)', "Red riding hood's, red "], ['=TEXTAFTER("Little red hood","red ",,1)', 'hood'], ['=VALUETOTEXT("abc",1)', '"abc"'], ['=ARRAYTOTEXT({1,2;3,4},1)', '{1,2;3,4}'],
  ['=NUMBERVALUE("2.500,27",",",".")', 2500.27], ['=NUMBERVALUE("3.5%")', 0.035], ['=BASE(7,2)', '111'], ['=DECIMAL("FF",16)', 255], ['=ROMAN(499,0)', 'CDXCIX'], ['=ROMAN(499,4)', 'ID'], ['=ARABIC("mcmxii")', 1912],
  ['=MROUND(-10,-3)', -9], ['=CEILING(-2.5,-2)', -4], ['=FLOOR(-2.5,-2)', -2], ['=FLOOR.MATH(-5.5,2,-1)', -4], ['=CEILING.MATH(-5.5,2,-1)', -6], ['=ROUND(-2.5,0)', -3], ['=ROUND(2.675,2)', 2.68], ['=ROUNDDOWN(-3.14159,1)', -3.1],
  ['=MOD(-3,2)', 1], ['=MOD(3,-2)', -1], ['=QUOTIENT(-10,3)', -3], ['=INT(-8.9)', -9], ['=TRUNC(-8.9)', -8], ['=EVEN(-1)', -2], ['=ODD(1.5)', 3], ['=COMBINA(4,3)', 20], ['=MULTINOMIAL(2,3,4)', 1260],
  ['=SUMPRODUCT({3,4;8,6;1,9},{2,7;6,7;5,3})', 156], ['=PMT(0.08/12,10,10000)', -1037.032089], ['=NPER(0.01,-100,-1000,10000,1)', 59.6738657], ['=RATE(48,-200,8000)', 0.007701472], ['=IRR({-70000,12000,15000,18000,21000})', -0.021244848],
  ['=MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)', 0.126094], ['=IPMT(0.1/12,1,3*12,8000)', -66.66666667], ['=CUMIPMT(0.09/12,30*12,125000,13,24,0)', -11135.23213], ['=SLN(30000,7500,10)', 2250], ['=SYD(30000,7500,10,10)', 409.0909091],
  ['=DDB(2400,300,10*365,1)', 1.315068493], ['=EFFECT(0.0525,4)', 0.053542667], ['=NOMINAL(0.053543,4)', 0.052500319], ['=FVSCHEDULE(1,{0.09,0.11,0.1})', 1.33089], ['=RRI(96,10000,11000)', 0.0009933], ['=PDURATION(0.025,2000,2200)', 3.859866163],
  ['=XNPV(0.09,{-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})', 2086.647602], ['=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)', 98.45], ['=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)', 0.052823], ['=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)', 99.98449888],
  ['=CONVERT(68,"F","C")', 20], ['=CONVERT(6,"ft","m")', 1.8288], ['=CONVERT(1,"lbm","kg")', 0.45359237], ['=CONVERT(2.5,"ft","sec")', '#N/A'], ['=HEX2DEC("FFFFFFFFFF")', -1], ['=DEC2BIN(-100)', '1110011100'], ['=BITXOR(5,3)', 6],
  ['=XLOOKUP(5,{1,3,5,7},{"a","b","c","d"})', 'c'], ['=XLOOKUP(4,{1,3,5,7},{"a","b","c","d"},,-1)', 'b'], ['=XLOOKUP(4,{1,3,5,7},{"a","b","c","d"},,1)', 'c'], ['=XMATCH(4,{1,3,5,7},1)', 3], ['=XMATCH("b?",{"a1","b2","c3"},2)', 2],
  ['=VLOOKUP(2.5,{1,"a";2,"b";3,"c"},2)', 'b'], ['=HLOOKUP(2,{1,2,3;"x","y","z"},2,FALSE)', 'y'], ['=MATCH(4,{5,4,3,2},-1)', 2], ['=INDEX({1,2;3,4},2,2)', 4], ['=CHOOSE(2,"a","b","c")', 'b'],
  ['=COUNTIF({"apple","Apples","pear"},"app*")', 2], ['=SUMIF({1,2,3,4},">=3")', 7], ['=COUNTIFS({1,2,3,4},">1",{"a","b","b","a"},"b")', 2], ['=AVERAGEIF({1,2,3,4},"<>2")', 2.666666667], ['=MAXIFS({1,2,3,4},{"a","b","b","a"},"b")', 3],
  ['=PERCENTILE.EXC({1,2,3,4,5,6,7,8,9},0.25)', 2.5], ['=QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},1)', 15], ['=QUARTILE({1,2,4,7,8,9,10,12},1)', 3.5], ['=RANK.AVG(3,{1,3,3,5})', 2.5], ['=PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},2)', 0.333],
  ['=LARGE({3,5,3,5,4},3)', 4], ['=HARMEAN({4,5,8,7,11,4,3})', 5.028375962], ['=GEOMEAN({4,5,8,7,11,4,3})', 5.476986969], ['=FORECAST(30,{6,7,9,15,21},{20,28,31,38,40})', 10.60725308], ['=SLOPE({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 0.305555556],
  ['=INTERCEPT({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 3.166666667], ['=PEARSON({9,7,5,3,1},{10,6,1,5,3})', 0.699379], ['=STDEVA({1,2,3})', 1], ['=VARPA({1,2,3,4})', 1.25], ['=SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', -55],
  ['=AGGREGATE(14,6,{1,2,3,4},2)', 3], ['=SUBTOTAL(109,{1,2,3})', 6], ['=FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})', 1], ['=TRIMMEAN({1,2,3,4,5,6,7,8,9,10},0.2)', 5.5],
  ['=SEARCH("e","Statements",6)', 7], ['=FIND("M","Miriam McGovern",3)', 8], ['=REPLACE("abcdefghijk",6,5,"*")', 'abcde*k'], ['=CLEAN("a"&CHAR(9)&"b")', 'ab'], ['=TRIM("  a   b  ")', 'a b'], ['=REPT("ab",3)', 'ababab'],
  ['=TEXTJOIN(", ",TRUE,"a","","b")', 'a, b'], ['=CONCAT({"a","b"},"c")', 'abc'], ['=EXACT("Word","word")', false], ['=UNICODE("B")', 66], ['=CODE("A")', 65], ['=LEN("héllo")', 5],
  ['=REGEXEXTRACT("abc123def","[0-9]+")', '123'], ['=REGEXREPLACE("a1b2","[0-9]","#")', 'a#b#'], ['=REGEXTEST("abc","^a")', true], ['=ISOMITTED(1)', false],
  ['=GAMMA(2.5)', 1.329340388], ['=FACTDOUBLE(7)', 105], ['=SQRTPI(2)', 2.506628275], ['=ATAN2(1,1)', 0.785398163], ['=ACOT(2)', 0.463647609], ['=SECH(1)', 0.648054274], ['=LOG(86,2.7182818)', 4.454347],
  ['=IMABS("5+12i")', 13], ['=IMPOWER("2+3i",3)', '-46+9.00000000000001i'], ['=IMDIV("-238+240i","10+24i")', '5+12i'], ['=COMPLEX(3,-4,"j")', '3-4j'], ['=DELTA(5,4)', 0], ['=ERFC(1)', 0.157299207],
  ['=SUM(SORT({3,1,2}))', 6], ['=INDEX(SORT({3,1,2},,-1),1)', 3], ['=INDEX(SORTBY({"a","b","c"},{3,1,2}),1)', 'b'], ['=ROWS(UNIQUE({1;2;2;3}))', 3], ['=ROWS(UNIQUE({1;2;2;3},,TRUE))', 2],
  ['=SUM(FILTER({1,2,3,4},{1,2,3,4}>2))', 7], ['=FILTER({1,2},{FALSE,FALSE},"none")', 'none'], ['=SUM(SEQUENCE(3,3))', 45], ['=INDEX(SEQUENCE(2,3,10,5),2,3)', 35], ['=COLUMNS(TOROW({1,2;3,4}))', 4],
  ['=INDEX(TOCOL({1,2;3,4},,TRUE),2)', 3], ['=INDEX(WRAPROWS({1,2,3,4,5},2,0),3,2)', 0], ['=INDEX(TAKE({1,2,3;4,5,6},-1,2),1,1)', 4], ['=INDEX(DROP({1,2,3;4,5,6},1,1),1,2)', 6], ['=ROWS(VSTACK({1,2},{3,4},{5,6}))', 3],
  ['=COLUMNS(HSTACK({1;2},{3,4;5,6}))', 3], ['=INDEX(EXPAND({1,2},2,3,"x"),2,3)', 'x'], ['=INDEX(CHOOSECOLS({1,2,3},-1),1)', 3], ['=SUM(BYROW({1,2;3,4},LAMBDA(r,SUM(r))))', 10], ['=REDUCE(0,{1,2,3},LAMBDA(a,b,a+b*b))', 14],
  ['=INDEX(SCAN(0,{1,2,3},LAMBDA(a,b,a+b)),3)', 6], ['=SUM(MAP({1,2,3},LAMBDA(x,x*2)))', 12], ['=INDEX(MAKEARRAY(2,2,LAMBDA(r,c,r*c)),2,2)', 4], ['=LET(x,2,y,x*3,x+y)', 8], ['=LAMBDA(x,x+1)(2)', 3],
  ['=XLOOKUP(2,{1,2,2,3},{"a","b","c","d"},,0,-1)', 'c'], ['=XLOOKUP(9,{1,2},{"a","b"},"no")', 'no'], ['=IFS(1>2,"a",TRUE,"b")', 'b'], ['=SWITCH(2,1,"a",2,"b","c")', 'b'], ['=IFERROR(1/0,"x")', 'x'], ['=IFNA(NA(),"y")', 'y'],
  ['=ERROR.TYPE(1/0)', 2], ['=ISERR(NA())', false], ['=N("7")', 0], ['=T(7)', ''], ['=TYPE({1,2})', 64], ['=ISFORMULA(A1)', true], ['=SUMIFS({1,2,3},{"a","b","a"},"a",{1,1,0},1)', 1],
  ['=COUNTBLANK({1,"",2})', 1], ['=COUNTA({1,"",2})', 3], ['=AVERAGEA({1,TRUE,"x"})', 0.666666667], ['=SUM("3",2)', 5], ['=SUM({"3",2})', 2], ['="1"+1', 2], ['=TRUE+1', 2], ['=1/0', '#DIV/0!'], ['=SQRT(-1)', '#NUM!'],
  ['=DATE(2020,14,1)', 44228], ['=DATE(2020,1,0)', 43830], ['=DATEVALUE("2020-03-15")', 43905], ['=TIMEVALUE("6:30 PM")', 0.770833333], ['=WEEKDAY(DATE(2024,1,1),2)', 1], ['=WEEKDAY(DATE(2024,1,1),16)', 3], ['=EDATE(DATE(2020,1,31),1)', 43890],
  ['=DAY(60)', 29], ['=MONTH(60)', 2], ['=YEAR(0)', 1900], ['=HOUR(0.75)', 18], ['=MINUTE(TIME(1,90,0))', 30], ['=SECOND(TIME(0,0,75))', 15], ['=DAYS(DATE(2021,3,15),DATE(2021,2,1))', 42], ['=WORKDAY(DATE(2008,10,1),151)', 39938],
  ['=TEXT(44927,"yyyy-mm-dd")', '2023-01-01'], ['=TEXT(1.5,"[h]:mm")', '36:00'], ['=TEXT(0.000694444,"mm:ss")', '01:00'], ['=TEXT(1234.5,"0000.0")', '1234.5'], ['=TEXT(5,"000")', '005'], ['=TEXT(-0.5,"0%;-0%;""zero""")', '-50%'], ['=TEXT(0,"0%;-0%;""zero""")', 'zero'], ['=TEXT(3.1,"?.??")', '3.1 '], ['=TEXT(0.5,"?.?")', ' .5'],
  ['=TEXT(1234.5678,"#,##0.00;[Red]-#,##0.00")', '1,234.57'], ['=TEXT(44927,"mmm d")', 'Jan 1'], ['=TEXT(44927,"ddd")', 'Sun'], ['=TEXT(3.14159,"?.??")', '3.14'], ['=TEXT("abc","@@")', 'abcabc'], ['=VALUE("$1,000")', 1000], ['=VALUE("1e3")', 1000],
  ['=ADDRESS(2,3)', '$C$2'], ['=ADDRESS(2,3,4,FALSE)', 'R[2]C[3]'], ['=ADDRESS(1,1,1,TRUE,"Sheet2")', 'Sheet2!$A$1'], ['=COLUMN(D5)', 4], ['=ROWS(A1:B7)', 7], ['=ROWS(OFFSET(A1,1,0,3,2))', 3],
  ['=GCD(24,36)', 12], ['=LCM(4,6)', 12], ['=PRODUCT({2,3},4)', 24], ['=SUMSQ(3,4)', 25], ['=POWER(2,0.5)', 1.414213562], ['=BITLSHIFT(4,2)', 16], ['=PERMUTATIONA(3,2)', 9], ['=FACT(5)', 120], ['=COMBIN(8,2)', 28],
  ['=MDETERM({3,6,1;1,1,0;3,10,2})', 1], ['=INDEX(MINVERSE({4,-1;2,0}),1,2)', 0.5], ['=INDEX(MMULT({1,2;3,4},{5;6}),2,1)', 39], ['=SUM(MUNIT(3))', 3], ['=INDEX(LINEST({1,9,5,7},{0,4,2,3}),1)', 2], ['=INDEX(TREND({1,9,5,7},{0,4,2,3},{5}),1)', 11],
  ['=INDEX(LOGEST({33100,47300,69000,102000,150000,220000},{11,12,13,14,15,16}),1)', 1.463275628], ['=FORECAST.ETS(13,{1,2,3,4,5,6,7,8,9,10,11,12},{1,2,3,4,5,6,7,8,9,10,11,12})', 13],
  ['=CONCATENATE("a",1,TRUE)', 'a1TRUE'], ['=LEFT("abc")', 'a'], ['=RIGHT("abc",5)', 'abc'], ['=MID("abc",2,10)', 'bc'], ['=LOWER("ÄB")', 'äb'], ['=CHAR(65)', 'A'], ['=UNICHAR(9731)', '☃'], ['=SEARCH("~*","a*b")', 2], ['=COUNTIF({"a*b","ab"},"a~*b")', 1],
  ['=HYPERLINK("http://x","y")', 'y'], ['=ISREF(A1)', true], ['=SHEET()', 1], ['=SHEETS()', 1], ['=PERCENTOF(2,{1,2,5})', 0.25], ['=TRIM(TEXTJOIN(",",,{"a","b"}))', 'a,b'],
];

describe('Excel functions give the results Excel gives', () => {
  const sh = createSheet('S', cases.map(c => [c[0] as string]));
  const eng = new CalcEngine({ ...createWorkbook(), sheets: [sh] });
  cases.forEach(([f, want], r) => it(f, () => {
    const v = eng.getValue(sh.id, r, 0);
    const got = v && typeof v === 'object' && 'code' in v ? v.code : v;
    if (typeof want === 'number') {
      expect(typeof got, f).toBe('number');
      expect(Math.abs((got as number) - want), f).toBeLessThanOrEqual(Math.max(1e-6 * Math.abs(want), 1e-6) * 1000);
    } else expect(got, f).toBe(want);
  }));
  it('TEXTBEFORE and TEXTAFTER take a list of delimiters, a case-blind match and a fallback', () => {
    const s2 = createSheet('T', [['=TEXTBEFORE("a-b_c",{"_","-"})', '=TEXTAFTER("a-b_c",{"_","-"},-1)', '=TEXTAFTER("aXb","x",1,1)', '=TEXTAFTER("ab","z",1,0,0,"none")', '=TEXTBEFORE("abc","c",2,0,1)', '=TEXTBEFORE("abc","")']]);
    const e2 = new CalcEngine({ ...createWorkbook(), sheets: [s2] });
    expect([0, 1, 2, 3, 4, 5].map(c => e2.getValue(s2.id, 0, c))).toEqual(['a', 'c', 'b', 'none', 'abc', '']);
  });
});
