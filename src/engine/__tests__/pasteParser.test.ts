import { it, expect, describe } from 'vitest';
import { parsePastedData, createWorkbookFromPastedData, addSheetFromPastedData, detectTopicSections, topicGrid } from '../../io/pasteParser';
import { createWorkbook } from '../workbook';

describe('pasteParser', () => {
  it('parses user email example 1 (repeated headers and interleaved candidate + role)', () => {
    const sample1 = `f the candidate

Roll Applied(As mentioned on JDs)
Preference 1

Name of the candidate

Roll Applied(As mentioned on JDs)
Preference 1

Name of the candidate

Roll Applied(As mentioned on JDs)
Preference 1

Name of the candidate

Roll Applied(As mentioned on JDs)
Preference 1

Aashish Desai

Associate Consultant  - Analytics

Divanshi Jain

Associate Consultant Financial Services Risk Consulting (FSRM)

Nandini Modgil

Associate Consultant (Tech Assurance -Tech Risk)

Shounak Jawle

Associate Consultant  - Analytics

Abhideep Sahni

Associate Consultant - AI & Digital Engineering

Diya Agarwal

Associate Consultant Financial Services Risk Consulting (FSRM)

Neelansh Singhal

Associate Consultant Financial Services Risk Consulting (FSRM)`;

    const res = parsePastedData(sample1);
    expect(res.detectedFormat).toContain('Email Shortlist');
    expect(res.headers.length).toBe(2);
    expect(res.headers[0]).toContain('Candidate Name');
    expect(res.headers[1]).toContain('Role');
    expect(res.rows.length).toBe(7);
    expect(res.rows[0][0]).toBe('Aashish Desai');
    expect(res.rows[0][1]).toBe('Associate Consultant  - Analytics');
    expect(res.rows[1][0]).toBe('Divanshi Jain');
    expect(res.rows[2][0]).toBe('Nandini Modgil');
  });

  it('parses user example 2 (profile header followed by candidate names)', () => {
    const sample2 = `Profile 1 - Online Assessment Shortlist
Aashish Desai
Aryan Baheti
Kinjal Maheshwari
Priyansh Kasliwal
Shreyansh Jain
Abhinav Katiyar
Ashay Patil
Krish Pajwani
Priyanshu Padhi
Shriniwas Ahirrao`;

    const res = parsePastedData(sample2);
    expect(res.detectedFormat).toBe('Profile Shortlist');
    expect(res.title).toContain('Profile 1 - Online Assessment Shortlist');
    expect(res.headers).toEqual(['Candidate Name']);
    expect(res.rows.length).toBe(10);
    expect(res.rows[0][0]).toBe('Aashish Desai');
    expect(res.rows[9][0]).toBe('Shriniwas Ahirrao');
  });

  it('parses multi-profile shortlists into combined table with category column', () => {
    const multiProfile = `Profile 1 - Online Assessment Shortlist
Aashish Desai
Aryan Baheti

Profile 2 - Technical Interview Shortlist
Divanshi Jain
Nandini Modgil`;

    const res = parsePastedData(multiProfile);
    expect(res.detectedFormat).toBe('Multi-Profile Shortlist');
    expect(res.headers).toEqual(['Candidate Name', 'Profile / Category']);
    expect(res.rows.length).toBe(4);
    expect(res.rows[0]).toEqual(['Aashish Desai', 'Profile 1 - Online Assessment Shortlist']);
    expect(res.rows[2]).toEqual(['Divanshi Jain', 'Profile 2 - Technical Interview Shortlist']);
  });

  it('parses tab-separated data from web / excel clipboard', () => {
    const tsv = `Candidate Name\tRole\tScore
Aashish Desai\tAnalytics\t95
Divanshi Jain\tFSRM\t92`;

    const res = parsePastedData(tsv);
    expect(res.detectedFormat).toContain('Tab-separated');
    expect(res.headers).toEqual(['Candidate Name', 'Role', 'Score']);
    expect(res.rows.length).toBe(2);
    expect(res.rows[0]).toEqual(['Aashish Desai', 'Analytics', 95]);
  });

  it('parses key-value pairs', () => {
    const kv = `Name: Aashish Desai
Role: Analytics
Score: 95

Name: Divanshi Jain
Role: FSRM
Score: 92`;

    const res = parsePastedData(kv);
    expect(res.detectedFormat).toBe('Key-Value Records');
    expect(res.headers).toContain('Name');
    expect(res.headers).toContain('Role');
    expect(res.headers).toContain('Score');
    expect(res.rows.length).toBe(2);
  });

  it('parses inline dash separated lines', () => {
    const inline = `Aashish Desai - Associate Consultant - Analytics
Divanshi Jain - Associate Consultant (FSRM)
Nandini Modgil - Associate Consultant (Tech Assurance)`;

    const res = parsePastedData(inline);
    expect(res.detectedFormat).toContain('Separated by "-"');
    expect(res.rows.length).toBe(3);
    expect(res.rows[0][0]).toBe('Aashish Desai');
    expect(res.rows[0][1]).toBe('Associate Consultant - Analytics');
  });

  it('cleans email envelope (greetings and signatures)', () => {
    const email = `Dear Students,
Greetings!
Please find below the shortlist:

Aashish Desai - Analytics
Divanshi Jain - FSRM

Thanks & Regards,
Placement Committee`;

    const res = parsePastedData(email);
    expect(res.rows.length).toBe(2);
    expect(res.rows[0][0]).toBe('Aashish Desai');
  });

  it('creates workbook with table and autoformats', () => {
    const sample = `Profile 1 - Shortlist
Aashish Desai
Divanshi Jain`;
    const parsed = parsePastedData(sample);
    const wb = createWorkbookFromPastedData(parsed);

    expect(wb.sheets.length).toBe(1);
    expect(wb.tables.length).toBe(1);
    expect(wb.tables[0].name).toBe('Shortlist');
    expect(wb.sheets[0].rows.length).toBe(3); // 1 header + 2 rows
    expect(wb.sheets[0].rows[0][0]).toBe('Candidate Name');
    expect(wb.sheets[0].rows[1][0]).toBe('Aashish Desai');
  });

  it('adds sheet to existing workbook', () => {
    const initialWb = createWorkbook('My Workbook');
    const parsed = parsePastedData(`Name,Role\nAashish,Analytics\nDivanshi,FSRM`);
    expect(parsed.headers).toEqual(['Name', 'Role']);
    const { wb, sheetId } = addSheetFromPastedData(initialWb, parsed);

    expect(wb.sheets.length).toBe(2);
    const newSheet = wb.sheets.find(s => s.id === sheetId);
    expect(newSheet).toBeDefined();
    expect(wb.tables.length).toBe(1);
  });
});

describe('a table pasted one cell per line', () => {
  it('puts the headings and rows back into their columns', () => {
    const t = 'Sr. No.\n\nProgram\n\nCurrent Sem -AY 26-27\n\n1\n\nMBA (Tech) (Info. Tech)\n\nSem IX\n\n2\n\nMBA (Tech) (Elec & Telecomm.)\n\nSem IX\n\n3\n\nMBA (Tech) (Computer)\n\nSem IX\n\n4\n\nMBA (Tech) (Artificial Intelligence)\n\nSem IX\n\n5\n\nMBA (Tech) (Data Science)\n\nSem IX ';
    const r = parsePastedData(t);
    expect(r.headers).toEqual(['Sr. No.', 'Program', 'Current Sem -AY 26-27']);
    expect(r.rows).toHaveLength(5);
    expect(r.rows[4]).toEqual([5, 'MBA (Tech) (Data Science)', 'Sem IX']);
    expect(parsePastedData('Name\nAge\nCity\nAnn\n31\nPune\nBob\n42\nDelhi').rows).toEqual([['Ann', 31, 'Pune'], ['Bob', 42, 'Delhi']]);
  });

  it('leaves a plain list of names as one column', () => {
    expect(parsePastedData('Ann Lee\nBob Ray\nCy Fox\nDan Po').rows).toEqual([['Ann Lee'], ['Bob Ray'], ['Cy Fox'], ['Dan Po']]);
  });
});

describe('delimited text and numbers people paste', () => {
  it('reads a CSV with quoted commas and grouped numbers', () => {
    const r = parsePastedData('Name,City,Amount\n"Shah, Ravi",Pune,"1,200"\nAsha,"Mumbai",300');
    expect(r.headers).toEqual(['Name', 'City', 'Amount']);
    expect(r.rows).toEqual([['Shah, Ravi', 'Pune', 1200], ['Asha', 'Mumbai', 300]]);
  });

  it('reads semicolon files with European decimals', () => {
    const r = parsePastedData('Name;Amount\nRavi;1.200,50\nAsha;300,00');
    expect(r.rows).toEqual([['Ravi', 1200.5], ['Asha', 300]]);
  });

  it('turns currency, Indian grouping and bracketed negatives into numbers', () => {
    const r = parsePastedData('Item\tPrice\tChange\nPen\t₹1,20,000\t(1,234)\nBook\t$45.50\t-5\nCode\t007\t0');
    expect(r.rows).toEqual([['Pen', 120000, -1234], ['Book', 45.5, -5], ['Code', '007', 0]]);
  });

  it('keeps line breaks inside a quoted cell', () => {
    expect(parsePastedData('Name\tNote\nRavi\t"line one\nline two"\nAsha\tok').rows).toEqual([['Ravi', 'line one\nline two'], ['Asha', 'ok']]);
  });

  it('reads columns lined up with spaces', () => {
    const r = parsePastedData('Name    Age   City\nRavi    30    Pune\nAsha    25    New Delhi');
    expect(r.headers).toEqual(['Name', 'Age', 'City']);
    expect(r.rows[1]).toEqual(['Asha', 25, 'New Delhi']);
  });

  it('finds a CSV inside an email', () => {
    const r = parsePastedData('Hi team,\nName,Score\nRavi,90\nAsha,85\nThanks & Regards,\nOps');
    expect(r.headers).toEqual(['Name', 'Score']);
    expect(r.rows).toEqual([['Ravi', 90], ['Asha', 85]]);
  });

  it('calls a plain list items, not candidates', () => {
    const r = parsePastedData('apple\nbanana\ncherry');
    expect(r.headers).toEqual(['Item']);
    expect(r.rows).toEqual([['apple'], ['banana'], ['cherry']]);
  });
});

describe('notes with several topics', () => {
  it('puts each topic in its own column, heading on top', () => {
    const r = parsePastedData('Fruits\nApple\nBanana\nMango\n\nVegetables:\nCarrot\nPotato');
    expect(r.detectedFormat).toBe('Topics as Columns');
    expect(r.headers).toEqual(['Fruits', 'Vegetables']);
    expect(r.rows).toEqual([['Apple', 'Carrot'], ['Banana', 'Potato'], ['Mango', null]]);
  });

  it('reads markdown headings with bullets', () => {
    const r = parsePastedData('## Team A\n- Ravi\n- Asha\n\n## Team B\n* Kiran\n* Meera\n* Joseph');
    expect(r.headers).toEqual(['Team A', 'Team B']);
    expect(r.rows).toEqual([['Ravi', 'Kiran'], ['Asha', 'Meera'], [null, 'Joseph']]);
  });

  it('reads numbered items, bold and ALL-CAPS headings, with no blank lines', () => {
    const r = parsePastedData('Pending tasks:\n1. Call vendor\n2. Book hall\nDone:\n1) Send invite\n**Ideas**\na) Quiz night');
    expect(r.headers).toEqual(['Pending tasks', 'Done', 'Ideas']);
    expect(r.rows).toEqual([['Call vendor', 'Send invite', 'Quiz night'], ['Book hall', null, null]]);
    const caps = parsePastedData('TEAM A\nRavi Kumar\nAsha Rao\n\nTEAM B\nKiran Shah');
    expect(caps.headers).toEqual(['TEAM A', 'TEAM B']);
    expect(caps.rows).toEqual([['Ravi Kumar', 'Kiran Shah'], ['Asha Rao', null]]);
  });

  it('pads uneven sections and keeps a title line above the topics', () => {
    const r = parsePastedData('Weekly notes\n\nNorth:\n- Pune\n\nSouth:\n- Chennai\n- Bengaluru\n- Kochi\n\nEast:\n- Kolkata\n- Patna');
    expect(r.title).toBe('Weekly notes');
    expect(r.headers).toEqual(['North', 'South', 'East']);
    expect(r.rows).toEqual([['Pune', 'Chennai', 'Kolkata'], [null, 'Bengaluru', 'Patna'], [null, 'Kochi', null]]);
  });

  it('reads headings over indented items', () => {
    const r = parsePastedData('1. North\n    a) Pune\n    b) Nashik\n2. South\n    a) Chennai');
    expect(r.headers).toEqual(['North', 'South']);
    expect(r.rows).toEqual([['Pune', 'Chennai'], ['Nashik', null]]);
  });

  it('keeps a topic that is a table as a table', () => {
    const t = detectTopicSections('Sales\nRegion\tAmount\nNorth\t10\nSouth\t20\n\nContacts:\nName: Ravi\nPhone: 98200\n\nNotes:\n- call back');
    expect(t?.sections.map(s => s.heading)).toEqual(['Sales', 'Contacts', 'Notes']);
    expect(topicGrid(t!)).toEqual([
      ['Sales', '', '', 'Contacts', '', '', 'Notes'],
      ['Region', 'Amount', '', 'Name', 'Phone', '', 'call back'],
      ['North', '10', '', 'Ravi', '98200', '', ''],
      ['South', '20', '', '', '', '', ''],
    ]);
    const r = parsePastedData('Sales\nRegion,Amount\nNorth,10\nSouth,20\n\nCosts\nItem,Amount\nRent,5');
    expect(r.headers).toEqual(['Sales - Region', 'Sales - Amount', 'Costs - Item', 'Costs - Amount']);
    expect(r.rows).toEqual([['North', 10, 'Rent', 5], ['South', 20, null, null]]);
  });

  it('leaves a plain list, a list split by blank lines and a nested list alone', () => {
    expect(parsePastedData('Apple\nBanana\nMango\nCarrot').rows).toEqual([['Apple'], ['Banana'], ['Mango'], ['Carrot']]);
    expect(detectTopicSections('Ann Lee\nBob Ray\nCy Fox\n\nDan Po\nEd Wu\nFay Li')).toBeNull();
    expect(detectTopicSections('- Buy milk\n  - 2 litres\n- Call mom\n- Pay rent')).toBeNull();
    expect(detectTopicSections('1. Apple\n2. Banana\n3. Mango')).toBeNull();
  });

  it('does not touch tab-separated or CSV pastes', () => {
    const tsv = parsePastedData('Name\tScore\nRavi\t90\nAsha\t85');
    expect(tsv.detectedFormat).toContain('Tab-separated');
    expect(tsv.rows).toEqual([['Ravi', 90], ['Asha', 85]]);
    const csv = parsePastedData('Name,City,Score\nRavi,Pune,90\nAsha,Delhi,85');
    expect(csv.detectedFormat).toBe('Comma-separated (CSV)');
    expect(csv.rows).toEqual([['Ravi', 'Pune', 90], ['Asha', 'Delhi', 85]]);
    expect(detectTopicSections('Name\tScore\nRavi\t90\n\nAsha\t85')).toBeNull();
  });
});

