// =============================================================================
// AutoSheet-API | Enterprise Helpdesk Automation
// Freshservice Webhook + RingCentral AI → Google Sheets + Groq LLM
// =============================================================================

// ── CONSTANTS ─────────────────────────────────────────────────────────────────

const SHEET_NAME        = 'AutoSheet-API';
const REFERENCE_SHEET   = 'Reference';
const GROQ_API_KEY      = '<YOUR_GROQ_API_KEY_HERE>'; // ← SECURITY: Never hardcode in public repos
const FRESHSERVICE_BASE = 'https://<YOUR_TENANT>.freshservice.com/a/tickets/';

// Sheet names for secondary outputs
const SHEET_TECHNICIANS = 'Technicians';
const SHEET_ORDERS      = 'Replacements/Orders';
const SHEET_CALL_DATA   = 'Call Data';
const SHEET_DASHBOARD   = 'Call Dashboard';

// Col indices in AutoSheet-API (1-indexed)
const COL_STORE    = 1;   
const COL_TASK     = 2;   
const COL_TICKET   = 3;   
const COL_STATUS   = 4;   
const COL_PRIORITY = 5;   
const COL_AGENT    = 6;   
const COL_DATE     = 7;   
const COL_CONTACT  = 8;   
const COL_EXT      = 9;   
const COL_SUMMARY  = 10;  
const COL_NOTES    = 11;  
const COL_ACTION   = 12;  
const COL_FULLTEXT = 13;  
const COL_RAWID    = 14;  
const COL_BODY     = 15;  

// Model rotator — cycles on 429 TPM errors
const GROQ_MODELS = [
  'llama-3.1-8b-instant',
  'llama-3.3-70b-versatile',
  'mixtral-8x7b-32768',
  'gemma2-9b-it',
];

// Action Tab dropdown values that trigger Pass 2
const ACTION_BOOK_TECH = 'Book Tech';
const ACTION_ORDER     = 'Order';
const ACTION_AUTH      = 'Authorise';
const ACTION_AUTH_REP  = 'Authorise Replacement';

// ── ENTRY POINT (Webhook) ─────────────────────────────────────────────────────

function doPost(e) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  const lock  = LockService.getScriptLock();

  try {
    lock.waitLock(15000);

    const contents = JSON.parse(e.postData.contents);
    const data     = contents.ticket;
    if (!data) return respond('No ticket data');

    const requesterEmail = (data.requester && data.requester.email) || '';
    const isRingCentral  = requesterEmail.toLowerCase().includes('ringcentral');

    return isRingCentral
      ? handleCall(data, ss, sheet)
      : handleTicket(data, ss, sheet);

  } catch (err) {
    console.error('doPost error: ' + err.message);
    try { sheet.getRange('Z2').setValue('Last Error: ' + err.toString()); } catch(_) {}
    return respond('Error: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

// ── REFERENCE DATA LOADER ─────────────────────────────────────────────────────

function loadReference(ss) {
  const ref  = ss.getSheetByName(REFERENCE_SHEET);
  const rows = ref.getDataRange().getValues();

  const stores   = [];
  const agents   = [];
  const taskList = [];

  for (let i = 1; i < rows.length; i++) {
    const [rawNum, name, prefix, agentName, agentExt, task] = rows[i];

    const numStr  = rawNum    ? String(rawNum).trim()    : '';
    const nameStr = name      ? String(name).trim()      : '';
    const pfxStr  = prefix    ? String(prefix).trim()    : '';
    const agtStr  = agentName ? String(agentName).trim() : '';
    const extStr  = agentExt  ? String(agentExt).trim()  : '';
    const taskStr = task      ? String(task).trim()      : '';

    if (numStr && nameStr) {
      const paddedNum = padStoreNumber(numStr);
      stores.push({
        num:         paddedNum,
        name:        nameStr,
        prefix:      pfxStr,
        displayName: paddedNum + ' ' + nameStr,
      });
    }

    if (agtStr) agents.push({ name: agtStr, ext: extStr });
    if (taskStr) taskList.push(taskStr);
  }

  return { stores, agents, taskList };
}

function padStoreNumber(raw) {
  return /^\d+$/.test(raw) ? raw.padStart(2, '0') : raw;
}

// ── NORMAL TICKET HANDLER ─────────────────────────────────────────────────────

function handleTicket(data, ss, sheet) {
  const rawTicketId    = (data.id || '').toString();
  const numericId      = rawTicketId.replace(/\D/g, '');
  const subject        = data.subject          || '';
  const description    = data.description_text || data.description || '';
  const latestComment  = data.latest_comment   || '';
  const priority       = parsePriority(data.priority);
  const responderName  = (data.responder && data.responder.name)  || '';
  const requesterName  = (data.requester && data.requester.name)  || '';
  const requesterEmail = (data.requester && data.requester.email) || '';
  const formattedDate  = Utilities.formatDate(new Date(), 'GMT+11', 'dd/MM/yyyy');

  const { agents, taskList } = loadReference(ss);
  const agentNames = agents.map(a => a.name);

  const strippedDesc    = stripSignature(description,   agentNames);
  const strippedComment = stripSignature(latestComment, agentNames);
  const combined  = subject + ' ' + strippedDesc + ' ' + strippedComment;
  const rawText   = combined.replace(/(\r\n|\n|\r)/gm, ' ').replace(/\s+/g, ' ').trim();
  const fullText  = rawText.toLowerCase()
    .replace(/this email and any attachments.*?confidential/gi, '');

  const dataRange        = sheet.getRange('C:M').getValues();
  const isExactDuplicate = dataRange.some(row =>
    (row[0] == '#' + rawTicketId || row[0] == rawTicketId) && row[10] == fullText
  );
  if (isExactDuplicate) {
    return respond('Duplicate - Skipping');
  }

  const aiResult = callGroqTicket({
    subject,
    description:   strippedDesc.substring(0, 1000),
    latestComment: strippedComment.substring(0, 300),
    taskList,
  });

  const ticketLink = `=HYPERLINK("${FRESHSERVICE_BASE}${numericId}", "#${rawTicketId}")`;

  const storeSearchText = (subject + ' ' + description).toLowerCase()
    .replace(/this email and any attachments.*?confidential/gi, '');

  sheet.appendRow([
    '',               // A
    aiResult.task,    // B
    ticketLink,       // C
    'Complete',       // D
    priority,         // E
    responderName,    // F
    formattedDate,    // G
    requesterName,    // H
    requesterEmail,   // I
    aiResult.summary, // J
    '',               // K
    '',               // L
    fullText,         // M
    rawTicketId,      // N
    storeSearchText,  // O
  ]);

  const newRow = sheet.getLastRow();
  sheet.getRange(newRow, 1, 1, 15).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  sheet.getRange(newRow, COL_STORE).setFormula(
    `=IFERROR(` +
      `INDEX(Reference!$A$2:$A$150,MATCH(TRUE,` +
        `INDEX(ISNUMBER(SEARCH(Reference!$B$2:$B$150,O${newRow})),0),0))` +
      `&" "&` +
      `INDEX(Reference!$B$2:$B$150,MATCH(TRUE,` +
        `INDEX(ISNUMBER(SEARCH(Reference!$B$2:$B$150,O${newRow})),0),0))` +
    `,"Manual Store Check")`
  );

  sheet.hideColumns(COL_FULLTEXT, 3);
  return respond('OK');
}

// ── RINGCENTRAL CALL HANDLER ──────────────────────────────────────────────────

function handleCall(data, ss, sheet) {
  const subject       = data.subject          || '';
  const latestComment = data.latest_comment   || '';
  const priority      = parsePriority(data.priority);
  const responderName = (data.responder && data.responder.name) || '';
  const createdAt     = data.created_at       || '';   
  const formattedDate = Utilities.formatDate(new Date(), 'GMT+11', 'dd/MM/yyyy');

  const rawDescription = data.description_text || data.description || '';
  const description    = stripRingCentralFooter(rawDescription);

  const { stores, agents, taskList } = loadReference(ss);
  const agentNames = agents.map(a => a.name);

  const strippedDesc    = stripSignature(description,   agentNames);
  const strippedComment = stripSignature(latestComment, agentNames);
  const combined  = subject + ' ' + strippedDesc + ' ' + strippedComment;
  const rawText   = combined.replace(/(\r\n|\n|\r)/gm, ' ').replace(/\s+/g, ' ').trim();
  const fullText  = rawText.toLowerCase()
    .replace(/this email and any attachments.*?confidential/gi, '');

  const dataRange        = sheet.getRange('C:M').getValues();
  const isExactDuplicate = dataRange.some(row => row[0] == 'CALL' && row[10] == fullText);
  if (isExactDuplicate) {
    return respond('Duplicate - Skipping');
  }

  let callerExt    = '';
  let isMobileCall = false;
  let rawStoreName = '';

  const callHeaderMatch = subject.match(/your call with\s+(.+?)\s+on\s+/i);
  if (callHeaderMatch) {
    const headerChunk = callHeaderMatch[1].trim();
    const normalisedChunk = headerChunk.replace(/^\+61\s*/, '0');
    const leadingDigits   = normalisedChunk.match(/^[\(\s]*(\d[\d\s\(\)\-]*?)(?:\s*[-–]\s*[A-Za-z]|\s+[A-Za-z]|$)/);

    if (leadingDigits) {
      const digitsOnly = leadingDigits[1].replace(/\D/g, '');
      if (digitsOnly.length > 5) {
        isMobileCall = true;
        callerExt    = digitsOnly; 
      } else if (digitsOnly.length >= 4) {
        callerExt = digitsOnly;      
      }
    } else {
      const pureDigits = normalisedChunk.replace(/\D/g, '');
      if      (pureDigits.length > 5) { isMobileCall = true; callerExt = pureDigits; }
      else if (pureDigits.length >= 4) { callerExt = pureDigits; }
    }

    const nameAfterExt = headerChunk.match(/^\+?\(?[\d\s\)\-]+\)?\s*[-–]?\s*([A-Za-z].+?)(?:\s+\d+\s*$|\s*$)/);
    if (nameAfterExt) rawStoreName = nameAfterExt[1].trim();
  }

  let resolvedStore = isMobileCall ? '00 Corporate HQ' : 'Manual Store Check';

  if (!isMobileCall) {
    if (rawStoreName) {
      const sorted = [...stores].sort((a, b) => b.name.length - a.name.length);
      for (const store of sorted) {
        const suburb = store.name.toLowerCase();
        if (rawStoreName.toLowerCase().includes(suburb) ||
            suburb.includes(rawStoreName.toLowerCase())) {
          resolvedStore = store.displayName;
          break;
        }
      }
    }
    if (resolvedStore === 'Manual Store Check' && callerExt) {
      const prefixesToTry = callerExt.length >= 5
        ? [callerExt.substring(0, 3), callerExt.substring(0, 2)]
        : [callerExt.substring(0, 2)];
      outerPrefix:
      for (const prefix of prefixesToTry) {
        for (const store of stores) {
          if (store.prefix && store.prefix === prefix) {
            resolvedStore = store.displayName;
            break outerPrefix;
          }
        }
      }
    }
  }

  let resolvedAgent = '';
  const extMentions = rawText.match(/\b(\d{4,5})\b/g) || [];
  outerAgent:
  for (const mention of extMentions) {
    for (const agent of agents) {
      if (agent.ext && agent.ext === mention && agent.name) {
        resolvedAgent = agent.name;
        break outerAgent;
      }
    }
  }
  if (!resolvedAgent) {
    for (const agent of agents) {
      if (!agent.name) continue;
      if (fullText.includes(agent.name.toLowerCase())) { resolvedAgent = agent.name; break; }
      const fn = agent.name.split(' ')[0].toLowerCase();
      if (fn.length > 2 && fullText.includes(fn)) { resolvedAgent = agent.name; break; }
    }
  }

  if (rawStoreName) {
    rawStoreName = rawStoreName
      .replace(/corp\s+it\s+support/gi, '')
      .replace(/\b\d{4,}\b/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  const RC_NOISE_PHRASES = ['corp it support', 'it support', 'corp it'];
  const SKIP_WORDS = new Set([
    'corp','support','recap','tasks','ethernet','usb','teamviewer','powered','ringcentral',
    'retailer','monday','tuesday','wednesday','thursday','friday',
    'saturday','sunday','january','february','march','april','june',
    'july','august','september','october','november','december',
    'australia','dear','here','this','none','view','transcript','copyright',
    'notes','call','calls','email','address','confirmed','contacted',
    'please','thank','hello','hi','the','and','for','with','your',
  ]);
  const agentNamesLower = agentNames.map(n => n.toLowerCase());
  let contactName = '';

  if (isMobileCall) {
    contactName = 'Mobile Number';
  } else {
    const recapRaw = strippedDesc.match(/Recap([\s\S]+?)(?:Tasks|\u2197)/i);
    const recapText = recapRaw ? recapRaw[1] : '';

    if (recapText) {
      const rcWords = recapText.split(/\s+/);
      outerContact:
      for (let i = 0; i < rcWords.length - 1; i++) {
        const raw1 = rcWords[i].replace(/[^a-zA-Z]/g, '');
        const raw2 = rcWords[i + 1].replace(/[^a-zA-Z]/g, '');
        if (raw1.length < 2 || raw2.length < 2) continue;
        if (raw1[0] !== raw1[0].toUpperCase() || raw2[0] !== raw2[0].toUpperCase()) continue;

        const w1 = raw1.toLowerCase();
        const w2 = raw2.toLowerCase();
        const fullName = w1 + ' ' + w2;

        const isAgent = agentNamesLower.some(a => a === fullName || a.includes(fullName) || fullName.includes(a));
        if (isAgent) continue;

        const isRcNoise = RC_NOISE_PHRASES.some(p => p === fullName || fullName.startsWith(p) || p.startsWith(fullName));
        if (isRcNoise) continue;

        if (SKIP_WORDS.has(w1) || SKIP_WORDS.has(w2)) continue;

        contactName = raw1.charAt(0).toUpperCase() + raw1.slice(1).toLowerCase() + ' ' +
                      raw2.charAt(0).toUpperCase() + raw2.slice(1).toLowerCase();
        break outerContact;
      }
    }
  }

  const timeMatch = subject.match(/\b(\d{1,2}:\d{2}(?:\s*[AaPp][Mm])?)\s*$/);
  const callTime  = timeMatch ? timeMatch[1].trim() : '';

  let callMinutes = '';
  if (callTime && createdAt) {
    try {
      const tParts = callTime.match(/(\d{1,2}):(\d{2})(?:\s*([AaPp][Mm]))?/);
      if (tParts) {
        let startH   = parseInt(tParts[1]);
        const startM = parseInt(tParts[2]);
        const ampm   = (tParts[3] || '').toUpperCase();
        if (ampm === 'PM' && startH < 12) startH += 12;
        if (ampm === 'AM' && startH === 12) startH = 0;
        const callStartMins = (startH * 60 + startM) % 1440;

        const resolvedDate    = new Date(createdAt);
        const resolvedUTCMins = resolvedDate.getUTCHours() * 60 + resolvedDate.getUTCMinutes();

        const offsets = [10, 11, 0];  
        for (const offset of offsets) {
          const resolvedLocalMins = (resolvedUTCMins + offset * 60) % 1440;
          let diff = resolvedLocalMins - callStartMins - 1;
          if (diff < 0) diff += 1440;
          if (diff > 0 && diff <= 45 && diff % 60 !== 0) {
            callMinutes = diff;
            break;
          }
        }
      }
    } catch (durErr) {
      console.error('[Duration] Error: ' + durErr.message);
    }
  }
  if (callMinutes === '') callMinutes = 1; 

  const introMatch = rawText.match(/The call involved\s+(.+?)(?:Recap|↗|$)/i);
  const introText  = introMatch ? introMatch[1].trim() : '';

  const aiResult = callGroqCall({
    storeName: rawStoreName,
    agentName: responderName,
    intro:     introText || rawText.substring(0, 500),
    fullText:  rawText.substring(0, 800),
    taskList,
  });

  const callBodyForPass2 = strippedDesc.substring(0, 1200);

  sheet.appendRow([
    resolvedStore,    
    aiResult.task,    
    'CALL',           
    'Complete',       
    priority,         
    resolvedAgent,    
    formattedDate,    
    contactName,      
    callerExt,        
    aiResult.summary, 
    '',               
    '',               
    fullText,         
    '',               
    callBodyForPass2, 
  ]);

  const newRow = sheet.getLastRow();
  sheet.getRange(newRow, 1, 1, 15).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.hideColumns(COL_FULLTEXT, 3); 

  logCallData(ss, {
    store:      resolvedStore,
    agent:      resolvedAgent || responderName,
    contact:    contactName,
    extension:  callerExt,
    task:       aiResult.task,
    callTime,
    callMinutes,
    date:       formattedDate,
    summary:    aiResult.summary,
  });

  return respond('OK');
}

// ── CALL DATA LOGGER ──────────────────────────────────────────────────────────

function logCallData(ss, { store, agent, contact, extension, task, callTime, callMinutes, date, summary }) {
  let cdSheet = ss.getSheetByName(SHEET_CALL_DATA);
  if (!cdSheet) {
    cdSheet = ss.insertSheet(SHEET_CALL_DATA);
    cdSheet.appendRow(['Store','Agent','Contact','Extension','Task','Time','Duration (Minutes)','Date','Summary']);
    cdSheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#4A90D9').setFontColor('#FFFFFF');
  }
  cdSheet.appendRow([store, agent, contact, extension, task, callTime, callMinutes || 1, date, summary]);
}

// ── ACTION TAB: onEdit TRIGGER (Pass 2) ───────────────────────────────────────

function onEdit(e) { onEditActionTab(e); }  

function onEditActionTab(e) {
  const range  = e.range;
  const sheet  = range.getSheet();
  if (sheet.getName() !== SHEET_NAME) return;
  if (range.getColumn() !== COL_ACTION) return;

  const row    = range.getRow();
  if (row <= 1) return; 

  const value  = (e.value || '').trim();
  const validActions = [ACTION_BOOK_TECH, ACTION_ORDER, ACTION_AUTH, ACTION_AUTH_REP];
  if (!validActions.includes(value)) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const rowData    = sheet.getRange(row, 1, 1, COL_BODY).getValues()[0];
  const store      = rowData[COL_STORE    - 1];
  const task       = rowData[COL_TASK     - 1];
  const ticketCell = sheet.getRange(row, COL_TICKET);
  const ticketVal  = ticketCell.getValue();   
  const agent      = rowData[COL_AGENT    - 1];
  const date       = rowData[COL_DATE     - 1];
  const summary    = rowData[COL_SUMMARY  - 1]; 
  const bodyText   = rowData[COL_BODY     - 1]; 

  const hwItems = extractHardwareDetails(String(bodyText));
  if (hwItems.length === 0) {
    hwItems.push({ item: '', qty: 1, sn: '', notes: String(bodyText).substring(0, 200) });
  }

  const guardCell = sheet.getRange(row, 16);  
  const guardVal  = guardCell.getValue();
  const guardKey  = value + '|' + row;
  if (String(guardVal) === guardKey) {
    return;
  }
  
  guardCell.setValue(guardKey);
  sheet.hideColumns(16, 1);

  try {
    if (value === ACTION_BOOK_TECH) {
      for (const hwResult of hwItems) {
        routeToTechnicians(ss, { store, agent, date, ticketVal, task, hwResult, summary });
      }
    } else {
      const status = (value === ACTION_AUTH || value === ACTION_AUTH_REP)
        ? 'Approved'
        : 'Not Ordered';
      for (const hwResult of hwItems) {
        routeToOrders(ss, { store, ticketVal, agent, hwResult, status, actionType: value, summary });
      }
    }
  } catch (err) {
    console.error('[onEdit] Error routing row ' + row + ': ' + err.message);
    guardCell.setValue('');  
  }
}

// ── Route: Secondary Sheets ──────────────────────────────────────────────────

function routeToTechnicians(ss, { store, agent, date, ticketVal, task, hwResult, summary }) {
  const techSheet = ss.getSheetByName(SHEET_TECHNICIANS);
  if (!techSheet) return;
  techSheet.appendRow([
    store, agent, date, '', task, ticketVal,
    hwResult.item || '', hwResult.sn   || '', 'Not Booked', '', hwResult.error || '',
    summary || hwResult.notes || '',
  ]);
}

function routeToOrders(ss, { store, ticketVal, agent, hwResult, status, actionType, summary }) {
  const ordSheet = ss.getSheetByName(SHEET_ORDERS);
  if (!ordSheet) return;
  const today = Utilities.formatDate(new Date(), 'GMT+11', 'dd/MM/yyyy');
  ordSheet.appendRow([
    store, ticketVal, agent, hwResult.item || '', hwResult.qty  || '',
    today, status, summary || hwResult.notes || '',
  ]);
}

// ── Pass 2 AI: hardware detail extraction ─────────────────────────────────────

function extractHardwareDetails(bodyText) {
  const snippet = bodyText.substring(0, 1500);
  const prompt  =
    `You are an IT hardware analyst for an Enterprise Retailer. Extract replacement/order details from the support text below.\n` +
    `Return ONLY valid JSON — no markdown, no explanation.\n\n` +
    `RULES:\n` +
    `- "items" is an ARRAY. If multiple DIFFERENT physical items need ordering, return one object per item.\n` +
    `- If only one item, return a single-element array.\n` +
    `- "item": full descriptive name including brand/model. Be specific.\n` +
    `- "qty": quantity as an integer. DEFAULT TO 1 if not explicitly stated.\n` +
    `- "sn": serial number if mentioned, otherwise empty string.\n` +
    `- "notes": 1-2 sentences explaining WHY this item needs replacing. Include relevant context.\n\n` +
    `TEXT:\n${snippet}\n\n` +
    `Return exactly this JSON:\n` +
    `{\n  "items": [\n    {\n      "item": "Name",\n      "qty": 1,\n      "sn": "serial",\n      "notes": "Reason"\n    }\n  ]\n}`;

  const raw = groqRequest(prompt, '{"items":[]}');

  try {
    const cleaned = raw.replace(/```json\n?/g, '').replace(/```\n?/g, '').trim();
    const parsed  = JSON.parse(cleaned);
    const items   = Array.isArray(parsed.items) ? parsed.items : [];

    return items.map(i => ({
      item:  (String(i.item  || '')).trim(),
      qty:   i.qty && parseInt(i.qty) > 0 ? parseInt(i.qty) : 1,
      sn:    (String(i.sn    || '')).trim(),
      notes: (String(i.notes || '')).trim(),
    })).filter(i => i.item !== '');   

  } catch (err) {
    console.error('[extractHardwareDetails] Parse error');
    return [];  
  }
}

// ── DASHBOARD ARCHIVE (nightly) ───────────────────────────────────────────────

function archiveDailyDashboard() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName(SHEET_DASHBOARD);
  if (!dash) return; 

  const LIVE_START    = 3;   
  const LIVE_END      = 7;   
  const LIVE_COLS     = 5;   
  const ARCHIVE_START = 13;  
  const ARCHIVE_COLS  = 6;   

  const today = Utilities.formatDate(new Date(), 'GMT+11', 'dd/MM/yyyy');
  const liveData  = dash.getRange(LIVE_START, 1, LIVE_END - LIVE_START + 1, LIVE_COLS).getValues();
  const agentRows = liveData.filter(r => r[0] && String(r[0]).trim() !== '');

  if (agentRows.length === 0) return;

  const maxRows    = dash.getMaxRows();
  const scanRows   = Math.max(1, maxRows - ARCHIVE_START + 1);
  const archiveScan = dash.getRange(ARCHIVE_START, 1, scanRows, 1).getValues();
  let nextRow = ARCHIVE_START;
  for (let i = 0; i < archiveScan.length; i++) {
    if (String(archiveScan[i][0]).trim() !== '') {
      nextRow = ARCHIVE_START + i + 1;
    } else {
      break;
    }
  }

  const archiveRows = agentRows.map(r => [
    today,      
    r[0],       
    r[1] || 0,  
    r[4] || 0,  
    r[2] || 0,  
    r[3] || 0,  
  ]);

  dash.getRange(nextRow, 1, archiveRows.length, ARCHIVE_COLS).setValues(archiveRows);
}

// ── AI: NORMAL TICKET ─────────────────────────────────────────────────────────

function callGroqTicket({ subject, description, latestComment, taskList }) {
  const taskListStr = taskList.join(', ');
  const prompt =
    `You are an IT helpdesk analyst. Analyse this support ticket and return ONLY valid JSON — no markdown, no explanation.\n\n` +
    `TICKET:\nSubject: ${subject}\nDescription: ${description}\nLatest Comment: ${latestComment}\n\n` +
    `Return exactly this JSON:\n{\n` +
    `  "task": "EXACTLY one of: ${taskListStr}. Pick the closest. NEVER return Other or Completed.",\n` +
    `  "summary": "Concise summary of problem and solution. Scale length to complexity. No names, no store names."\n}`;
  return parseAiResult(groqRequest(prompt, subject), taskList, subject);
}

// ── AI: RINGCENTRAL CALL ──────────────────────────────────────────────────────

function callGroqCall({ storeName, agentName, intro, fullText, taskList }) {
  const taskListStr   = taskList.join(', ');
  const callNoiseRx   = /\b(call|called|phone|rang|ringing|ringcentral|voicemail|missed call|incoming|outgoing)\b/gi;
  const cleanFullText = fullText.replace(callNoiseRx, '').trim();

  const prompt =
    `You are an IT helpdesk analyst. Summarise this phone support call and return ONLY valid JSON — no markdown, no explanation.\n\n` +
    `CALL DETAILS:\nStore/Caller: ${storeName}\nAgent: ${agentName}\nCall Summary: ${intro}\nFull Notes: ${cleanFullText}\n\n` +
    `Return exactly this JSON:\n{\n` +
    `  "task": "EXACTLY one of: ${taskListStr}. Pick the closest. NEVER return Other or Completed.",\n` +
    `  "summary": "Concise summary of problem and solution. Scale length to complexity. No names, no store names."\n}`;
  return parseAiResult(groqRequest(prompt, intro || storeName), taskList, intro || storeName);
}

// ── GROQ: MODEL ROTATOR ───────────────────────────────────────────────────────

function groqRequest(prompt, fallback) {
  const payload = {
    messages:    [{ role: 'user', content: prompt }],
    temperature: 0.1,
    max_tokens:  200,
  };
  const options = {
    method:             'post',
    contentType:        'application/json',
    headers:            { 'Authorization': 'Bearer ' + GROQ_API_KEY },
    muteHttpExceptions: true,
  };

  for (let i = 0; i < GROQ_MODELS.length; i++) {
    payload.model   = GROQ_MODELS[i];
    options.payload = JSON.stringify(payload);

    try {
      const response = UrlFetchApp.fetch('https://api.groq.com/openai/v1/chat/completions', options);
      const code     = response.getResponseCode();

      if (code === 200) {
        return JSON.parse(response.getContentText()).choices[0].message.content.trim();
      }
      if (code === 429) {
        Utilities.sleep(600);
        continue;
      }
      return fallback;
    } catch (err) {
      console.error('[Groq] Exception on ' + GROQ_MODELS[i] + ': ' + err.message);
    }
  }
  return fallback;
}

// ── AI RESULT PARSER + TASK VALIDATOR ────────────────────────────────────────

function parseAiResult(raw, taskList, fallbackSummary) {
  let task    = '';
  let summary = fallbackSummary || '';

  try {
    const cleaned = (raw || '').replace(/```json\n?/g, '').replace(/```\n?/g, '').trim();
    const parsed  = JSON.parse(cleaned);
    task    = (parsed.task    || '').trim();
    summary = (parsed.summary || fallbackSummary || '').trim();
  } catch (err) {
    console.error('[parseAiResult] Parse error');
  }

  summary = normaliseSummary(summary);

  if (!taskList.includes(task)) {
    task = findClosestTask(task, taskList);
  }
  return { task, summary };
}

function findClosestTask(aiTask, taskList) {
  if (!taskList || taskList.length === 0) return '';
  if (taskList.length === 1) return taskList[0];

  const aiWords = (aiTask || '').toLowerCase().split(/\W+/).filter(Boolean);
  let bestScore = -1;
  let bestTask  = taskList[0];

  for (const task of taskList) {
    const score = aiWords.filter(w => task.toLowerCase().split(/\W+/).includes(w)).length;
    if (score > bestScore) { bestScore = score; bestTask = task; }
  }
  return bestTask;
}

// ── TEXT CLEANERS ─────────────────────────────────────────────────────────────

function stripRingCentralFooter(text) {
  if (!text) return '';
  const anchors = [
    /↗\s*View transcript/i,
    /Powered by RingCentral AI Assistant/i,
    /By subscribing to and\/or using RingCentral/i,
    /Copyright\s+20\d{2}\s+RingCentral/i,
  ];
  let cutAt = text.length;
  for (const anchor of anchors) {
    const match = anchor.exec(text);
    if (match && match.index < cutAt) cutAt = match.index;
  }
  return text.substring(0, cutAt).trim();
}

function stripSignature(text, agentNames) {
  if (!text) return '';
  let stripped = text
    .replace(/(?:kind\s+)?regards[\s\S]*/gi, '')
    .replace(/(?:many\s+)?thanks[\s\S]{0,20}[\r\n][\s\S]*/gi, '')
    .replace(/cheers[\s\S]{0,20}[\r\n][\s\S]*/gi, '');

  if (agentNames && agentNames.length > 0) {
    for (const name of agentNames) {
      if (!name || !name.trim()) continue;
      const esc = name.trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      stripped  = stripped.replace(new RegExp(esc + '\\s*\\|[\\s\\S]*', 'gi'), '');
      stripped  = stripped.replace(new RegExp('[\\r\\n]' + esc + '[\\s\\S]*', 'gi'), '');
    }
  }
  return stripped.trim();
}

// ── MISC HELPERS ──────────────────────────────────────────────────────────────

function normaliseSummary(text) {
  if (!text) return text;
  return text.replace(/\baiden\b/gi, 'InternalApp');
}

function parsePriority(priority) {
  const map = { 1: 'Low', 2: 'Medium', 3: 'High', 4: 'Urgent' };
  return map[parseInt(priority)] || priority || 'Low';
}

function respond(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.TEXT);
}

// =============================================================================
// TEST PAYLOADS (Sanitized for public repository)
// =============================================================================

function testTicket() {
  const fakePost = {
    postData: {
      contents: JSON.stringify({
        ticket: {
          id: 'INC-10000',
          subject: 'Hardware Request urgent dispatch',
          description_text: 'Hardware Request needs to be sent out ASAP to the main store.\n\nRegards,\nAdmin User | IT\n123 Corporate Blvd\nadmin@corp.com | 02 5555 1234',
          latest_comment: '',
          status: 5, priority: 3,
          created_at: '2026-02-18T09:00:00Z',
          responder: { name: 'Admin User', email: 'admin@corp.com' },
          requester: { name: 'Store Manager', email: 'store@corp.com' },
        }
      })
    }
  };
  console.log('testTicket → ' + doPost(fakePost).getContent());
}

function testCall() {
  const fakePost = {
    postData: {
      contents: JSON.stringify({
        ticket: {
          id: 'INC-10001',
          subject: 'Notes from your call with 9999 - Corp IT Support 9999 on 24/02/26 13:55',
          description_text: "Here's the notes from your call with 9999 - Corp IT Support 9999 on Tuesday, 24 February 2026 at 13:55:\nRecap\n* Caller requested a password reset.\n* Admin reset the password.\nTasks\nNone\n↗ View transcript\nPowered by RingCentral AI Assistant",
          latest_comment: '',
          status: 5, priority: 1,
          created_at: '2026-02-24T13:55:00Z',
          responder: { name: 'Admin User', email: 'admin@corp.com' },
          requester: { name: 'RingCentral',  email: 'service@ringcentral.com' },
        }
      })
    }
  };
  console.log('testCall → ' + doPost(fakePost).getContent());
}