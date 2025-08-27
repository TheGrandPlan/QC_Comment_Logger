/**
 * Production Drive Comment Logger (modernized)
 * - Multi‑project recursive Drive comment harvesting with checkpointing
 * - Heartbeat + stale run detection + force start
 * - Safe reentry via LockService
 * - Continuation trigger on timeout
 * - Thread status + analytics helpers for UI
 * NOTE: Fill MASTER_SPREADSHEET_ID and projectConfigs before deployment.
 */

// ----------------- CONFIG -----------------
// IMPORTANT: Set to your real spreadsheet ID before deployment.
// (Legacy ID was visible in legacy script; keep production configurable.)
var MASTER_SPREADSHEET_ID = '1XGNJvF41tWELzNfqse9S5N4FjoagYlvH2Nsr8V4itHI';
var PROJECT_CONFIGS = [
	{ projectName: 'Project 10083', topLevelFolderId: '1a1Wo8xf_PPqgdasZss6o1HiCXSTinvZN', sheetName: '10083' },
	{ projectName: 'Project 10084', topLevelFolderId: '1oV_y43JkZoDhhp8oh6ohQ2HXeIPngFOc', sheetName: '10084' },
	{ projectName: 'Project 10085', topLevelFolderId: '1e8-IRf7Yw02l6RUg2s8I1y_hGW_tH05P', sheetName: '10085' }
];
var COMMENT_HEADERS = ['Timestamp','File Name','Commenter','Comment','File Link','Comment Link','Comment ID','Parent Comment ID','Status','Thread ID','Category'];
var CATEGORIES = ['Paint & Finish','Window','Electrical','Plumbing','Drywall & Paint','Exterior Siding & Cladding','Flooring','Cabinetry','Measurements & Alignment','Scheduling & Logistics','HVAC','Foundation','Process','Doors & Trim','Waterproofing','Roofing','Framing','Engineering','Architectural','Permitting','Crane Ops','Tile','Countertops','Insulation'];

// ----------------- STATE KEYS -----------------
var SCRIPT_PROPERTIES = PropertiesService.getScriptProperties();
var SCAN_STATUS_KEY = 'SCAN_STATUS_JSON'; // JSON blob {status,message,updated,started,runId,stale?}
var SCAN_PROGRESS_KEY = 'SCAN_PROGRESS_MESSAGE';
var CHECKPOINTS_KEY = 'SCAN_CHECKPOINTS_JSON'; // JSON mapping projectName -> {folderId, childId}
var STALE_THRESHOLD_MS = 20 * 60 * 1000; // 20 min

// AI Config (optional)
var OPENAI_API_KEY_PROP = 'OPENAI_API_KEY'; // Set in Script Properties
var OPENAI_MODEL = 'gpt-4o-mini';
// Gemini (Google) AI optional config
var GEMINI_API_KEY_PROP = 'GEMINI_API_KEY'; // Set in Script Properties
var GEMINI_MODEL = 'gemini-1.5-flash';

// ----------------- PUBLIC ENTRYPOINTS (UI) -----------------
function startFullScan(force){
	var lock = LockService.getScriptLock();
	if(!lock.tryLock(5000)){ return _statusObj('RUNNING','Another scan start attempt blocked by lock.'); }
	try{
		var status = getScanStatus();
		if(status.status === 'RUNNING'){
			if(!force && !status.stale){
				return _statusObj('RUNNING','Scan already running. Use force=true if stale.');
			}
		}
		// New runId for fresh start (even forced override)
		var runId = 'run_'+Date.now();
		_setStatus({status:'RUNNING', message:'Initializing scan…', started:Date.now(), updated:Date.now(), runId:runId});
		_deleteContinuationTriggers();
		// Reset checkpoints only for a new run
		SCRIPT_PROPERTIES.deleteProperty(CHECKPOINTS_KEY);
		try {
			_logAllProjects();
			_finishScan('Scan complete.');
		}catch(e){
			if(String(e).indexOf('Exceeded maximum execution time') !== -1){
				_scheduleContinuation();
				_setStatusField('message','Execution time limit hit. Continuation scheduled.');
			} else {
				_failScan('Scan failed: '+ e.message);
				throw e;
			}
		}
	} finally { lock.releaseLock(); }
	return getScanStatus();
}

function resetScanStatus(){
	SCRIPT_PROPERTIES.deleteProperty(SCAN_STATUS_KEY);
	SCRIPT_PROPERTIES.deleteProperty(SCAN_PROGRESS_KEY);
	SCRIPT_PROPERTIES.deleteProperty(CHECKPOINTS_KEY); // clear consolidated checkpoints
	// Clear project checkpoints
	var props = SCRIPT_PROPERTIES.getProperties();
	Object.keys(props).forEach(function(k){
		if(k.indexOf('lastProcessedFolderId_')===0 || k.indexOf('lastProcessedChildId_')===0){
			SCRIPT_PROPERTIES.deleteProperty(k);
		}
	});
	_deleteContinuationTriggers();
	return {status:'IDLE', message:'Reset complete'};
}

function getScanStatus(){
	var raw = SCRIPT_PROPERTIES.getProperty(SCAN_STATUS_KEY);
	if(!raw){ return {status:'IDLE', message:'Idle'}; }
	try{
		var obj = JSON.parse(raw);
		var now = Date.now();
		if(obj.status === 'RUNNING' && obj.updated && (now - obj.updated) > STALE_THRESHOLD_MS){
			obj.stale = true;
			obj.message = (obj.message||'') + ' (Marked STALE)';
		}
		return obj;
	}catch(e){ return {status:'IDLE', message:'Corrupt status reset to idle'}; }
}

function getThreadsByStatus(sheetName, statusToShow){
	var ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
	var sheet = ss.getSheetByName(sheetName);
	if(!sheet) throw new Error('Sheet '+sheetName+' not found');
	var values = sheet.getDataRange().getValues();
	if(values.length<=1) return {threads:[], stats:{open:0,closed:0,total:0}};
	var headers = values.shift();
	var idx = {
		thread: headers.indexOf('Thread ID'),
		status: headers.indexOf('Status'),
		commenter: headers.indexOf('Commenter'),
		comment: headers.indexOf('Comment'),
		file: headers.indexOf('File Name'),
		fileLink: headers.indexOf('File Link'),
		commentLink: headers.indexOf('Comment Link'),
		ts: headers.indexOf('Timestamp')
	};
	var map = {}, stats={open:0,closed:0};
	values.forEach(function(r){
		var tid = r[idx.thread]; if(!tid) return;
		if(!map[tid]) map[tid] = {id:tid, status:(r[idx.status]||'').toLowerCase(), fileName:r[idx.file], fileLink:r[idx.fileLink], comments:[]};
		map[tid].comments.push({commenter:r[idx.commenter], comment:r[idx.comment], commentLink:r[idx.commentLink], timestamp: new Date(r[idx.ts]).toLocaleString()});
	});
	var out=[]; Object.keys(map).forEach(function(tid){
		var t=map[tid];
		if(t.status==='open') stats.open++; else if(t.status==='resolved') stats.closed++;
		if(!statusToShow || t.status===statusToShow.toLowerCase()) out.push(t);
	});
	stats.total = stats.open + stats.closed;
	return {threads:out, stats:stats};
}

function refreshAndGetThreadsByStatus(sheetName, statusToShow){
	// relies on organizer script present (Production organizeConversationView.gs)
	try { refreshConversationView(sheetName.split(' ')[0], sheetName); } catch(e) { /* ignore */ }
	return getThreadsByStatus(sheetName, statusToShow);
}

function getKeywordAnalytics(sheetName){
	var ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID); var sheet = ss.getSheetByName(sheetName);
	if(!sheet) throw new Error('Sheet '+sheetName+' not found');
	var values = sheet.getDataRange().getValues(); if(values.length<=1) return {};
	var headers = values.shift(); var ci = headers.indexOf('Category'); if(ci===-1) return {};
	var counts={}; values.forEach(function(r){ var cell=r[ci]; if(cell){ cell.split(',').map(function(c){return c.trim();}).forEach(function(c){ if(c){counts[c]=(counts[c]||0)+1;} }); } });
	return counts;
}

function getCommentsByCategory(sheetName, categoryName){
	var ss=SpreadsheetApp.openById(MASTER_SPREADSHEET_ID); var sheet=ss.getSheetByName(sheetName);
	if(!sheet) throw new Error('Sheet '+sheetName+' not found');
	var values=sheet.getDataRange().getValues(); if(values.length<=1) return [];
	var headers=values.shift(); var commentIdx=headers.indexOf('Comment'); var catIdx=headers.indexOf('Category');
	if(commentIdx===-1||catIdx===-1) return [];
	var out=[]; values.forEach(function(r){ var cats=r[catIdx]; if(!cats) return; var list=cats.split(',').map(function(c){return c.trim();}); if(list.indexOf(categoryName)!==-1){ out.push(r[commentIdx]); } });
	return out;
}

// Simple AI analysis passthrough (stub – you can expand or use external classification)
function analyzeCommentsWithAI(comments, category, persona){
	if(!comments || !comments.length) return 'No comments to analyze.';
	// Trim overly long inputs (token/budget protection)
	var MAX_COMMENTS = 60; // adjustable
	if(comments.length > MAX_COMMENTS) comments = comments.slice(0, MAX_COMMENTS);

	var openaiKey = SCRIPT_PROPERTIES.getProperty(OPENAI_API_KEY_PROP);
	var geminiKey = SCRIPT_PROPERTIES.getProperty(GEMINI_API_KEY_PROP);

	// Lightweight fallback if no external key present
	if(!openaiKey && !geminiKey){
		return '[No OPENAI_API_KEY or GEMINI_API_KEY set]\nCategory: '+category+' Count:'+comments.length+'\nSample:\n- '+comments.slice(0,3).join('\n- ');
	}

	var systemPersona = (persona==='Process Engineer') ?
		'You are a process quality improvement expert. Provide concise systemic analysis.' :
		'You are a pragmatic construction site manager. Provide concise actionable guidance.';
	var userPrompt = 'Category: '+category+'\nPersona: '+persona+'\nProvide: Root cause summary, 2-3 grouped subcategory counts, top systemic/issues OR immediate actions (persona dependent), and 2 clarifying questions. Keep it tight. Comments:\n- '+comments.join('\n- ');

	// Prefer OpenAI if key present; else use Gemini
	if(openaiKey){
		try {
			var resp = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
				method:'post',
				headers:{
					'Authorization':'Bearer '+openaiKey,
					'Content-Type':'application/json'
				},
				muteHttpExceptions:true,
				payload: JSON.stringify({
					model: OPENAI_MODEL,
					messages:[
						{role:'system', content: systemPersona},
						{role:'user', content: userPrompt}
					],
					temperature:0.4,
					max_tokens:600
				})
			});
			if(resp.getResponseCode()===200){
				var json = JSON.parse(resp.getContentText());
				return (json.choices && json.choices[0] && json.choices[0].message && json.choices[0].message.content) || 'No response';
			} else {
				return 'OpenAI error '+resp.getResponseCode()+': '+resp.getContentText();
			}
		} catch(e){ return 'OpenAI call failed: '+e.message; }
	} else if(geminiKey){
		try {
			var gemPayload = {
				contents: [{
					role: 'user',
					parts: [{text: systemPersona + '\n\n' + userPrompt}]
				}]
			};
			var gemResp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+GEMINI_MODEL+':generateContent?key='+encodeURIComponent(geminiKey), {
				method:'post',
				contentType:'application/json',
				muteHttpExceptions:true,
				payload: JSON.stringify(gemPayload)
			});
			if(gemResp.getResponseCode()===200){
				var gjson = JSON.parse(gemResp.getContentText());
				// Gemini response shape: candidates[0].content.parts[].text
				if(gjson.candidates && gjson.candidates.length){
					var cand = gjson.candidates[0];
					if(cand.content && cand.content.parts){
						return cand.content.parts.map(function(p){return p.text || '';}).join('\n');
					}
				}
				return 'No response';
			} else {
				return 'Gemini error '+gemResp.getResponseCode()+': '+gemResp.getContentText();
			}
		} catch(e){ return 'Gemini call failed: '+e.message; }
	}
	return 'AI dispatch logic fell through.';
}

// ----------------- CORE SCANNING -----------------
function _logAllProjects(){
	var overall=[]; PROJECT_CONFIGS.forEach(function(cfg){ overall.push(_processSingleProject(cfg)); });
	_setStatusField('message','Projects processed: '+ overall.map(function(s){return s.name+':'+s.files;}).join(', '));
}

function _processSingleProject(cfg){
	_heartbeat('Project: '+cfg.projectName+' starting');
	var ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID); var sheet = ss.getSheetByName(cfg.sheetName);
	if(!sheet){ sheet = ss.insertSheet(cfg.sheetName); sheet.getRange(1,1,1,COMMENT_HEADERS.length).setValues([COMMENT_HEADERS]); }
	var logged = _getLoggedComments(sheet);
	var cp = _getCheckpoint(cfg.projectName);
	var resumeFolder = cp && cp.folderId; var resumeChild = cp && cp.childId; var count = _walkFolder(cfg.topLevelFolderId, sheet, logged, resumeFolder, resumeChild, cfg.projectName);
	_heartbeat('Project: '+cfg.projectName+' done ('+count+' files)');
	// Clear checkpoint for project after completion
	_clearCheckpoint(cfg.projectName);
	return {name:cfg.projectName, files:count};
}

function _walkFolder(folderId, sheet, logged, resumeFolder, resumeChild, projectName){
	var files=0; var pageToken=null; var skip = (resumeFolder===folderId && resumeChild);
	var folderName='';
	try { folderName = Drive.Files.get(folderId,{fields:'title',supportsAllDrives:true}).title; } catch(e){ _setCheckpoint(projectName, folderId,''); throw e; }
	_heartbeat('Scanning folder: '+folderName);
	do {
		var resp = Drive.Children.list(folderId,{pageToken:pageToken,maxResults:1000});
		if(resp.items){
			for(var i=0;i<resp.items.length;i++){
				var childId=resp.items[i].id;
				if(skip && childId!==resumeChild) continue; else if(skip && childId===resumeChild) skip=false;
				_setCheckpoint(projectName, folderId, childId);
				var meta; try { meta = Drive.Files.get(childId,{fields:'id,title,mimeType,alternateLink',supportsAllDrives:true}); } catch(e){ throw e; }
				if(meta.mimeType===MimeType.FOLDER){
					files += _walkFolder(meta.id, sheet, logged, resumeFolder, resumeChild, projectName);
				} else {
					_heartbeat('File: '+meta.title);
					_processFile(meta, sheet, logged);
					files++;
				}
			}
		}
		pageToken = resp.nextPageToken;
	} while(pageToken);
	return files;
}

function _processFile(meta, sheet, logged){
	try {
		var list = Drive.Comments.list(meta.id,{fields:'items(commentId)',supportsAllDrives:true});
		if(!list.items) return;
		list.items.forEach(function(top){
			var full = Drive.Comments.get(meta.id, top.commentId,{fields:'*',supportsAllDrives:true});
			var status = (full.status==='resolved')?'Resolved':'Open';
			var existing = logged[top.commentId];
			if(existing){ // update status if changed
				if(existing.status!==status){ sheet.getRange(existing.rowIndex, existing.statusCol).setValue(status); existing.status=status; }
			} else {
				var row = _commentRow(full, meta, null); sheet.appendRow(row); var newRowIdx = sheet.getLastRow();
				logged[top.commentId] = {rowIndex:newRowIdx, status:status, statusCol:_statusColIndex(sheet)};
				// replies
				if(full.replies && full.replies.length){
					full.replies.forEach(function(r){
						var replyRow = _commentRow(r, meta, full); sheet.appendRow(replyRow);
					});
				}
			}
		});
	} catch(e){ _heartbeat('ERR file '+meta.title+': '+e.message); }
}

function _commentRow(commentObj, meta, parent){
	var ts = commentObj.modifiedDate || commentObj.createdDate || new Date();
	var commenter = (commentObj.author && commentObj.author.displayName) || '';
	var content = commentObj.content || '';
	var commentId = commentObj.commentId || commentObj.id; // top vs reply
	var parentId = parent ? parent.commentId : '';
	var status = (commentObj.status==='resolved')?'Resolved':'Open';
	var threadId = parent ? parent.commentId : commentId; // top-level id
	var categories = ''; // classification deferred / optional
	var fileLink = meta.alternateLink;
	var commentLink = fileLink + '#cm='+commentId;
	return [ts, meta.title, commenter, content, fileLink, commentLink, commentId, parentId, status, threadId, categories];
}

// ----------------- HELPERS -----------------
function _statusColIndex(sheet){
	var headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
	return headers.indexOf('Status')+1;
}
function _getLoggedComments(sheet){
	var all = sheet.getDataRange().getValues(); if(all.length<=1) return {};
	var headers = all.shift(); var idIdx=headers.indexOf('Comment ID'); var statusIdx=headers.indexOf('Status');
	var map={}; for(var i=0;i<all.length;i++){ var row=all[i]; var cid=row[idIdx]; if(cid){ map[cid]={rowIndex:i+2, status:row[statusIdx], statusCol:statusIdx+1}; } }
	return map;
}
// ---- Consolidated checkpoint management ----
function _getCheckpointMap(){
	var raw = SCRIPT_PROPERTIES.getProperty(CHECKPOINTS_KEY); if(!raw) return {};
	try { return JSON.parse(raw); } catch(e){ return {}; }
}
function _saveCheckpointMap(map){ SCRIPT_PROPERTIES.setProperty(CHECKPOINTS_KEY, JSON.stringify(map)); }
function _setCheckpoint(projectName, folderId, childId){ var map=_getCheckpointMap(); map[projectName]={folderId:folderId, childId:childId||''}; _saveCheckpointMap(map); }
function _getCheckpoint(projectName){ var map=_getCheckpointMap(); return map[projectName]||null; }
function _clearCheckpoint(projectName){ var map=_getCheckpointMap(); if(map[projectName]){ delete map[projectName]; _saveCheckpointMap(map);} }
function _heartbeat(msg){ _setStatusField('message', msg); }

// Utility to build quick status object without modifying persistent state
function _statusObj(status,message){ return {status:status, message:message}; }

// ----------------- STATUS MANAGEMENT -----------------
function _setStatus(obj){ obj.updated=Date.now(); SCRIPT_PROPERTIES.setProperty(SCAN_STATUS_KEY, JSON.stringify(obj)); SCRIPT_PROPERTIES.setProperty(SCAN_PROGRESS_KEY, obj.message||''); }
function _setStatusField(field, value){ var st=getScanStatus(); st[field]=value; st.updated=Date.now(); SCRIPT_PROPERTIES.setProperty(SCAN_STATUS_KEY, JSON.stringify(st)); if(field==='message') SCRIPT_PROPERTIES.setProperty(SCAN_PROGRESS_KEY,value); }
function _finishScan(msg){ _setStatus({status:'IDLE', message:msg, finished:Date.now()}); }
function _failScan(msg){ _setStatus({status:'ERROR', message:msg, finished:Date.now()}); }

// ----------------- CONTINUATION TRIGGERS -----------------
function _scheduleContinuation(){ _deleteContinuationTriggers(); ScriptApp.newTrigger('resumeScanContinuation').timeBased().after(5*60*1000).create(); }
function _deleteContinuationTriggers(){ ScriptApp.getProjectTriggers().forEach(function(t){ var f=t.getHandlerFunction(); if(f==='resumeScanContinuation'){ ScriptApp.deleteTrigger(t);} }); }
function resumeScanContinuation(){ _heartbeat('Continuation trigger fired. Resuming…'); startFullScan(true); }

// ----------------- WEB APP -----------------
function doGet(){ return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('QC Comment Logger'); }
function include(name){ return HtmlService.createTemplateFromFile(name).getRawContent(); }

// ----------------- ADMIN QUICK UTIL -----------------
function adminQuickReset(){ return resetScanStatus(); }

// ----------------- TEST HOOK -----------------
function simpleTest(t){ return 'Echo: '+t; }
