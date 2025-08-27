/**
 * Production Conversation View Organizer
 * Sorts conversation view sheet by File, Thread start time, then parent/replies order.
 */
function refreshConversationView(mainLogSheetName, conversationViewSheetName){
	var ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
	var main = ss.getSheetByName(mainLogSheetName); var convo = ss.getSheetByName(conversationViewSheetName);
	if(!main||!convo){ Logger.log('Missing sheet(s) for '+conversationViewSheetName); return; }
	var values = main.getDataRange().getValues(); if(values.length<=1){ convo.getRange(2,1,convo.getMaxRows()-1,convo.getMaxColumns()).clearContent(); return; }
	var headers = values[0]; var data = values.slice(1);
	var idx = { ts:0, file:1, parent:7, thread:9 };
	// compute earliest thread start
	var startMap={}; data.forEach(function(r){ var cid=r[6]; var tid=r[idx.thread]; if(cid && cid===tid){ var ts=new Date(r[idx.ts]); if(!startMap[tid]||ts<startMap[tid]) startMap[tid]=ts; } });
	data.sort(function(a,b){
		var fA=a[idx.file]||'', fB=b[idx.file]||''; if(fA<fB) return -1; if(fA>fB) return 1;
		var tA=startMap[a[idx.thread]]||new Date(0), tB=startMap[b[idx.thread]]||new Date(0); if(tA<tB) return -1; if(tA>tB) return 1;
		var pA=a[idx.parent]||'', pB=b[idx.parent]||''; if(pA===''&&pB!=='') return -1; if(pA!==''&&pB==='') return 1; if(pA<pB) return -1; if(pA>pB) return 1;
		var tsA=new Date(a[idx.ts]), tsB=new Date(b[idx.ts]); if(tsA<tsB) return -1; if(tsA>tsB) return 1; return 0;
	});
	convo.getRange(2,1,convo.getMaxRows()-1,convo.getMaxColumns()).clearContent();
	var out=[headers].concat(data); convo.getRange(1,1,out.length,out[0].length).setValues(out);
}
function refreshAllConversationViews(){
	PROJECT_CONFIGS.forEach(function(cfg){ var cv = cfg.sheetName+' Conversation View'; try { refreshConversationView(cfg.sheetName, cv);} catch(e){ Logger.log('Refresh fail '+cv+': '+e.message);} });
}
function onOpen(){ SpreadsheetApp.getUi().createMenu('Conversation Tools').addItem('Refresh All Views','refreshAllConversationViews').addItem('Force Start Scan','adminQuickReset').addToUi(); }
