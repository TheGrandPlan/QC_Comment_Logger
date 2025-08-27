/**
 * Conversation View organizer (clean snapshot)
 */
function refreshConversationView(mainLogSheetName, conversationViewSheetName){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var main = ss.getSheetByName(mainLogSheetName);
  var convo = ss.getSheetByName(conversationViewSheetName);
  if (!main || !convo){ Logger.log('Missing sheet(s)'); return; }
  var values = main.getDataRange().getValues();
  if (values.length<=1){ convo.getRange(2,1,convo.getMaxRows()-1, convo.getMaxColumns()).clearContent(); return; }
  var headers = values[0];
  var data = values.slice(1);
  var threadStart = {};
  for (var i=0;i<data.length;i++){
    var r = data[i];
    var ts = new Date(r[0]);
    var commentId = r[6];
    var threadId = r[9];
    if (commentId === threadId && (!threadStart[threadId] || ts < threadStart[threadId])) threadStart[threadId]=ts;
  }
  data.sort(function(a,b){
    var fA=a[1]||''; var fB=b[1]||''; if (fA<fB) return -1; if (fA>fB) return 1;
    var tA=threadStart[a[9]]||new Date(0); var tB=threadStart[b[9]]||new Date(0); if (tA<tB) return -1; if (tA>tB) return 1;
    var pA=a[7]||''; var pB=b[7]||''; if (pA===''&&pB!=='') return -1; if (pA!==''&&pB==='') return 1; if (pA<pB) return -1; if (pA>pB) return 1;
    var tsA=new Date(a[0]); var tsB=new Date(b[0]); if (tsA<tsB) return -1; if (tsA>tsB) return 1; return 0;
  });
  convo.getRange(2,1,convo.getMaxRows()-1, convo.getMaxColumns()).clearContent();
  var out=[headers].concat(data);
  convo.getRange(1,1,out.length,out[0].length).setValues(out);
}
function refreshAllConversationViews(){
  var pairs = [ ['10083','10083 Conversation View'], ['10084','10084 Conversation View'], ['10085','10085 Conversation View'] ];
  for (var i=0;i<pairs.length;i++) try { refreshConversationView(pairs[i][0], pairs[i][1]); } catch(e){ Logger.log(e); }
}
function onOpen(){ SpreadsheetApp.getUi().createMenu('Conversation Tools').addItem('Refresh All Views','refreshAllConversationViews').addToUi(); }
function refreshAndGetOpenThreads(conversationViewSheetName){
  var main = conversationViewSheetName.split(' ')[0];
  refreshConversationView(main, conversationViewSheetName);
  return getOpenThreads ? getOpenThreads(conversationViewSheetName) : [];
}
