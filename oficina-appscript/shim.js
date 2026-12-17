<script>
/* Puente para Apps Script: imita las capacidades de Claude (chat, lectura de hojas, Meet)
   usando google.script.run (tu cuenta de Google) y la API de Anthropic (desde el servidor). */
(function(){
  var run = function(fn){ var args = Array.prototype.slice.call(arguments, 1); return new Promise(function(res, rej){
    google.script.run.withSuccessHandler(res).withFailureHandler(function(e){ rej({code:'tool_error', message:String(e && e.message || e)}); })[fn].apply(null, args); }); };
  function call(server, tool, input){
    if(tool === 'get_values') return run('getValues', input.spreadsheetId, input.range).then(function(v){ return {payload:{values:v}, cache:{storedAt:Date.now()}}; });
    if(tool === 'search_threads') return run('searchThreads', input.query, input.pageSize || 25).then(function(p){ return {payload:p}; });
    if(tool === 'suggest_time') return run('suggestTime', JSON.stringify(input)).then(function(p){ return {payload:p}; });
    if(tool === 'create_event') return run('createEvent', JSON.stringify(input)).then(function(p){ return {payload:p}; });
    if(tool === 'set_values') return run('setValues', input.spreadsheetId, input.range, input.values).then(function(p){ return {payload:p}; });
    if(tool === 'append_rows') return run('appendRows', input.spreadsheetId, input.sheetName, input.values).then(function(p){ return {payload:p}; });
    if(tool === 'list_tabs') return run('listTabs', input.spreadsheetId).then(function(p){ return {payload:p}; });
    if(tool === 'clear_range') return run('clearRange', input.spreadsheetId, input.range).then(function(p){ return {payload:p}; });
    if(tool === 'find_files') return run('findFiles', input.query).then(function(p){ return {payload:p}; });
    if(tool === 'read_mail') return run('readThreads', input.query, input.n).then(function(p){ return {payload:p}; });
    if(tool === 'draft_mail') return run('draftMail', JSON.stringify(input)).then(function(p){ return {payload:p}; });
    if(tool === 'send_mail') return run('sendMail', JSON.stringify(input)).then(function(p){ return {payload:p}; });
    return Promise.reject({code:'tool_error', message:'Herramienta no disponible: ' + tool});
  }
  var watchers = [];
  var mcp = {
    callTool: function(s, t, i){ return call(s, t, i); },
    watchTool: function(s, t, i, h){
      var alive = true;
      var tick = function(){ call(s, t, i).then(function(r){ if(alive) h({type:'data', result:r}); }, function(e){ if(alive) h({type:'error', error:e}); }); };
      tick();
      var iv = setInterval(tick, 5 * 60 * 1000);
      var w = {tick:tick}; watchers.push(w);
      return function(){ alive = false; clearInterval(iv); var k = watchers.indexOf(w); if(k >= 0) watchers.splice(k, 1); };
    },
    invalidate: function(){ watchers.forEach(function(w){ w.tick(); }); return Promise.resolve(); }
  };
  var permissions = {state:function(){ return Promise.resolve('granted'); }, request:function(){ return Promise.resolve('granted'); }, manage:function(){ return Promise.resolve(); }};
  async function sample(input, opts){
    opts = opts || {};
    var msgs = Array.isArray(input) ? input.slice() : [{role:'user', content:String(input)}];
    var system = '';
    if(msgs.length > 1 && msgs[0].role === 'user' && msgs[1].role === 'user'){ system = msgs[0].content; msgs = msgs.slice(1); }
    var tools = (opts.tools || []).map(function(t){ return {name:t.name, description:t.description, input_schema:t.inputSchema || {type:'object', properties:{}}}; });
    var text = '';
    for(var i = 0; i < 8; i++){
      if(opts.signal && opts.signal.aborted) throw {code:'cancelled', text:text};
      var r = await run('claudeMessages', JSON.stringify({system:system, messages:msgs, tools:tools}));
      if(r.error) throw {code: r.code === 'rate_limited' ? 'rate_limited' : 'upstream_error', message:r.error, text: text + (text ? '\n\n' : '') + '⚠️ ' + r.error};
      if(r.stop_reason === 'refusal') throw {code:'refused', text:text};
      var blocks = r.content || [];
      var t = blocks.filter(function(b){ return b.type === 'text'; }).map(function(b){ return b.text; }).join('\n').trim();
      if(t) text = t;
      if(opts.onText) opts.onText({text:text, delta:''});
      if(r.stop_reason !== 'tool_use') return {text:text, truncated:r.stop_reason === 'max_tokens'};
      msgs.push({role:'assistant', content:blocks});
      var results = [];
      for(var j = 0; j < blocks.length; j++){
        var b = blocks[j]; if(b.type !== 'tool_use') continue;
        var tool = (opts.tools || []).filter(function(x){ return x.name === b.name; })[0];
        try {
          if(!tool) throw new Error('Herramienta desconocida');
          var out = await tool.execute(b.input || {}, {signal:opts.signal});
          results.push({type:'tool_result', tool_use_id:b.id, content: typeof out === 'string' ? out : JSON.stringify(out)});
        } catch(e){ results.push({type:'tool_result', tool_use_id:b.id, content:String(e && e.message || e), is_error:true}); }
      }
      msgs.push({role:'user', content:results});
    }
    return {text:text, truncated:true};
  }
  sample.limits = function(){ return Promise.resolve({tools:true, images:false}); };
  sample.json = function(i, o){ return sample(i, o).then(function(r){ return JSON.parse(r.text); }); };
  var caps = {sample:sample, mcp:mcp, permissions:permissions};
  window.claude = {use:function(n){ return Promise.resolve(caps[n] || null); }};
})();
</script>
