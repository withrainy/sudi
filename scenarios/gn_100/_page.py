# -*- coding: utf-8 -*-
"""GN-100 量收分析应用（FineReport 10）页面：两跳进入 → 查询 → 导出 Excel。

页面链路对齐两份跳转录制：
  第一跳：新一代门户（10.4.188.1/portal/a）点击「更多」→「寄递业务量收报表」，
          接口 buildThirdSystemAccessUrl 返回第二跳 accessUrl；
  第二跳：打开 accessUrl 进入 10.5.136.19 量收分析门户，门户再以表单 POST
          （viewlet + user_code）打开 10.2.99.234 报表页。
  参数面板：_START_DAY/_END_DAY（单日）、_PROD_CLASS（产品分类）、
            _DISPLAY=区划、_DISTRICT=全国、_DISTRICT_LVL=省、
            _UNIT=1、_DYNAMIC_INDEX=业务量,业务收入、_TARGET_PERIOD=当期。
  点击查询后等待页面完成 ``op=page_content`` 响应，再按录制中的导出流程
  （check_register → check/font → export_polling → op=export）导出两份 xlsx 原始数据表，
  后续在 Excel 中读取「当期 / 产品选项汇总」的业务量与业务收入。

需求 4.1 的异常邮件预警按业务要求忽略；单表导出异常重试三次。
"""
from __future__ import annotations

import base64
import json
import os
import time
from urllib.parse import urlencode

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_100._const import (
    DATA1,
    DATA2,
    DATASET_PRODUCT_CODES,
    DATASET_PRODUCT_NAMES,
    EXPORT_TIMEOUT,
    HOP_TIMEOUT,
    PAGE_READY_TIMEOUT,
    POLL_INTERVAL,
    PORTAL_URL,
    QUERY_DATE_TYPE,
    QUERY_DISPLAY,
    QUERY_DISPLAY_NAME,
    QUERY_DISTRICT,
    QUERY_DISTRICT_LVL,
    QUERY_DISTRICT_LVL_NAME,
    QUERY_DISTRICT_NAME,
    QUERY_DOC_TYPE,
    QUERY_DOC_TYPE_NAME,
    QUERY_DYNAMIC_INDEX,
    QUERY_DYNAMIC_INDEX_NAME,
    QUERY_RESULT_TIMEOUT,
    QUERY_RETRY_TIMES,
    QUERY_TARGET_PERIOD,
    QUERY_TARGET_PERIOD_NAME,
    QUERY_UNIT,
    QUERY_UNIT_NAME,
    REPORT_URL,
    REPORT_VIEWLET,
)

_HIDDEN_SEED = "__CFG__"

JS_INIT = r"""
return (function(){
  try{
    var W = window;
    function insideReport(w){
      try{
        var href = (w.location && w.location.href) || '';
        return href.indexOf('/webroot/decision/view/report') !== -1
            || href.indexOf('/webroot/ReportServer') !== -1;
      }catch(e){ return false; }
    }
    if(!insideReport(window)){
      var frames = document.querySelectorAll('iframe');
      for(var i=0;i<frames.length;i++){
        try{
          var cw = frames[i].contentWindow;
          if(cw && insideReport(cw)){ W = cw; break; }
        }catch(e){}
      }
    }
    function getParamEl(w){
      try{ var g = w._g && w._g(); if(g && g.getParameterContainer) return g.getParameterContainer(); }catch(e){}
      try{ if(w.contentPane && w.contentPane.parameterEl) return w.contentPane.parameterEl; }catch(e){}
      try{ if(w.contentPane && w.contentPane.getParameterContainer) return w.contentPane.getParameterContainer(); }catch(e){}
      return null;
    }
    function getReport(w){ try{ if(w._g) return w._g(); }catch(e){} return w.contentPane || null; }
    function getSid(w){
      try{ if(w.FR && w.FR.SessionMgr && w.FR.SessionMgr.getSessionID) return w.FR.SessionMgr.getSessionID(); }catch(e){}
      try{ if(w.Report && w.Report.SessionMgr && w.Report.SessionMgr.get) return w.Report.SessionMgr.get(); }catch(e){}
      try{ if(w.contentPane && w.contentPane.sessionID) return w.contentPane.sessionID; }catch(e){}
      return null;
    }
    var pe = getParamEl(W);
    if(!pe || !pe.getWidgetByName){
      return JSON.stringify({ok:false, err:'拿不到参数面板', href:String((window.location&&window.location.href)||'')});
    }
    var probe = null;
    try{ probe = pe.getWidgetByName('_START_DAY'); }catch(e){}
    if(!probe){ try{ probe = pe.getWidgetByName('_start_day'); }catch(e){} }
    if(!probe){
      return JSON.stringify({ok:false, err:'参数面板控件尚未初始化'});
    }
    window.top.__RPA100 = {W:W, pe:pe, report:getReport(W), sid:getSid(W)};
    return JSON.stringify({ok:true, winType:(W === window ? 'self' : 'iframe'),
                           sid:String(getSid(W) || ''),
                           href:String((W.location && W.location.href) || '')});
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_SET_PARAMS = r"""
return (function(){
  try{
    var st = window.top.__RPA100;
    if(!st) return JSON.stringify({ok:false, err:'未初始化'});
    var cfg = __CFG__;
    var pe = st.pe;
    function asText(v){
      if(v == null) return '';
      if(Object.prototype.toString.call(v) === '[object Array]') return v.join(',');
      return String(v);
    }
    function asList(v){
      if(v == null) return [];
      if(Object.prototype.toString.call(v) === '[object Array]'){
        var out = [];
        for(var k=0;k<v.length;k++){ out.push(String(v[k])); }
        return out;
      }
      var text = String(v).trim();
      if(!text) return [];
      return text.split(/[;,]/).map(function(x){ return String(x).trim(); })
                 .filter(function(x){ return x.length > 0; });
    }
    function findWidget(name){
      var w = null;
      try{ w = pe.getWidgetByName(name); }catch(e){}
      if(!w){ try{ w = pe.getWidgetByName(name.toLowerCase()); }catch(e){} }
      if(!w){ try{ w = pe.getWidgetByName(name.toUpperCase()); }catch(e){} }
      return w;
    }
    function setPlain(name, value){
      var w = findWidget(name);
      if(!w) return {name:name, ok:false, err:'missing'};
      try{ w.setValue(value); }catch(e){ return {name:name, ok:false, err:String(e && e.message || e)}; }
      var actual = '';
      try{ actual = asText(w.getValue()); }catch(e){ actual = ''; }
      return {name:name, ok:true, value:actual};
    }
    function covers(actual, codes){
      var list = asList(actual);
      for(var i=0;i<codes.length;i++){
        var found = false;
        for(var j=0;j<list.length;j++){
          if(list[j] === codes[i] || list[j].indexOf(codes[i]) !== -1){ found = true; break; }
        }
        if(!found) return false;
      }
      return true;
    }
    function setMulti(name, codes){
      var w = findWidget(name);
      if(!w) return {name:name, ok:false, err:'missing'};
      var cands = [
        codes,
        codes.slice(),
        codes.join(','),
        codes.join(';'),
        codes.join("','")
      ];
      var last = '';
      for(var i=0;i<cands.length;i++){
        try{ w.setValue(cands[i]); }catch(e){ last = String(e && e.message || e); continue; }
        var actual = '';
        try{ actual = w.getValue(); }catch(e){ actual = ''; }
        last = asText(actual);
        if(covers(actual, codes)) return {name:name, ok:true, value:last};
      }
      return {name:name, ok:false, value:last, err:'取值未写上'};
    }
    var fields = [];
    fields.push(setPlain('_START_DAY', cfg.start));
    fields.push(setPlain('_END_DAY', cfg.end));
    fields.push(setPlain('_DISPLAY', cfg.display));
    fields.push(setPlain('_DISPLAY_NAME', cfg.display_name));
    fields.push(setPlain('_UNIT', cfg.unit));
    fields.push(setPlain('_UNIT_NAME', cfg.unit_name));
    fields.push(setPlain('_DISTRICT_LVL_NAME', cfg.district_lvl_name));
    fields.push(setMulti('_DISTRICT', cfg.district));
    fields.push(setPlain('_DISTRICT_NAME', cfg.district_name));
    fields.push(setMulti('_DYNAMIC_INDEX', cfg.dynamic_index));
    fields.push(setPlain('_DYNAMIC_INDEX_NAME', cfg.dynamic_index_name));
    fields.push(setMulti('_PROD_CLASS', cfg.prod_class));
    fields.push(setPlain('_PROD_CLASS_NAME', cfg.prod_class_name));
    fields.push(setMulti('_DOC_TYPE', cfg.doc_type));
    fields.push(setPlain('_DOC_TYPE_NAME', cfg.doc_type_name));
    fields.push(setPlain('_DATE_TYPE', cfg.date_type));
    fields.push(setMulti('_TARGET_PERIOD', cfg.target_period));
    fields.push(setPlain('_TARGET_PERIOD_NAME', cfg.target_period_name));

    // 拦截本次查询触发的 page_content 响应，仅用于判断查询已完成
    function captureText(url, txt){
      try{
        if(String(url || '').indexOf('op=page_content') === -1) return;
        var obj = JSON.parse(txt);
        if(obj && typeof obj.html === 'string'){
          window.top.__RPA100_CAPTURE = {state:'done', url:String(url)};
        }else{
          window.top.__RPA100_CAPTURE = {
            state:'error', url:String(url), msg:'响应缺少 html 字段'
          };
        }
      }catch(e){
        try{
          window.top.__RPA100_CAPTURE = {
            state:'error', url:String(url), msg:String(e && e.message || e)
          };
        }catch(e2){}
      }
    }
    function installCapture(){
      var W = st.W;
      if(W.__RPA100_HOOKED) return;
      W.__RPA100_HOOKED = true;
      try{
        if(typeof W.fetch === 'function'){
          var origFetch = W.fetch;
          W.fetch = function(input, init){
            var url = '';
            try{
              url = (typeof input === 'string') ? input
                  : ((input && input.url) || String(input || ''));
            }catch(e){}
            var p = origFetch.apply(this, arguments);
            try{
              if(String(url).indexOf('op=page_content') !== -1){
                p.then(function(resp){
                  try{
                    return resp.clone().text().then(function(txt){
                      captureText(url, txt);
                    });
                  }catch(e){ captureText(url, ''); }
                }).catch(function(e){
                  try{
                    window.top.__RPA100_CAPTURE = {
                      state:'error', url:String(url),
                      msg:String(e && e.message || e)
                    };
                  }catch(e2){}
                });
              }
            }catch(e){}
            return p;
          };
        }
      }catch(e){}
      try{
        var proto = W.XMLHttpRequest && W.XMLHttpRequest.prototype;
        if(proto && !proto.__rpa100_hooked){
          proto.__rpa100_hooked = true;
          var origOpen = proto.open;
          var origSend = proto.send;
          proto.open = function(method, url){
            try{ this.__rpa100_url = String(url || ''); }catch(e){}
            return origOpen.apply(this, arguments);
          };
          proto.send = function(){
            var xhr = this;
            try{
              var url = xhr.__rpa100_url || '';
              if(String(url).indexOf('op=page_content') !== -1){
                xhr.addEventListener('load', function(){
                  var txt = '';
                  try{ txt = xhr.responseText || ''; }catch(e){}
                  captureText(url, txt);
                });
              }
            }catch(e){}
            return origSend.apply(this, arguments);
          };
        }
      }catch(e){}
    }
    try{
      window.top.__RPA100_CAPTURE = {state:'idle', url:''};
      installCapture();
    }catch(e){}

    return JSON.stringify({ok:true, fields:fields});
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_SUBMIT_QUERY = r"""
return (function(){
  try{
    var st = window.top.__RPA100;
    if(!st) return JSON.stringify({ok:false, err:'未初始化'});
    var pe = st.pe;
    function findWidget(name){
      var w = null;
      try{ w = pe.getWidgetByName(name); }catch(e){}
      if(!w){ try{ w = pe.getWidgetByName(name.toLowerCase()); }catch(e){} }
      if(!w){ try{ w = pe.getWidgetByName(name.toUpperCase()); }catch(e){} }
      return w;
    }
    function asText(v){
      if(v == null) return '';
      if(Object.prototype.toString.call(v) === '[object Array]') return v.join(',');
      return String(v);
    }
    function setDistrictLevel(){
      var w = findWidget('_DISTRICT_LVL');
      if(!w) return {name:'_DISTRICT_LVL', ok:false, err:'missing'};
      var attempts = ['prov', '省'];
      var actual = '';
      for(var i=0;i<attempts.length;i++){
        try{ w.setValue(attempts[i]); }catch(e){}
        try{ actual = asText(w.getValue()); }catch(e){ actual = ''; }
        if(String(actual).indexOf('prov') !== -1 || String(actual).indexOf('省') !== -1){
          return {name:'_DISTRICT_LVL', ok:true, value:actual};
        }
        try{
          if(typeof w.setText === 'function'){
            w.setText(attempts[i]);
            actual = asText(w.getValue());
            if(String(actual).indexOf('prov') !== -1 || String(actual).indexOf('省') !== -1){
              return {name:'_DISTRICT_LVL', ok:true, value:actual};
            }
          }
        }catch(e){}
      }
      return {name:'_DISTRICT_LVL', ok:false, value:actual, err:'未选中省'};
    }
    function setPlain(name, value){
      var w = findWidget(name);
      if(!w) return {name:name, ok:false, err:'missing'};
      try{ w.setValue(value); }catch(e){ return {name:name, ok:false, err:String(e && e.message || e)}; }
      var actual = '';
      try{ actual = asText(w.getValue()); }catch(e){ actual = ''; }
      return {name:name, ok:true, value:actual};
    }
    var fields = [];
    fields.push(setDistrictLevel());
    fields.push(setPlain('_DISTRICT_LVL_NAME', '省'));
    var level = fields[0];
    var clicked = '';
    if(level.ok){
      window.top.__RPA100_CAPTURE = {state:'idle', url:''};
      try{
        var btn = findWidget('FORMSUBMIT');
        if(btn && typeof btn.doClick === 'function'){ btn.doClick(); clicked = 'widget'; }
      }catch(e){}
      if(!clicked){
        try{
          var holder = st.W.document.getElementById('fr-btn-FORMSUBMIT')
                    || st.W.document.querySelector('[widgetname="FORMSUBMIT"]');
          if(holder){
            var real = holder.querySelector ? holder.querySelector('button') : null;
            (real || holder).click();
            clicked = 'dom';
          }
        }catch(e){}
      }
      if(!clicked && st.report && typeof st.report.parameterCommit === 'function'){
        st.report.parameterCommit();
        clicked = 'parameterCommit';
      }
    }
    return JSON.stringify({ok:true, fields:fields, clicked:clicked});
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_CAPTURE_STATUS = r"""
return (function(){
  try{
    var cap = window.top.__RPA100_CAPTURE;
    if(!cap) return JSON.stringify({ok:true, state:'idle'});
    return JSON.stringify({
      ok:true,
      state:String(cap.state || 'idle'),
      url:String(cap.url || ''),
      msg:String(cap.msg || '')
    });
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_EXPORT = r"""
(function(){
  try{
    window.top.__RPA100DL = {state:'pending'};
    var st = window.top.__RPA100;
    if(!st){ window.top.__RPA100DL = {state:'error', msg:'未初始化'}; return 'error'; }
    var W = st.W;
    var BASE = (W.location && W.location.origin) || location.origin;
    var sid = st.sid;
    try{ if(W.FR && W.FR.SessionMgr && W.FR.SessionMgr.getSessionID) sid = W.FR.SessionMgr.getSessionID() || sid; }catch(e){}
    try{ if(W.Report && W.Report.SessionMgr && W.Report.SessionMgr.get) sid = W.Report.SessionMgr.get() || sid; }catch(e){}
    try{ if(W.contentPane && W.contentPane.sessionID) sid = W.contentPane.sessionID || sid; }catch(e){}
    var aftertoexcel = null;
    try{
      var html = W.document.documentElement.outerHTML;
      var m = html.match(/dbCommit\(\{jsConfId:"([0-9a-f\-]{30,})"/g) || [];
      if(m.length > 1){ aftertoexcel = m[1].match(/"([0-9a-f\-]{30,})"/)[1]; }
    }catch(e){}
    function toB64(bytes){
      var CH = 0x8000, s = '';
      for(var i=0;i<bytes.length;i+=CH){
        s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
      }
      return btoa(s);
    }
    (async function(){
      try{
        function post(url, body){
          var h = {
            'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
            'X-Requested-With': 'XMLHttpRequest'
          };
          if(sid){ h['sessionID'] = sid; }
          return W.fetch(url, {method:'POST', headers:h, body:body, credentials:'include'});
        }
        var checkHeaders = {'X-Requested-With':'XMLHttpRequest'};
        if(sid){ checkHeaders['sessionID'] = sid; }
        await W.fetch(BASE + '/webroot/decision/view/report?op=export&cmd=check_register',
                      {credentials:'include', headers:checkHeaders});
        await post(BASE + '/webroot/decision/export/check/font', 'format=excel');
        try{
          for(var pi=0; pi<10; pi++){
            var pollResp = await post(
              BASE + '/webroot/decision/view/report',
              'op=export&cmd=export_polling&type=excel&data=' + Date.now()
            );
            var pollText = '';
            try{ pollText = await pollResp.text(); }catch(e){}
            var pollObj = null;
            try{ pollObj = JSON.parse(pollText); }catch(e){}
            if(!pollObj || !pollObj.isExporting){ break; }
            await new Promise(function(resolve){ setTimeout(resolve, 500); });
          }
        }catch(e){}
        if(aftertoexcel){
          await post(BASE + '/webroot/decision/view/report?op=dbcommit',
                     '__parameters__=' + encodeURIComponent(JSON.stringify({jsConfId:aftertoexcel})));
        }
        var resp = await post(BASE + '/webroot/decision/view/report',
                     'op=export&sessionID=' + encodeURIComponent(sid || '')
                     + '&format=excel&extype=simple');
        var buf = await resp.arrayBuffer();
        var u8 = new Uint8Array(buf.slice(0, 4));
        if(!(u8[0] === 80 && u8[1] === 75 && u8[2] === 3 && u8[3] === 4)){
          window.top.__RPA100DL = {
            state:'error',
            msg:'非 xlsx，魔数=' + u8.join(',') + ', bytes=' + buf.byteLength
          };
          return;
        }
        window.top.__RPA100DL = {
          state:'done', b64:toB64(new Uint8Array(buf)), sid:sid, bytes:buf.byteLength
        };
      }catch(e){
        window.top.__RPA100DL = {state:'error', msg:String(e && e.message || e)};
      }
    })();
    return 'started';
  }catch(e){
    window.top.__RPA100DL = {state:'error', msg:String(e && e.message || e)};
    return 'error';
  }
})()
"""

JS_POLL_DL = "return JSON.stringify(window.top.__RPA100DL || {});"

# ---------------- 两跳进入报表页 ----------------

JS_HOP_INIT = r"""
return (function(){
  try{
    window.top.__RPA100_HOP = {state:'idle', raw:''};
    var W = window;
    function capture(url, txt){
      try{
        if(String(url || '').indexOf('buildThirdSystemAccessUrl') === -1) return;
        window.top.__RPA100_HOP = {
          state:'done', url:String(url), raw:String(txt || '')
        };
      }catch(e){
        window.top.__RPA100_HOP = {
          state:'error', url:String(url), msg:String(e && e.message || e)
        };
      }
    }
    if(!W.__RPA100_HOP_HOOKED){
      W.__RPA100_HOP_HOOKED = true;
      try{
        if(typeof W.fetch === 'function'){
          var origFetch = W.fetch;
          W.fetch = function(input, init){
            var url = '';
            try{
              url = (typeof input === 'string') ? input
                  : ((input && input.url) || String(input || ''));
            }catch(e){}
            var p = origFetch.apply(this, arguments);
            try{
              if(String(url).indexOf('buildThirdSystemAccessUrl') !== -1){
                p.then(function(resp){
                  try{
                    return resp.clone().text().then(function(txt){
                      capture(url, txt);
                    });
                  }catch(e){ capture(url, ''); }
                }).catch(function(e){
                  window.top.__RPA100_HOP = {
                    state:'error', url:String(url),
                    msg:String(e && e.message || e)
                  };
                });
              }
            }catch(e){}
            return p;
          };
        }
      }catch(e){}
      try{
        var proto = W.XMLHttpRequest && W.XMLHttpRequest.prototype;
        if(proto && !proto.__rpa100_hop_hooked){
          proto.__rpa100_hop_hooked = true;
          var origOpen = proto.open;
          var origSend = proto.send;
          proto.open = function(method, url){
            try{ this.__rpa100_hurl = String(url || ''); }catch(e){}
            return origOpen.apply(this, arguments);
          };
          proto.send = function(){
            var xhr = this;
            try{
              var url = xhr.__rpa100_hurl || '';
              if(String(url).indexOf('buildThirdSystemAccessUrl') !== -1){
                xhr.addEventListener('load', function(){
                  var txt = '';
                  try{ txt = xhr.responseText || ''; }catch(e){}
                  capture(url, txt);
                });
              }
            }catch(e){}
            return origSend.apply(this, arguments);
          };
        }
      }catch(e){}
    }
    return JSON.stringify({ok:true, href:String(location.href || ''),
                           ready:String(document.readyState || '')});
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_HOP_CLICK_TEXT = r"""
return (function(){
  try{
    var text = __TEXT__;
    function norm(v){ return String(v || '').replace(/\s+/g, '').trim(); }
    function visible(el){
      try{
        var st = window.getComputedStyle(el);
        if(!st || st.display === 'none' || st.visibility === 'hidden'
           || parseFloat(st.opacity || '1') === 0){ return false; }
        var rect = el.getBoundingClientRect();
        return rect.width > 0 && rect.height > 0;
      }catch(e){ return false; }
    }
    var nodes = document.querySelectorAll('a,button,span,li,div,p,i,em,b,label');
    var exact = [], partial = [];
    for(var i=0;i<nodes.length;i++){
      var el = nodes[i];
      var t = norm(el.textContent);
      if(!visible(el)) continue;
      var attrText = norm((el.getAttribute && (el.getAttribute('title')
                        || el.getAttribute('aria-label'))) || '');
      if(!t && !attrText) continue;
      if(attrText && attrText === text && exact.indexOf(el) === -1){
        exact.push(el);
        continue;
      }
      if(t === text){ exact.push(el); }
      else if((t.indexOf(text) !== -1 && t.length <= text.length + 12)
              || (attrText && attrText.indexOf(text) !== -1)){
        partial.push(el);
      }
    }
    var cands = exact.length ? exact : partial;
    if(!cands.length){
      return JSON.stringify({ok:false, err:'页面未找到可点击文本：' + text});
    }
    cands.sort(function(a, b){
      var ca = a.querySelectorAll ? a.querySelectorAll('*').length : 0;
      var cb = b.querySelectorAll ? b.querySelectorAll('*').length : 0;
      return ca - cb;
    });
    var target = cands[0];
    try{ target.scrollIntoView({block:'center'}); }catch(e){}
    try{
      target.dispatchEvent(new MouseEvent('mouseover', {bubbles:true}));
      target.dispatchEvent(new MouseEvent('mouseenter', {bubbles:true}));
    }catch(e){}
    try{ target.click(); }
    catch(e){
      try{
        target.dispatchEvent(new MouseEvent('click', {bubbles:true, cancelable:true, view:window}));
      }catch(e2){ return JSON.stringify({ok:false, err:String(e2 && e2.message || e2)}); }
    }
    return JSON.stringify({ok:true, count:cands.length,
                           text:norm(target.textContent).slice(0, 60)});
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_HOP_CLICK_TITLE = r"""
return (function(){
  try{
    var title = __TITLE__;
    var nodes = document.querySelectorAll('[title]');
    var best = null;
    for(var i=0;i<nodes.length;i++){
      var el = nodes[i];
      if(String(el.getAttribute('title') || '') !== title) continue;
      var ok = false;
      try{
        var st = window.getComputedStyle(el);
        var rect = el.getBoundingClientRect();
        ok = st && st.display !== 'none' && st.visibility !== 'hidden'
             && rect.width > 0 && rect.height > 0;
      }catch(e){ ok = false; }
      if(ok){ best = el; break; }
      if(!best) best = el;
    }
    if(!best){
      return JSON.stringify({ok:false, err:'未找到 title=' + title});
    }
    try{ best.scrollIntoView({block:'center'}); }catch(e){}
    try{
      best.dispatchEvent(new MouseEvent('mouseover', {bubbles:true}));
      best.dispatchEvent(new MouseEvent('mouseenter', {bubbles:true}));
    }catch(e){}
    try{ best.click(); }
    catch(e){
      try{
        best.dispatchEvent(new MouseEvent('click', {bubbles:true, cancelable:true, view:window}));
      }catch(e2){ return JSON.stringify({ok:false, err:String(e2 && e2.message || e2)}); }
    }
    return JSON.stringify({ok:true, tag:best.tagName,
                           title:String(best.getAttribute('title') || '')});
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_HOP_STATUS = r"""
return (function(){
  try{
    var hop = window.top.__RPA100_HOP;
    if(!hop) return JSON.stringify({ok:true, state:'idle'});
    return JSON.stringify({
      ok:true,
      state:String(hop.state || 'idle'),
      url:String(hop.url || ''),
      raw:String(hop.raw || ''),
      msg:String(hop.msg || '')
    });
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

_JS_FIND_USER_CODE = r"""
function __findUserCode(){
  function scan(value, depth){
    if(depth > 6 || value == null) return '';
    if(typeof value === 'string'){
      var s = value.trim();
      if(s.charAt(0) === '{' || s.charAt(0) === '['){
        try{ return scan(JSON.parse(s), depth + 1); }catch(e){ return ''; }
      }
      return '';
    }
    if(typeof value === 'object'){
      var direct = value.userCode || value.user_code || value.userCodeStr;
      if(typeof direct === 'string' && direct.trim()) return direct.trim();
      for(var k in value){
        if(!Object.prototype.hasOwnProperty.call(value, k)) continue;
        var hit = scan(value[k], depth + 1);
        if(hit) return hit;
      }
    }
    return '';
  }
  function fromStorage(storage, filterUser){
    try{
      for(var i=0;i<storage.length;i++){
        var key = String(storage.key(i) || '');
        if(filterUser && key.toLowerCase().indexOf('user') === -1) continue;
        var hit = scan(storage.getItem(key), 0);
        if(hit) return hit;
      }
    }catch(e){}
    return '';
  }
  try{
    var hit = fromStorage(sessionStorage, true);
    if(hit) return hit;
    hit = fromStorage(sessionStorage, false);
    if(hit) return hit;
  }catch(e){}
  try{
    var hit2 = fromStorage(localStorage, true);
    if(hit2) return hit2;
    hit2 = fromStorage(localStorage, false);
    if(hit2) return hit2;
  }catch(e){}
  return '';
}
"""

JS_SPA_INFO = (
    "return (function(){\n"
    + _JS_FIND_USER_CODE
    + "\n  try{\n"
    "    return JSON.stringify({ok:true, href:String(location.href || ''),\n"
    "      ready:String(document.readyState || ''), userCode:__findUserCode()});\n"
    "  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }\n"
    "})();\n"
)

JS_OPEN_REPORT_FORM = (
    "return (function(){\n"
    + _JS_FIND_USER_CODE
    + "\n  try{\n"
    "    var href = String(location.href || '');\n"
    "    if(href.indexOf('10.2.99.234') !== -1\n"
    "       || href.indexOf('/webroot/decision/view/report') !== -1){\n"
    "      return JSON.stringify({ok:false, already:true, href:href});\n"
    "    }\n"
    "    var userCode = __findUserCode() || __FALLBACK_USER__;\n"
    "    var form = document.createElement('form');\n"
    "    form.method = 'POST';\n"
    "    form.action = __REPORT_URL__;\n"
    "    form.style.display = 'none';\n"
    "    function add(name, value){\n"
    "      var input = document.createElement('input');\n"
    "      input.type = 'hidden'; input.name = name; input.value = value;\n"
    "      form.appendChild(input);\n"
    "    }\n"
    "    add('viewlet', __VIEWLET__);\n"
    "    add('user_code', userCode);\n"
    "    document.body.appendChild(form);\n"
    "    form.submit();\n"
    "    return JSON.stringify({ok:true, userCode:userCode, href:href});\n"
    "  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }\n"
    "})();\n"
)


def _web():
    from packages.webdriver import webClient

    return webClient


def report_url(user_code: str = "") -> str:
    """量收分析页面地址：url.txt 链接 + viewlet / user_code 参数。"""
    query = urlencode(
        {
            "viewlet": REPORT_VIEWLET,
            "user_code": (user_code or "").strip(),
        }
    )
    return "%s?%s" % (REPORT_URL, query)


def extract_access_url(payload) -> str:
    """解析第一跳 buildThirdSystemAccessUrl 响应，返回第二跳 accessUrl。"""
    if isinstance(payload, str):
        obj = json.loads(payload)
    else:
        obj = payload
    if not isinstance(obj, dict):
        raise ValueError("GN-100 第一跳响应不是 JSON 对象")
    access_url = str(obj.get("accessUrl") or "").strip()
    if not access_url.startswith(("http://", "https://")):
        raise ValueError("GN-100 第一跳响应缺少有效 accessUrl")
    return access_url


def _spa_info(wc) -> dict:
    try:
        return _as_obj(wc.execute_script(JS_SPA_INFO))
    except Exception as exc:
        return {"ok": False, "err": str(exc)}


def _click_portal_text(wc, text: str) -> dict:
    script = JS_HOP_CLICK_TEXT.replace(
        "__TEXT__", json.dumps(text, ensure_ascii=False)
    )
    return _as_obj(wc.execute_script(script))


def _click_portal_title(wc, title: str) -> dict:
    script = JS_HOP_CLICK_TITLE.replace(
        "__TITLE__", json.dumps(title, ensure_ascii=False)
    )
    return _as_obj(wc.execute_script(script))


def _hop_status(wc) -> dict:
    return _as_obj(wc.execute_script(JS_HOP_STATUS))


def _is_report_page(href: str) -> bool:
    text = str(href or "")
    return "10.2.99.234" in text or "/webroot/decision/view/report" in text


def _ensure_portal_page(wc, *, timeout: float = HOP_TIMEOUT) -> None:
    """确认当前在新一代门户页（10.4.188.1/portal/a），不在则打开门户。"""
    info = _spa_info(wc)
    href = str(info.get("href") or "")
    if "10.4.188.1" not in href:
        slog.info("GN-100 当前不在新一代门户，打开 %s", PORTAL_URL)
        wc.open(PORTAL_URL)
        deadline = time.time() + max(float(timeout), 0.1)
        while True:
            info = _spa_info(wc)
            href = str(info.get("href") or "")
            ready = str(info.get("ready") or "")
            if "10.4.188.1" in href and ready in ("complete", "interactive"):
                return
            if time.time() >= deadline:
                raise RuntimeError(
                    "GN-100 新一代门户页未就绪 href=%s err=%s"
                    % (href, info.get("err"))
                )
            time.sleep(POLL_INTERVAL)


def first_hop_access_url(wc, *, timeout: float = HOP_TIMEOUT) -> str:
    """第一跳：点击门户菜单（含 title="业务量收报表"），取 buildThirdSystemAccessUrl 的 accessUrl。"""
    _ensure_portal_page(wc, timeout=timeout)
    deadline = time.time() + max(float(timeout), 0.1)
    attempt = 0

    def wait_hop(until: float) -> str | None:
        while time.time() < until:
            status = _hop_status(wc)
            state = str(status.get("state") or "")
            if state == "done":
                raw = str(status.get("raw") or "")
                try:
                    access_url = extract_access_url(raw)
                except Exception as exc:
                    raise RuntimeError(
                        "GN-100 第一跳响应解析失败：%s" % exc
                    ) from exc
                slog.info("GN-100 第一跳成功 accessUrl=%s", access_url)
                return access_url
            if state == "error":
                slog.warning(
                    "GN-100 第一跳捕获异常：%s",
                    status.get("msg") or status.get("err"),
                )
                return None
            time.sleep(POLL_INTERVAL)
        return None

    while time.time() < deadline:
        attempt += 1
        init = _as_obj(wc.execute_script(JS_HOP_INIT))
        if not init.get("ok"):
            raise RuntimeError(
                "GN-100 第一跳初始化失败：%s" % init.get("err")
            )
        # 录制确认：第一跳前需点击 //*[@title="业务量收报表"]
        titled = _click_portal_title(wc, "业务量收报表")
        if titled.get("ok"):
            slog.info(
                "GN-100 第一跳已点击 title=业务量收报表 attempt=%d", attempt
            )
            access = wait_hop(min(deadline, time.time() + 3.0))
            if access:
                return access
        # 兼容门户菜单折叠：先点「更多」，再点业务量收报表 / 寄递业务量收报表
        _click_portal_text(wc, "更多")
        time.sleep(0.4)
        titled = _click_portal_title(wc, "业务量收报表")
        if titled.get("ok"):
            slog.info(
                "GN-100 第一跳已点击「更多」后 title=业务量收报表 attempt=%d",
                attempt,
            )
            access = wait_hop(min(deadline, time.time() + 3.0))
            if access:
                return access
        clicked = _click_portal_text(wc, "寄递业务量收报表")
        if clicked.get("ok"):
            slog.info(
                "GN-100 第一跳已点击「寄递业务量收报表」attempt=%d", attempt
            )
            access = wait_hop(min(deadline, time.time() + 4.0))
            if access:
                return access
        else:
            slog.warning(
                "GN-100 第一跳未找到门户菜单（attempt=%d）：%s",
                attempt,
                clicked.get("err") or titled.get("err"),
            )
        time.sleep(0.5)
    raise RuntimeError("GN-100 第一跳超时：未获取到 accessUrl")


def second_hop_open_report(
    wc,
    access_url: str,
    *,
    fallback_user_code: str = "",
    timeout: float = HOP_TIMEOUT,
) -> None:
    """第二跳：打开 accessUrl 进入量收分析门户，并进入 10.2.99.234 报表页。"""
    slog.info("GN-100 第二跳打开 accessUrl=%s", access_url)
    wc.open(access_url)
    deadline = time.time() + max(float(timeout), 0.1)
    first_second_seen = 0.0
    form_submitted = False
    while time.time() < deadline:
        info = _spa_info(wc)
        href = str(info.get("href") or "")
        if _is_report_page(href):
            slog.info("GN-100 第二跳已进入报表页 href=%s", href)
            return
        if "10.5.136.19" in href:
            now = time.time()
            if not first_second_seen:
                first_second_seen = now
                slog.info("GN-100 第二跳已打开量收分析门户 href=%s", href)
            ready = str(info.get("ready") or "")
            user_code = str(info.get("userCode") or "")
            spa_ready = (
                "/ls/" in href or "/micro_ls/" in href or bool(user_code)
            )
            if (
                not form_submitted
                and ready == "complete"
                and (spa_ready or now - first_second_seen >= 5.0)
            ):
                script = (
                    JS_OPEN_REPORT_FORM
                    .replace(
                        "__REPORT_URL__",
                        json.dumps(REPORT_URL, ensure_ascii=False),
                    )
                    .replace(
                        "__VIEWLET__",
                        json.dumps(REPORT_VIEWLET, ensure_ascii=False),
                    )
                    .replace(
                        "__FALLBACK_USER__",
                        json.dumps(
                            (fallback_user_code or "").strip(),
                            ensure_ascii=False,
                        ),
                    )
                )
                result = _as_obj(wc.execute_script(script))
                if result.get("already"):
                    continue
                if result.get("ok"):
                    form_submitted = True
                    slog.info(
                        "GN-100 第二跳提交报表表单 user_code=%s",
                        result.get("userCode"),
                    )
                    nav_deadline = time.time() + max(float(timeout), 0.1)
                    while time.time() < nav_deadline:
                        info2 = _spa_info(wc)
                        href2 = str(info2.get("href") or "")
                        if _is_report_page(href2):
                            slog.info(
                                "GN-100 第二跳已进入报表页 href=%s", href2
                            )
                            return
                        time.sleep(POLL_INTERVAL)
                    raise RuntimeError(
                        "GN-100 第二跳提交报表表单后未进入报表页"
                    )
                slog.warning(
                    "GN-100 第二跳提交报表表单失败：%s",
                    result.get("err"),
                )
        time.sleep(POLL_INTERVAL)
    raise RuntimeError(
        "GN-100 第二跳超时：未进入量收报表页 accessUrl=%s" % access_url
    )


def _as_obj(value) -> dict:
    if isinstance(value, dict):
        return value
    if isinstance(value, str) and value.strip():
        try:
            obj = json.loads(value)
        except json.JSONDecodeError:
            return {"ok": False, "err": value[:300]}
        return obj if isinstance(obj, dict) else {"ok": False, "err": "返回值非对象"}
    return {"ok": False, "err": "返回值空"}


def init_report(wc, *, timeout: float = PAGE_READY_TIMEOUT) -> dict:
    """等待报表参数面板就绪。"""
    deadline = time.time() + max(float(timeout), 0.1)
    last: dict = {}
    while True:
        last = _as_obj(wc.execute_script(JS_INIT))
        if last.get("ok"):
            return last
        if time.time() >= deadline:
            raise RuntimeError(
                "量收分析报表页未就绪（已等待 %.0fs）：%s"
                % (timeout, last.get("err"))
            )
        time.sleep(POLL_INTERVAL)


def open_report(
    wc, *, user_code: str = "", timeout: float = PAGE_READY_TIMEOUT
) -> dict:
    """两跳进入量收分析报表页并等待参数面板。"""
    access_url = first_hop_access_url(wc)
    second_hop_open_report(
        wc,
        access_url,
        fallback_user_code=user_code,
        timeout=max(float(timeout), HOP_TIMEOUT),
    )
    return init_report(wc, timeout=timeout)


def build_query_config(data_date: str, kind: str) -> dict:
    """构造页面参数面板设置值（对齐需求筛选条件 + HAR）。"""
    codes = DATASET_PRODUCT_CODES.get(kind)
    names = DATASET_PRODUCT_NAMES.get(kind)
    if not codes or not names:
        raise ValueError("GN-100 未知数据集：%r" % (kind,))
    return {
        "start": data_date[:10],
        "end": data_date[:10],
        "display": QUERY_DISPLAY,
        "display_name": QUERY_DISPLAY_NAME,
        "unit": QUERY_UNIT,
        "unit_name": QUERY_UNIT_NAME,
        "district_lvl": QUERY_DISTRICT_LVL,
        "district_lvl_name": QUERY_DISTRICT_LVL_NAME,
        "district": list(QUERY_DISTRICT),
        "district_name": QUERY_DISTRICT_NAME,
        "dynamic_index": list(QUERY_DYNAMIC_INDEX),
        "dynamic_index_name": QUERY_DYNAMIC_INDEX_NAME,
        "prod_class": list(codes),
        "prod_class_name": ",".join(names),
        "doc_type": list(QUERY_DOC_TYPE),
        "doc_type_name": QUERY_DOC_TYPE_NAME,
        "date_type": QUERY_DATE_TYPE,
        "target_period": list(QUERY_TARGET_PERIOD),
        "target_period_name": QUERY_TARGET_PERIOD_NAME,
    }


_REQUIRED_WIDGETS = (
    "_START_DAY",
    "_END_DAY",
    "_DISPLAY",
    "_UNIT",
    "_DISTRICT",
    "_DYNAMIC_INDEX",
    "_PROD_CLASS",
    "_TARGET_PERIOD",
)


def apply_filters(wc, data_date: str, kind: str) -> None:
    """设置筛选条件并点击查询。"""
    cfg = build_query_config(data_date, kind)
    script = JS_SET_PARAMS.replace(
        _HIDDEN_SEED, json.dumps(cfg, ensure_ascii=False)
    )
    result = _as_obj(wc.execute_script(script))
    if not result.get("ok"):
        raise RuntimeError(
            "GN-100 设置查询条件失败 kind=%s：%s"
            % (kind, result.get("err"))
        )
    fields = result.get("fields") or []
    failed = [
        item.get("name")
        for item in fields
        if item.get("name") in _REQUIRED_WIDGETS and not item.get("ok")
    ]
    if failed:
        raise RuntimeError(
            "GN-100 页面控件设置失败 kind=%s：%s"
            % (kind, failed)
        )
    # _DISTRICT 变化会异步刷新 _DISTRICT_LVL 选项，稍候再显式选中「省」并提交查询
    time.sleep(0.5)
    last_error = ""
    for attempt in range(1, 4):
        submit = _as_obj(wc.execute_script(JS_SUBMIT_QUERY))
        if not submit.get("ok"):
            last_error = str(submit.get("err") or "")
            slog.warning(
                "GN-100 提交查询前选择[省]失败 kind=%s attempt=%d：%s",
                kind,
                attempt,
                last_error,
            )
            time.sleep(0.5)
            continue
        fields2 = submit.get("fields") or []
        level = next(
            (
                item
                for item in fields2
                if item.get("name") == "_DISTRICT_LVL"
            ),
            {},
        )
        if level.get("ok"):
            if not submit.get("clicked"):
                raise RuntimeError(
                    "GN-100 未能点击查询按钮 kind=%s" % kind
                )
            return
        last_error = str(level.get("err") or level.get("value") or "")
        slog.warning(
            "GN-100 页面未选中[省] kind=%s attempt=%d value=%s",
            kind,
            attempt,
            level.get("value"),
        )
        time.sleep(0.5)
    raise RuntimeError(
        "GN-100 页面选择[省]失败 kind=%s：%s" % (kind, last_error)
    )


def capture_status(wc) -> dict:
    """读取 page_content 响应捕获状态（查询完成信号）。"""
    return _as_obj(wc.execute_script(JS_CAPTURE_STATUS))


def wait_query_done(
    wc,
    *,
    data_date: str,
    kind: str,
    timeout: float = QUERY_RESULT_TIMEOUT,
) -> None:
    """等待页面完成本次查询的 page_content 响应。"""
    deadline = time.time() + max(float(timeout), 0.1)
    while True:
        status = capture_status(wc)
        state = str(status.get("state") or "")
        if state == "error":
            raise RuntimeError(
                "GN-100 查询响应异常 kind=%s 数据日=%s：%s"
                % (kind, data_date, status.get("msg") or status.get("err"))
            )
        if state == "done":
            return
        if time.time() >= deadline:
            raise RuntimeError(
                "GN-100 等待查询完成超时 kind=%s 数据日=%s state=%s err=%s"
                % (
                    kind,
                    data_date,
                    state or status.get("err"),
                    status.get("msg") or status.get("err"),
                )
            )
        time.sleep(POLL_INTERVAL)


def _poll_download(wc, *, timeout: float = EXPORT_TIMEOUT) -> dict:
    deadline = time.time() + max(float(timeout), 0.1)
    last: dict = {}
    while True:
        last = _as_obj(wc.execute_script(JS_POLL_DL))
        state = str(last.get("state") or "")
        if state in ("done", "error"):
            return last
        if time.time() >= deadline:
            raise TimeoutError(
                "GN-100 导出 xlsx 超时（%.0fs），最后状态=%r"
                % (timeout, last)
            )
        time.sleep(POLL_INTERVAL)


def export_xlsx(wc, out_path: str, *, timeout: float = EXPORT_TIMEOUT) -> str:
    """调用 FineReport 导出接口下载 xlsx 并落盘。"""
    started = wc.execute_script(JS_EXPORT)
    if started == "error":
        raise RuntimeError("GN-100 导出脚本未启动")
    result = _poll_download(wc, timeout=timeout)
    if result.get("state") != "done":
        raise RuntimeError("GN-100 导出失败：%s" % result.get("msg"))
    b64 = result.get("b64")
    if not isinstance(b64, str) or not b64:
        raise RuntimeError("GN-100 导出结果为空")
    data = base64.b64decode(b64)
    if not data.startswith(b"PK\x03\x04"):
        raise ValueError("GN-100 导出内容不是 xlsx")
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    staged = out_path + ".part"
    try:
        with open(staged, "wb") as handle:
            handle.write(data)
        os.replace(staged, out_path)
    except Exception:
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        raise
    slog.info(
        "GN-100 导出 xlsx 成功：%s bytes=%d", out_path, len(data)
    )
    return out_path


def download_dataset(
    wc,
    data_date: str,
    kind: str,
    out_path: str,
    *,
    attempts: int = QUERY_RETRY_TIMES,
) -> str:
    """设置条件、查询并导出指定数据集的 xlsx；单表失败重试三次。"""
    from sudi_rpa.scenarios.gn_100._report import read_raw_xlsx

    last_exc: Exception | None = None
    for attempt in range(1, max(int(attempts), 1) + 1):
        try:
            slog.info(
                "GN-100 导出开始 kind=%s 数据日=%s attempt=%d/%d",
                kind,
                data_date,
                attempt,
                attempts,
            )
            init_report(wc, timeout=15.0)
            apply_filters(wc, data_date, kind)
            wait_query_done(wc, data_date=data_date, kind=kind)
            export_xlsx(wc, out_path)
            # 导出文件立即按表校验（数据日、产品分类、全国/省份行）
            read_raw_xlsx(out_path, kind, data_date)
            slog.info("GN-100 导出校验成功 kind=%s 数据日=%s", kind, data_date)
            return out_path
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            slog.warning(
                "GN-100 导出失败 kind=%s 数据日=%s attempt=%d/%d：%s",
                kind,
                data_date,
                attempt,
                attempts,
                exc,
            )
            if os.path.isfile(out_path):
                try:
                    os.remove(out_path)
                except OSError:
                    pass
            time.sleep(1.0)
    raise RuntimeError(
        "GN-100 导出失败 kind=%s 数据日=%s（已重试 %d 次）：%s"
        % (kind, data_date, attempts, last_exc)
    ) from last_exc


def download_all(
    data_date: str,
    out_paths: dict[str, str],
    *,
    user_code: str = "",
    wc=None,
) -> dict[str, str]:
    """打开页面并依次导出两份原始数据 xlsx（原始数据1 / 原始数据2）。"""
    client = wc or _web()
    open_report(client, user_code=user_code)
    saved: dict[str, str] = {}
    for kind in (DATA1, DATA2):
        out_path = out_paths.get(kind)
        if not out_path:
            raise ValueError("GN-100 未提供原始数据输出路径：%s" % kind)
        download_dataset(client, data_date, kind, out_path)
        saved[kind] = out_path
    return saved
