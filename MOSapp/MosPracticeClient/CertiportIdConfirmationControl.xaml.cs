using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Web.WebView2.Core;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace MosPracticeClient
{
    public partial class CertiportIdConfirmationControl : UserControl
    {
        public event EventHandler Verified;
        public event EventHandler<string> NameCaptured;

        enum WebViewMode
        {
            Hidden,
            Background,
            Manual
        }

        const string CertificateScriptCommon =
            @"var BARRIERS=['合格した試験','登録情報','お知らせ','ログアウト','印刷','ようこそ','試験','認定証一覧','デジタル認定証'];
  var STRIP=BARRIERS.concat(['表示モード','姓名の順','本人用','氏名','お名前','名前']);
  var NAME_RE=/([\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff々〆ヵヶ\u3040-\u30ffー]{1,10})[\s\u3000]+([\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff々〆ヵヶ\u3040-\u30ffー]{1,10})/;
  var KANJI_RE=/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff々〆]/;
  var DATE_RE=/\d+\s*年\s*\d+\s*月\s*\d+\s*日/g;
  var MAX_VISIT=20000;
  var ROOT_INFO={inShadow:false,inIframe:false,win:window,noFrames:false};
  var SKIP_TAGS={SCRIPT:1,STYLE:1,NOSCRIPT:1,TEMPLATE:1};
  function norm(t){ return String(t||'').replace(/[\s\u3000]+/g,' ').trim(); }
  function ownText(el){ return norm(el.innerText||el.textContent); }
  function sub(info,shadow,frameWin){
    return {inShadow:shadow||info.inShadow,inIframe:frameWin?true:info.inIframe,win:frameWin||info.win,noFrames:info.noFrames};
  }
  function frameDoc(el){
    if(el.tagName!=='IFRAME' && el.tagName!=='FRAME') return null;
    try{ return el.contentDocument||null; }catch(e){ return null; }
  }
  function walk(root,fn,info,budget){
    budget=budget||{n:0};
    var all;
    try{ all=root.querySelectorAll('*'); }catch(e){ return; }
    for(var i=0;i<all.length;i++){
      var el=all[i];
      if(SKIP_TAGS[el.tagName]) continue;
      if(++budget.n>MAX_VISIT) return;
      fn(el,root,info);
      if(el.shadowRoot) walk(el.shadowRoot,fn,sub(info,true,null),budget);
      if(!info.noFrames){
        var d=frameDoc(el);
        if(d) walk(d,fn,sub(info,false,el.contentWindow),budget);
      }
    }
  }
  function walkText(root,fn,info,budget){
    budget=budget||{n:0};
    var doc=root.nodeType===9?root:root.ownerDocument;
    var tw=doc.createTreeWalker(root,5,function(x){ return (x.nodeType===1 && SKIP_TAGS[x.tagName])?2:1; },false);
    var n;
    while((n=tw.nextNode())){
      if(++budget.n>MAX_VISIT) return;
      if(n.nodeType===3){ fn(n,root,info); continue; }
      if(n.shadowRoot) walkText(n.shadowRoot,fn,sub(info,true,null),budget);
      if(!info.noFrames){
        var d=frameDoc(n);
        if(d) walkText(d,fn,sub(info,false,n.contentWindow),budget);
      }
    }
  }
  function isHeadingText(t){ return t==='デジタル認定証' || /^Digital\s*Certificate$/i.test(t); }
  function collectHeadings(){
    var list=[];
    walkText(document,function(n,root,info){
      var data=n.nodeValue;
      if(data.length>200 || !/デジタル|認定証|digital/i.test(data)) return;
      var p=n.parentNode;
      for(var up=0;up<3 && p && p.nodeType===1;up++){
        var tc=p.textContent;
        if(!tc || tc.length>200) return;
        if(isHeadingText(ownText(p))){
          for(var q=0;q<list.length;q++){ if(list[q].el===p) return; }
          var fs=0, skip=false;
          try{ fs=parseFloat(info.win.getComputedStyle(p).fontSize)||0; }catch(e){}
          try{ skip=!!p.closest('a,button,nav,[role=menuitem],[role=navigation],[role=menu]'); }catch(e){}
          list.push({el:p,root:root,info:info,rect:p.getBoundingClientRect(),fs:fs,skip:skip});
          return;
        }
        p=p.parentNode;
      }
    },ROOT_INFO);
    return list;
  }
  function better(a,b){
    var av=a.rect.width>0?1:0, bv=b.rect.width>0?1:0;
    return av>bv || (av===bv && a.fs>b.fs);
  }
  function pickHeading(list){
    var best=-1, i;
    for(i=0;i<list.length;i++){
      if(list[i].skip) continue;
      if(best<0 || better(list[i],list[best])) best=i;
    }
    if(best>=0) return best;
    for(i=0;i<list.length;i++){
      if(best<0 || better(list[i],list[best])) best=i;
    }
    return (best>=0 && list[best].fs>=18) ? best : -1;
  }
  function hasBarrier(t){
    for(var k=0;k<BARRIERS.length;k++){
      if(t.indexOf(BARRIERS[k])>=0) return true;
    }
    return /Digital\s*Certificate/i.test(t);
  }
  function clean(t){
    t=norm(t).replace(DATE_RE,' ');
    for(var k=0;k<STRIP.length;k++) t=t.split(STRIP[k]).join(' ');
    var toks=t.split(' '), keep=[];
    for(var i=0;i<toks.length;i++){
      if(toks[i] && !/[\d０-９]/.test(toks[i])) keep.push(toks[i]);
    }
    return keep.join(' ');
  }
  function findName(c){
    var re=new RegExp(NAME_RE.source,'g'), m, loose='';
    while((m=re.exec(c))){
      if(KANJI_RE.test(m[1])) return m[1]+' '+m[2];
      if(!loose && m[1].length>=2 && m[2].length>=2) loose=m[1]+' '+m[2];
      re.lastIndex=m.index+m[1].length+1;
    }
    return loose;
  }
  function matchName(t){
    var c=clean(t);
    if(!c || c.length>80) return '';
    return findName(c);
  }
  function containerWidth(el){
    var p=el;
    for(var g=0;g<60;g++){
      var n=p.parentNode;
      if(n && n.nodeType===11) n=n.host;
      if(!n || n.nodeType!==1) return 0;
      var w=n.getBoundingClientRect().width;
      if(w>=300) return w;
      p=n;
    }
    return 0;
  }
  function scanRoot(h){
    var p=h.el, H=h.rect;
    for(var g=0;g<8;g++){
      var n=p.parentNode;
      if(n && n.nodeType===11) n=n.host;
      if(!n || n.nodeType!==1) break;
      var r=n.getBoundingClientRect();
      if(r.width>=300 && r.bottom>=H.bottom+100) return n;
      p=n;
    }
    return h.el.ownerDocument;
  }
  function contentRect(el){
    try{
      var rg=el.ownerDocument.createRange();
      rg.selectNodeContents(el);
      var r=rg.getBoundingClientRect();
      if(r.width>0) return r;
    }catch(e){}
    return el.getBoundingClientRect();
  }
  function windowLines(h){
    var res=[], H=h.rect;
    if(!(H.width>0)) return res;
    var doc=h.el.ownerDocument, tr=contentRect(h.el);
    var hcx=tr.left+tr.width/2, tol=0.35*Math.max(containerWidth(h.el),H.width);
    var nodes=[];
    walkText(scanRoot(h),function(n){
      if(h.el.contains(n)) return;
      var v=norm(n.nodeValue);
      if(!v) return;
      try{
        var rg=doc.createRange();
        rg.selectNodeContents(n);
        var r=rg.getBoundingClientRect();
        if(r.width>0 && r.height>0 && r.top>=H.bottom-2 && r.top<=H.bottom+250
          && Math.abs(r.left+r.width/2-hcx)<=tol) nodes.push({top:r.top,left:r.left,text:v});
      }catch(e){}
    },{inShadow:false,inIframe:h.info.inIframe,win:h.info.win,noFrames:true});
    nodes.sort(function(a,b){ return (a.top-b.top) || (a.left-b.left); });
    var lines=[], cur=null;
    for(var i=0;i<nodes.length;i++){
      if(!cur || Math.abs(nodes[i].top-cur.top)>4){
        cur={top:nodes[i].top,nodes:[]};
        lines.push(cur);
      }
      cur.nodes.push(nodes[i]);
    }
    for(var j=0;j<lines.length && res.length<4;j++){
      var ln=lines[j];
      ln.nodes.sort(function(a,b){ return a.left-b.left; });
      var parts=[];
      for(var k=0;k<ln.nodes.length;k++) parts.push(ln.nodes[k].text);
      var text=parts.join(' ');
      var barrier=hasBarrier(text);
      res.push({top:ln.top,left:ln.nodes[0].left,text:text,barrier:barrier});
      if(barrier) break;
    }
    return res;
  }
  function strategyA(h){
    var lines=windowLines(h);
    for(var i=0;i<lines.length;i++){
      if(lines[i].barrier) return '';
      var r=matchName(lines[i].text);
      if(r) return r;
    }
    return '';
  }
  function textsAfter(h,limit){
    var root=h.root;
    var d=root.nodeType===9?root:root.ownerDocument;
    var tw=d.createTreeWalker(root,4,null,false);
    var out=[], n, started=false, seen=0;
    while((n=tw.nextNode())){
      if(++seen>MAX_VISIT) break;
      if(!started){
        if(h.el.contains(n)) continue;
        if(!(h.el.compareDocumentPosition(n)&4)) continue;
        started=true;
      }
      if(n.parentNode && SKIP_TAGS[n.parentNode.tagName]) continue;
      var s=norm(n.nodeValue);
      if(!s) continue;
      out.push(s);
      if(out.length>=limit) break;
    }
    return out;
  }
  function strategyB(h){
    var cur={el:h.el,root:h.root};
    while(cur){
      var texts=textsAfter(cur,12);
      for(var i=0;i<texts.length;i++){
        if(hasBarrier(texts[i])) return '';
        var r=matchName(texts[i]);
        if(r) return r;
        if(i+1<texts.length && !hasBarrier(texts[i+1])){
          r=matchName(texts[i]+' '+texts[i+1]);
          if(r) return r;
        }
      }
      if(texts.length>=12) return '';
      if(cur.root.host) cur={el:cur.root.host,root:cur.root.host.getRootNode()};
      else cur=null;
    }
    return '';
  }
  function maskText(t){
    t=norm(t).replace(/[^\s@＠]+[@＠][^\s@＠]+/g,'***').split('デジタル認定証').join('\uE000');
    var out='';
    for(const c of t){
      if(c==='\uE000') out+='デジタル認定証';
      else if(/\p{Script=Han}/u.test(c)) out+='漢';
      else if(/\p{Script=Hiragana}/u.test(c)) out+='ひ';
      else if(/\p{Script=Katakana}/u.test(c)) out+='カ';
      else if(/\p{Lu}/u.test(c)) out+='A';
      else if(/\p{L}/u.test(c)) out+='a';
      else if(/\p{N}/u.test(c)) out+='9';
      else if(/[\s\p{P}\p{S}]/u.test(c)) out+=c;
      else out+='?';
    }
    return out;
  }
  function maskAttr(s){
    s=String(s||'');
    if(/[@＠]/.test(s)) return '***';
    s=s.replace(/[0-9a-f]{8,}/gi,'***').replace(/[A-Za-z0-9_-]{24,}/g,'***').replace(/\d+/g,'9');
    if(/[^\x20-\x7e]/.test(s)) s=maskText(s);
    return s.length>80?s.substring(0,80):s;
  }
  function maskPath(p){
    return String(p||'').split('/').map(function(s){
      return (s==='' || /^[A-Za-z_-]{1,40}$/.test(s))?s:'*';
    }).join('/');
  }
  function rectObj(r){
    return {x:Math.round(r.left),y:Math.round(r.top),w:Math.round(r.width),h:Math.round(r.height)};
  }
  function describe(el,rect,text){
    var cls=typeof el.className==='string'?el.className:(el.getAttribute('class')||'');
    return {tag:el.tagName.toLowerCase(),cls:maskAttr(cls),id:maskAttr(el.id),rect:rectObj(rect),
      childCount:el.children.length,maskedText:maskText(text).substring(0,80)};
  }";

        const string ExtractCertificateNameScript =
            @"(function(){
  try{
" + CertificateScriptCommon + @"
    var hs=collectHeadings();
    var idx=pickHeading(hs);
    if(idx<0) return '';
    var h=hs[idx];
    return strategyA(h) || strategyB(h);
  }catch(e){
    return '';
  }
})()";

        const string DiagnoseCertificatePageScript =
            @"(function(){
  try{
" + CertificateScriptCommon + @"
    var out={path:maskPath(location.pathname),host:location.hostname,readyState:document.readyState,
      viewport:{w:window.innerWidth,h:window.innerHeight}};
    var frames=0, framesOk=0, shadows=0;
    walk(document,function(el){
      if(el.shadowRoot) shadows++;
      if(el.tagName==='IFRAME' || el.tagName==='FRAME'){
        frames++;
        if(frameDoc(el)) framesOk++;
      }
    },ROOT_INFO);
    out.iframes=frames;
    out.iframesAccessible=framesOk;
    out.shadowRoots=shadows;
    var hs=collectHeadings();
    out.headings=[];
    for(var i=0;i<hs.length;i++){
      var cls=typeof hs[i].el.className==='string'?hs[i].el.className:(hs[i].el.getAttribute('class')||'');
      out.headings.push({tag:hs[i].el.tagName.toLowerCase(),cls:maskAttr(cls),id:maskAttr(hs[i].el.id),
        rect:rectObj(hs[i].rect),fontSize:hs[i].fs,inShadow:hs[i].info.inShadow,inIframe:hs[i].info.inIframe,
        excluded:hs[i].skip});
    }
    var idx=pickHeading(hs);
    out.chosenHeadingIndex=idx;
    if(idx>=0){
      var h=hs[idx];
      out.following=[];
      var started=false;
      walk(h.root,function(el){
        if(out.following.length>=60) return;
        if(!started){
          if(el===h.el || h.el.contains(el)) return;
          if(!(h.el.compareDocumentPosition(el)&4)) return;
          started=true;
        }
        if(el.children.length>3) return;
        var t=ownText(el);
        if(!t) return;
        out.following.push(describe(el,el.getBoundingClientRect(),t));
      },{inShadow:false,inIframe:h.info.inIframe,win:h.info.win,noFrames:true});
      out.positional=[];
      var lines=windowLines(h);
      for(var j=0;j<lines.length;j++){
        out.positional.push({x:Math.round(lines[j].left),y:Math.round(lines[j].top),
          barrier:lines[j].barrier,maskedText:maskText(lines[j].text).substring(0,80)});
      }
    }else{
      out.sample=[];
      walk(document,function(el){
        if(out.sample.length>=80 || el.children.length>3) return;
        var t=ownText(el);
        if(!t || !/[\u3040-\u30ff\u4e00-\u9fff]/.test(t)) return;
        out.sample.push(describe(el,el.getBoundingClientRect(),t));
      },ROOT_INFO);
    }
    return JSON.stringify(out);
  }catch(e){
    return JSON.stringify({error:'script failed'});
  }
})()";

        const string FillLoginScriptTemplate =
            @"(function(email,password){
  if(location.hostname!=='app.certiport.com') return 'wronghost';
  var inputs=document.querySelectorAll('input');
  var emailEl=null, passEl=null;
  for(var i=0;i<inputs.length;i++){
    var el=inputs[i];
    var t=String(el.type||'').toLowerCase();
    var n=String(el.name||el.id||el.getAttribute('placeholder')||'').toLowerCase();
    if(!emailEl && (t==='email' || n.indexOf('email')>=0 || n.indexOf('user')>=0 || t==='text')) emailEl=el;
    if(!passEl && t==='password') passEl=el;
  }
  function setVal(el,val){
    if(!el) return;
    el.focus();
    el.value=val;
    el.dispatchEvent(new Event('input',{bubbles:true}));
    el.dispatchEvent(new Event('change',{bubbles:true}));
  }
  setVal(emailEl,email);
  setVal(passEl,password);
  var clickables=document.querySelectorAll('button,input[type=submit],a');
  for(var j=0;j<clickables.length;j++){
    var label=String(clickables[j].innerText||clickables[j].value||'').replace(/\s+/g,' ').trim();
    if(/ログイン|log in|sign in/i.test(label)){
      clickables[j].click();
      return 'clicked';
    }
  }
  if(emailEl && passEl) return 'filled';
  return 'missing';
})";

        const string ClickLogoutScript =
            @"(function(){
  var els=document.querySelectorAll('a,button,input,span');
  for(var i=0;i<els.length;i++){
    var label=String(els[i].innerText||els[i].value||'').replace(/\s+/g,' ').trim();
    if(/ログアウト|log off|sign out|logout/i.test(label)){
      els[i].click();
      return 'clicked';
    }
  }
  return 'missing';
})()";

        static readonly string[] AllowedHosts =
        {
            "certiport.com"
        };

        static readonly string[] BlockedContextMenuItems =
        {
            "print",
            "saveAs",
            "saveImageAs",
            "saveLinkAs",
            "inspectElement"
        };

        const int WatchdogSeconds = 60;
        const int PollSeconds = 2;
        const int PostFillTimeoutMs = 15000;

        bool _busy;
        bool _manualMode;
        bool _capturing;
        bool _saving;
        bool _webViewReady;
        bool _fillLoginOnNextLoad;
        int _attemptId;
        int _diagnosedAttemptId = -1;
        int _diagnosisRuns;
        int _manualPollTicks;
        string _diagnosticPath = "";
        string _pendingEmail = "";
        string _capturedCertiportName = "";
        string _mosName = "";
        Task _signOutTask = Task.CompletedTask;
        TaskCompletionSource<bool> _blankNavigation;
        readonly DispatcherTimer _watchdogTimer;
        readonly DispatcherTimer _pollTimer;

        public CertiportIdConfirmationControl()
        {
            InitializeComponent();
            _watchdogTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(WatchdogSeconds) };
            _watchdogTimer.Tick += WatchdogTimer_Tick;
            _pollTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(PollSeconds) };
            _pollTimer.Tick += PollTimer_Tick;
            Loaded += CertiportIdConfirmationControl_Loaded;
            Unloaded += CertiportIdConfirmationControl_Unloaded;
        }

        void CertiportIdConfirmationControl_Loaded(object sender, RoutedEventArgs e)
        {
            if (_busy || _manualMode) return;
            if (ComparePanel.Visibility == Visibility.Visible && !string.IsNullOrEmpty(_capturedCertiportName))
            {
                _mosName = ExamineeStore.Load()?.PersonName ?? "";
                MosNameText.Text = "MOSアプリのお名前: " + _mosName;
                return;
            }
            Reload();
        }

        void CertiportIdConfirmationControl_Unloaded(object sender, RoutedEventArgs e)
        {
            if (!_busy && !_manualMode) return;
            _attemptId++;
            StopTimers();
            _busy = false;
            _manualMode = false;
            _fillLoginOnNextLoad = false;
            PasswordBox.Clear();
            ClearDiagnosticPath();
            ComparePanel.Visibility = Visibility.Collapsed;
            SetWebViewMode(WebViewMode.Hidden);
            UpdatePrerequisite(ExamineeStore.Load());
            SetError("確認を中断しました。もう一度ログインしてください。");
            _ = SignOutQuietAsync();
        }

        void StopTimers()
        {
            _watchdogTimer.Stop();
            _pollTimer.Stop();
        }

        public void Reload()
        {
            if (_saving) return;
            bool wasActive = _busy || _manualMode;
            _attemptId++;
            StopTimers();
            _busy = false;
            _manualMode = false;
            _fillLoginOnNextLoad = false;
            if (wasActive)
                _ = SignOutQuietAsync();
            else
                SetWebViewMode(WebViewMode.Hidden);
            var profile = ExamineeStore.Load();
            EmailBox.Text = profile?.CertiportLoginEmail ?? "";
            PasswordBox.Clear();
            ClearDiagnosticPath();
            ComparePanel.Visibility = Visibility.Collapsed;
            ChoicePanel.Visibility = Visibility.Collapsed;
            ManualNamePanel.Visibility = Visibility.Collapsed;
            _capturedCertiportName = "";
            _mosName = profile?.PersonName ?? "";
            UpdatePrerequisite(profile);
            if (ExamineeStore.IsCertiportVerified)
            {
                StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0x16, 0x65, 0x34));
                StatusText.Text = "確認済みです。デジタル認定証: "
                    + (profile.CertiportDisplayName ?? "")
                    + " / 正しい名前: "
                    + (profile.CertiportCorrectName ?? "");
            }
            else
            {
                StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0xB9, 0x1C, 0x1C));
                StatusText.Text = "";
            }
        }

        void UpdatePrerequisite(ExamineeProfile profile)
        {
            bool registered = ExamineeStore.IsRegistered;
            LoginButton.IsEnabled = registered && !_busy && !_manualMode && !_saving;
            EmailBox.IsEnabled = registered;
            PasswordBox.IsEnabled = registered;
            PrerequisiteText.Text = registered
                ? "大学名タブのお名前: " + (profile?.PersonName ?? "")
                : "先に「大学名」タブで大学名とお名前を登録してください。";
            PrerequisiteText.Foreground = registered
                ? new SolidColorBrush(Color.FromRgb(0x4B, 0x55, 0x63))
                : new SolidColorBrush(Color.FromRgb(0xB4, 0x53, 0x09));
        }

        void SignupButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Process.Start(new ProcessStartInfo(CertiportPortal.SignupUrl) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                SetError("ブラウザを開けませんでした。\n" + ex.Message);
            }
        }

        async void LoginButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                await LoginAsync();
            }
            catch (Exception ex)
            {
                HandleUnexpectedError(ex);
            }
        }

        void HandleUnexpectedError(Exception ex)
        {
            if (_busy || _manualMode)
                FinishBusyError("予期しないエラーが発生しました。\n" + ex.Message);
            else
                SetError("予期しないエラーが発生しました。\n" + ex.Message);
        }

        void RaiseNameCaptured(string name)
        {
            try { NameCaptured?.Invoke(this, name); }
            catch (Exception ex) { Debug.WriteLine("[CertiportIdConfirmation] NameCaptured: " + ex.Message); }
        }

        void RaiseVerified()
        {
            try { Verified?.Invoke(this, EventArgs.Empty); }
            catch (Exception ex) { Debug.WriteLine("[CertiportIdConfirmation] Verified: " + ex.Message); }
        }

        async Task LoginAsync()
        {
            if (_busy || _manualMode || _saving) return;
            if (!ExamineeStore.IsRegistered)
            {
                SetError("先に「大学名」タブで大学名とお名前を登録してください。");
                return;
            }

            string email = (EmailBox.Text ?? "").Trim();
            if (string.IsNullOrEmpty(email) || PasswordBox.SecurePassword == null || PasswordBox.SecurePassword.Length == 0)
            {
                SetError("Certiport ID とパスワードを入力してください。");
                return;
            }

            _busy = true;
            int attempt = ++_attemptId;
            LoginButton.IsEnabled = false;
            ComparePanel.Visibility = Visibility.Collapsed;
            SetBusy("Certiport にログインしています…");
            _pendingEmail = email;
            _fillLoginOnNextLoad = false;
            _capturedCertiportName = "";
            ClearDiagnosticPath();
            StopTimers();
            _watchdogTimer.Start();

            try
            {
                await _signOutTask;
                if (attempt != _attemptId) return;
                SetWebViewMode(WebViewMode.Background);
                await EnsureWebViewAsync();
                if (attempt != _attemptId) return;
                await ClearBrowsingDataAsync();
                if (attempt != _attemptId) return;
                _fillLoginOnNextLoad = true;
                CertiportWebView.CoreWebView2.Navigate(CertiportPortal.LoginUrl);
            }
            catch (Exception ex)
            {
                if (attempt != _attemptId) return;
                FinishBusyError("Certiport 画面を開けませんでした。WebView2 Runtime がインストールされているか確認してください。\n" + ex.Message);
            }
        }

        async Task EnsureWebViewAsync()
        {
            if (_webViewReady && CertiportWebView.CoreWebView2 != null) return;
            string folder = Path.Combine(ExamineeStore.DataDirectory, "webview-certiport");
            Directory.CreateDirectory(folder);
            var env = await CoreWebView2Environment.CreateAsync(null, folder);
            await CertiportWebView.EnsureCoreWebView2Async(env);
            var core = CertiportWebView.CoreWebView2;

            var settings = core.Settings;
            settings.IsPasswordAutosaveEnabled = false;
            settings.IsGeneralAutofillEnabled = false;
            settings.AreDevToolsEnabled = false;
            settings.AreHostObjectsAllowed = false;
            settings.IsWebMessageEnabled = false;
            settings.IsStatusBarEnabled = false;
            settings.AreBrowserAcceleratorKeysEnabled = false;

            CertiportWebView.NavigationCompleted -= CertiportWebView_NavigationCompleted;
            CertiportWebView.NavigationCompleted += CertiportWebView_NavigationCompleted;
            core.NavigationStarting -= CoreWebView2_NavigationStarting;
            core.NavigationStarting += CoreWebView2_NavigationStarting;
            core.NewWindowRequested -= CoreWebView2_NewWindowRequested;
            core.NewWindowRequested += CoreWebView2_NewWindowRequested;
            core.DownloadStarting -= CoreWebView2_DownloadStarting;
            core.DownloadStarting += CoreWebView2_DownloadStarting;
            core.PermissionRequested -= CoreWebView2_PermissionRequested;
            core.PermissionRequested += CoreWebView2_PermissionRequested;
            core.ContextMenuRequested -= CoreWebView2_ContextMenuRequested;
            core.ContextMenuRequested += CoreWebView2_ContextMenuRequested;

            await ClearBrowsingDataAsync();
            _webViewReady = true;
        }

        async Task ClearBrowsingDataAsync()
        {
            var core = CertiportWebView.CoreWebView2;
            if (core == null) return;
            try
            {
                await core.Profile.ClearBrowsingDataAsync();
            }
            catch
            {
                try { core.CookieManager.DeleteAllCookies(); }
                catch { }
            }
        }

        void CoreWebView2_NavigationStarting(object sender, CoreWebView2NavigationStartingEventArgs e)
        {
            if (IsAllowedNavigationUri(e.Uri)) return;
            e.Cancel = true;
            NotifyBlockedNavigation(e.Uri);
        }

        void CoreWebView2_NewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
            if (IsAllowedHttpsUri(e.Uri) && CertiportWebView.CoreWebView2 != null)
                CertiportWebView.CoreWebView2.Navigate(e.Uri);
            else
                NotifyBlockedNavigation(e.Uri);
        }

        void CoreWebView2_ContextMenuRequested(object sender, CoreWebView2ContextMenuRequestedEventArgs e)
        {
            var items = e.MenuItems;
            for (int i = items.Count - 1; i >= 0; i--)
            {
                if (Array.IndexOf(BlockedContextMenuItems, items[i].Name) >= 0)
                    items.RemoveAt(i);
            }
        }

        void CoreWebView2_DownloadStarting(object sender, CoreWebView2DownloadStartingEventArgs e)
        {
            e.Cancel = true;
        }

        void CoreWebView2_PermissionRequested(object sender, CoreWebView2PermissionRequestedEventArgs e)
        {
            e.State = CoreWebView2PermissionState.Deny;
        }

        void NotifyBlockedNavigation(string uri)
        {
            if (_manualMode)
            {
                SetError("Certiport 以外のページは開けません。");
                return;
            }
            if (!_busy) return;

            int attempt = _attemptId;
            string host = uri ?? "";
            Uri parsed;
            if (Uri.TryCreate(host, UriKind.Absolute, out parsed) && !string.IsNullOrEmpty(parsed.Host))
                host = parsed.Host;
            if (host.Length > 80) host = host.Substring(0, 80);
            Dispatcher.BeginInvoke(new Action(() =>
            {
                if (attempt != _attemptId || !_busy || _manualMode) return;
                FinishBusyError("Certiport 以外のページ（" + host + "）へ移動しようとしたため中断しました。");
            }));
        }

        static bool IsAllowedHost(string host)
        {
            foreach (string allowed in AllowedHosts)
            {
                if (host == allowed || host.EndsWith("." + allowed, StringComparison.Ordinal))
                    return true;
            }
            return false;
        }

        static bool TryGetHttpsHost(string uri, out string host)
        {
            host = "";
            Uri parsed;
            if (!Uri.TryCreate(uri, UriKind.Absolute, out parsed)) return false;
            if (!string.Equals(parsed.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)) return false;
            host = parsed.Host.ToLowerInvariant();
            return true;
        }

        static bool IsAllowedHttpsUri(string uri)
        {
            string host;
            return TryGetHttpsHost(uri, out host) && IsAllowedHost(host);
        }

        static bool IsAllowedNavigationUri(string uri)
        {
            return string.Equals(uri, "about:blank", StringComparison.OrdinalIgnoreCase)
                || IsAllowedHttpsUri(uri);
        }

        void SetWebViewMode(WebViewMode mode)
        {
            switch (mode)
            {
                case WebViewMode.Manual:
                    TopRow.Height = new GridLength(2, GridUnitType.Star);
                    WebViewRow.Height = new GridLength(3, GridUnitType.Star);
                    WebViewHost.Height = double.NaN;
                    WebViewHost.Margin = new Thickness(24, 0, 24, 24);
                    WebViewGuideText.Visibility = Visibility.Visible;
                    WebViewBorder.BorderThickness = new Thickness(1);
                    WebViewHost.Visibility = Visibility.Visible;
                    ShowDiagnosticPath();
                    break;
                case WebViewMode.Background:
                    TopRow.Height = GridLength.Auto;
                    WebViewRow.Height = new GridLength(1, GridUnitType.Star);
                    WebViewHost.Height = 1;
                    WebViewHost.Margin = new Thickness(0);
                    WebViewGuideText.Visibility = Visibility.Collapsed;
                    DiagnosticPathText.Visibility = Visibility.Collapsed;
                    WebViewBorder.BorderThickness = new Thickness(0);
                    WebViewHost.Visibility = Visibility.Visible;
                    break;
                default:
                    TopRow.Height = GridLength.Auto;
                    WebViewRow.Height = new GridLength(1, GridUnitType.Star);
                    DiagnosticPathText.Visibility = Visibility.Collapsed;
                    WebViewHost.Visibility = Visibility.Collapsed;
                    break;
            }
        }

        string GetCurrentUrl()
        {
            try { return CertiportWebView.Source != null ? CertiportWebView.Source.AbsoluteUri : ""; }
            catch { return ""; }
        }

        void WatchdogTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                _watchdogTimer.Stop();
                if (_busy && !_manualMode)
                    FinishBusyError("ログインに時間がかかりすぎています。通信状況を確認して、もう一度お試しください。");
            }
            catch (Exception ex)
            {
                HandleUnexpectedError(ex);
            }
        }

        async void PollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!_manualMode && !_busy)
                {
                    _pollTimer.Stop();
                    return;
                }
                if (_capturing) return;
                string url = GetCurrentUrl();
                if (_manualMode)
                {
                    if (IsLoginUrl(url))
                    {
                        FinishBusyError("Certiport のセッションが切れました。もう一度ログインしてください。");
                        return;
                    }
                    await CaptureCertificateNameAsync();
                    if (_manualMode && ++_manualPollTicks == 15 && TryBeginDiagnosis())
                        await SaveDiagnosticAsync();
                    return;
                }
                if (_fillLoginOnNextLoad || IsBlankUrl(url) || IsLoginUrl(url)) return;
                await CaptureCertificateNameAsync();
            }
            catch (Exception ex)
            {
                HandleUnexpectedError(ex);
            }
        }

        static bool IsBlankUrl(string url)
        {
            return string.IsNullOrEmpty(url) || string.Equals(url, "about:blank", StringComparison.OrdinalIgnoreCase);
        }

        async void CertiportWebView_NavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            try
            {
                await HandleNavigationCompletedAsync(e);
            }
            catch (Exception ex)
            {
                HandleUnexpectedError(ex);
            }
        }

        async Task HandleNavigationCompletedAsync(CoreWebView2NavigationCompletedEventArgs e)
        {
            var blank = _blankNavigation;
            if (blank != null && IsBlankUrl(GetCurrentUrl()))
                blank.TrySetResult(true);

            if (!e.IsSuccess)
            {
                if (_busy && _fillLoginOnNextLoad && e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                    FinishBusyError("Certiport に接続できませんでした。通信状況を確認して、もう一度お試しください。");
                return;
            }

            string url = GetCurrentUrl();
            if (IsBlankUrl(url)) return;
            int attempt = _attemptId;

            if (_fillLoginOnNextLoad)
            {
                _fillLoginOnNextLoad = false;
                if (_busy && IsLoginUrl(url))
                {
                    if (!await FillLoginFormAsync(attempt)) return;
                    if (attempt == _attemptId && _busy) _pollTimer.Start();
                    await Task.Delay(PostFillTimeoutMs);
                    if (attempt != _attemptId || !_busy) return;
                    if (IsLoginUrl(GetCurrentUrl()))
                        FinishBusyError("ログインできませんでした。ID・パスワードを確認してください。");
                    return;
                }
            }

            if (_manualMode && IsLoginUrl(url))
            {
                FinishBusyError("Certiport のセッションが切れました。もう一度ログインしてください。");
                return;
            }

            if ((_busy || _manualMode) && !IsLoginUrl(url))
            {
                await Task.Delay(1500);
                if (attempt != _attemptId) return;
                await CaptureCertificateNameAsync();
            }
        }

        async Task<bool> FillLoginFormAsync(int attempt)
        {
            string emailJson = JsonConvert.SerializeObject(_pendingEmail);
            string password = new NetworkCredential("", PasswordBox.SecurePassword).Password;
            string script = FillLoginScriptTemplate + "(" + emailJson + "," + JsonConvert.SerializeObject(password) + ");";
            password = null;
            try
            {
                for (int i = 0; i < 3; i++)
                {
                    string json = await CertiportWebView.ExecuteScriptAsync(script);
                    if (attempt != _attemptId) return false;
                    string result = JsonConvert.DeserializeObject<string>(json) ?? "";
                    if (result == "wronghost")
                    {
                        FinishBusyError("Certiport のログイン画面ではないため、入力を中止しました。");
                        return false;
                    }
                    if (result != "missing") return true;
                    await Task.Delay(1000);
                    if (attempt != _attemptId) return false;
                }
                FinishBusyError("Certiport のログイン画面を認識できませんでした。もう一度お試しください。");
                return false;
            }
            catch (Exception ex)
            {
                if (attempt == _attemptId)
                    FinishBusyError("ログイン画面の入力に失敗しました。\n" + ex.Message);
                return false;
            }
        }

        async Task CaptureCertificateNameAsync()
        {
            if (_capturing) return;
            _capturing = true;
            try
            {
                string name = "";
                int attempts = _manualMode ? 1 : 4;
                for (int i = 0; i < attempts && string.IsNullOrEmpty(name); i++)
                {
                    name = await ReadCertificateNameAsync();
                    if (string.IsNullOrEmpty(name) && i < attempts - 1)
                        await Task.Delay(1200);
                }

                if (!_busy && !_manualMode) return;

                var profile = ExamineeStore.Load();
                _mosName = profile?.PersonName ?? "";
                string normalized = CertiportPortal.NormalizePersonName(name);
                if (!string.IsNullOrEmpty(normalized))
                {
                    _manualMode = false;
                    StopTimers();
                    PasswordBox.Clear();
                    ClearDiagnosticPath();
                    DeleteDiagnostics();
                    _capturedCertiportName = normalized;
                    RaiseNameCaptured(normalized);
                    SetWebViewMode(WebViewMode.Hidden);
                    ShowCompare(normalized, false);
                    _ = SignOutQuietAsync();
                    return;
                }

                if (!_manualMode)
                {
                    if (TryBeginDiagnosis())
                    {
                        int attempt = _attemptId;
                        await SaveDiagnosticAsync();
                        if (attempt != _attemptId || (!_busy && !_manualMode)) return;
                    }
                    EnterManualMode();
                }
            }
            finally
            {
                _capturing = false;
            }
        }

        bool TryBeginDiagnosis()
        {
            if (_diagnosedAttemptId != _attemptId)
            {
                _diagnosedAttemptId = _attemptId;
                _diagnosisRuns = 0;
            }
            if (_diagnosisRuns >= 2) return false;
            _diagnosisRuns++;
            return true;
        }

        async Task SaveDiagnosticAsync()
        {
            int attempt = _attemptId;
            try
            {
                string json = await CertiportWebView.ExecuteScriptAsync(DiagnoseCertificatePageScript);
                string raw = JsonConvert.DeserializeObject<string>(json);
                if (string.IsNullOrEmpty(raw)) return;
                if (attempt != _attemptId || (!_busy && !_manualMode)) return;
                string pretty = JToken.Parse(raw).ToString(Formatting.Indented);
                string dir = DiagnosticsDirectory;
                Directory.CreateDirectory(dir);
                string path = Path.Combine(dir, "diag-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + ".json");
                File.WriteAllText(path, pretty);
                PruneDiagnostics(dir);
                _diagnosticPath = path;
                if (_manualMode) ShowDiagnosticPath();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[CertiportIdConfirmation] Diagnostic: " + ex.Message);
            }
        }

        static string DiagnosticsDirectory => Path.Combine(ExamineeStore.DataDirectory, "certiport-diagnostics");

        static void DeleteDiagnostics()
        {
            try
            {
                string dir = DiagnosticsDirectory;
                if (!Directory.Exists(dir)) return;
                foreach (string file in Directory.GetFiles(dir, "diag-*.json"))
                {
                    try { File.Delete(file); }
                    catch { }
                }
            }
            catch
            {
            }
        }

        static string ToDisplayPath(string path)
        {
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrEmpty(local) && path.StartsWith(local, StringComparison.OrdinalIgnoreCase))
                return "%LOCALAPPDATA%" + path.Substring(local.Length);
            return path;
        }

        static void PruneDiagnostics(string dir)
        {
            try
            {
                string[] files = Directory.GetFiles(dir, "diag-*.json");
                Array.Sort(files, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < files.Length - 3; i++)
                {
                    try { File.Delete(files[i]); }
                    catch { }
                }
            }
            catch
            {
            }
        }

        void ShowDiagnosticPath()
        {
            if (string.IsNullOrEmpty(_diagnosticPath))
            {
                DiagnosticPathText.Visibility = Visibility.Collapsed;
                return;
            }
            DiagnosticPathText.Text = "診断ファイル: " + ToDisplayPath(_diagnosticPath);
            DiagnosticPathText.Visibility = Visibility.Visible;
        }

        void ClearDiagnosticPath()
        {
            _diagnosticPath = "";
            DiagnosticPathText.Text = "";
            DiagnosticPathText.Visibility = Visibility.Collapsed;
        }

        void EnterManualMode()
        {
            _manualMode = true;
            _manualPollTicks = 0;
            _watchdogTimer.Stop();
            _pollTimer.Start();
            ShowDiagnosticPath();
            _capturedCertiportName = "";
            ShowCompare("", true);
            SetWebViewMode(WebViewMode.Manual);
            StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0xB4, 0x53, 0x09));
            StatusText.Text = "Certiport の画面で必要な入力を完了してください。完了すると自動で名前を読み取ります。";
        }

        async Task<string> ReadCertificateNameAsync()
        {
            try
            {
                string json = await CertiportWebView.ExecuteScriptAsync(ExtractCertificateNameScript);
                string value = JsonConvert.DeserializeObject<string>(json) ?? "";
                return CertiportPortal.NormalizePersonName(value);
            }
            catch
            {
                return "";
            }
        }

        void ShowCompare(string certiportName, bool needManual)
        {
            _busy = false;
            UpdatePrerequisite(ExamineeStore.Load());
            ComparePanel.Visibility = Visibility.Visible;
            MosNameText.Text = "MOSアプリのお名前: " + _mosName;
            CertiportNameText.Text = "デジタル認定証の氏名: "
                + (string.IsNullOrEmpty(certiportName) ? "（取得できませんでした）" : certiportName);
            ManualNamePanel.Visibility = needManual ? Visibility.Visible : Visibility.Collapsed;
            ManualNameBox.Text = certiportName ?? "";

            bool match = !needManual && CertiportPortal.NamesMatch(_mosName, certiportName);
            ChoicePanel.Visibility = match || needManual ? Visibility.Collapsed : Visibility.Visible;
            ChooseMosRadio.IsChecked = true;
            ChooseCertiportRadio.IsChecked = false;
            MatchResultText.Foreground = match
                ? new SolidColorBrush(Color.FromRgb(0x16, 0x65, 0x34))
                : new SolidColorBrush(Color.FromRgb(0xB4, 0x53, 0x09));
            MatchResultText.Text = needManual
                ? "認定証の氏名を入力してから一時保存してください。"
                : (match
                    ? "名前は一致しています。この内容で一時保存できます。"
                    : "名前が一致しません。正しい方を選んでください。");
            StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0x16, 0x65, 0x34));
            StatusText.Text = "ログインできました。名前を確認してください。";
        }

        async void ConfirmButton_Click(object sender, RoutedEventArgs e)
        {
            if (_saving) return;
            _saving = true;
            ConfirmButton.IsEnabled = false;
            UpdatePrerequisite(ExamineeStore.Load());
            try
            {
                await ConfirmAsync();
            }
            catch (Exception ex)
            {
                SetError("保存に失敗しました。\n" + ex.Message);
            }
            finally
            {
                _saving = false;
                ConfirmButton.IsEnabled = true;
                UpdatePrerequisite(ExamineeStore.Load());
            }
        }

        async Task ConfirmAsync()
        {
            if (!ExamineeStore.IsRegistered)
            {
                SetError("先に「大学名」タブで大学名とお名前を登録してください。");
                return;
            }

            string certiportName = _capturedCertiportName;
            if (ManualNamePanel.Visibility == Visibility.Visible)
            {
                certiportName = CertiportPortal.NormalizePersonName(ManualNameBox.Text);
                _capturedCertiportName = certiportName;
            }
            if (string.IsNullOrEmpty(certiportName))
            {
                SetError("デジタル認定証の氏名を確認できません。画面の漢字氏名を入力してください。");
                return;
            }

            bool namesMatch = CertiportPortal.NamesMatch(_mosName, certiportName);
            string correctName = _mosName;
            if (!namesMatch)
            {
                if (ChoicePanel.Visibility != Visibility.Visible)
                {
                    CertiportNameText.Text = "デジタル認定証の氏名: " + certiportName;
                    ChoicePanel.Visibility = Visibility.Visible;
                    ChooseMosRadio.IsChecked = true;
                    MatchResultText.Foreground = new SolidColorBrush(Color.FromRgb(0xB4, 0x53, 0x09));
                    MatchResultText.Text = "名前が一致しません。正しい方を選んでから、もう一度一時保存してください。";
                    return;
                }
                if (ChooseCertiportRadio.IsChecked == true)
                    correctName = certiportName;
                else if (ChooseMosRadio.IsChecked == true)
                    correctName = _mosName;
                else
                {
                    SetError("正しい名前を選んでください。");
                    return;
                }
            }

            var existing = ExamineeStore.Load() ?? new ExamineeProfile();
            existing.CertiportLoginEmail = (EmailBox.Text ?? "").Trim();
            existing.CertiportDisplayName = certiportName;
            existing.CertiportCorrectName = correctName;
            existing.CertiportNameMatchesMos = namesMatch;
            existing.CertiportVerifiedAt = CertiportPortal.FormatVerifiedAt(DateTime.Now);
            ExamineeStore.Save(existing);
            ClearDiagnosticPath();

            bool wasManual = _manualMode;
            _manualMode = false;
            StopTimers();
            UpdatePrerequisite(existing);
            SetBusy("Rabbit の一時保存へ送っています…");
            var send = await CertiportLinkClient.SubmitAsync(existing);
            if (!send.Success)
            {
                SetError("名前はPCに保存しましたが、Rabbit への送信に失敗しました。\n" + (send.Error ?? ""));
                PasswordBox.Clear();
                RaiseVerified();
                await (wasManual ? SignOutQuietAsync() : _signOutTask);
                return;
            }

            StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0x16, 0x65, 0x34));
            StatusText.Text = "一時保存しました。Certiport からサインアウトします。";
            RaiseVerified();
            PasswordBox.Clear();
            await (wasManual ? SignOutQuietAsync() : _signOutTask);
            if (!ExamineeStore.IsRegistered) return;
            StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0x16, 0x65, 0x34));
            StatusText.Text = "確認済みです。デジタル認定証: " + certiportName + " / 正しい名前: " + correctName;
        }

        Task SignOutQuietAsync()
        {
            _signOutTask = SignOutCoreAsync();
            return _signOutTask;
        }

        async Task SignOutCoreAsync()
        {
            try
            {
                var core = CertiportWebView.CoreWebView2;
                if (core != null)
                {
                    SetWebViewMode(WebViewMode.Background);
                    try { await CertiportWebView.ExecuteScriptAsync(ClickLogoutScript); }
                    catch { }
                    await Task.Delay(800);
                    await NavigateBlankAsync(core);
                    await ClearBrowsingDataAsync();
                }
            }
            catch
            {
            }
            finally
            {
                SetWebViewMode(WebViewMode.Hidden);
            }
        }

        async Task NavigateBlankAsync(CoreWebView2 core)
        {
            var completed = new TaskCompletionSource<bool>();
            _blankNavigation = completed;
            try
            {
                core.Navigate("about:blank");
                await Task.WhenAny(completed.Task, Task.Delay(3000));
            }
            finally
            {
                _blankNavigation = null;
            }
        }

        static bool IsLoginUrl(string url)
        {
            Uri parsed;
            if (!Uri.TryCreate(url, UriKind.Absolute, out parsed)) return false;
            return string.Equals(parsed.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)
                && string.Equals(parsed.Host, "app.certiport.com", StringComparison.OrdinalIgnoreCase)
                && parsed.AbsolutePath.StartsWith("/portal/login", StringComparison.OrdinalIgnoreCase);
        }

        void SetError(string message)
        {
            StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0xB9, 0x1C, 0x1C));
            StatusText.Text = message ?? "";
        }

        void SetBusy(string message)
        {
            StatusText.Foreground = new SolidColorBrush(Color.FromRgb(0x1F, 0x29, 0x37));
            StatusText.Text = message ?? "";
        }

        void FinishBusyError(string message)
        {
            _attemptId++;
            StopTimers();
            _busy = false;
            _manualMode = false;
            _fillLoginOnNextLoad = false;
            PasswordBox.Clear();
            ClearDiagnosticPath();
            ComparePanel.Visibility = Visibility.Collapsed;
            SetWebViewMode(WebViewMode.Hidden);
            UpdatePrerequisite(ExamineeStore.Load());
            SetError(message);
            _ = SignOutQuietAsync();
        }
    }
}
