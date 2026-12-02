(function(){
  // 제품 탭 (리셋 / 포인트)
  document.querySelectorAll('.sku-tabs').forEach(function(tabs){
    var group = tabs.getAttribute('data-group');
    var buttons = tabs.querySelectorAll('button');
    buttons.forEach(function(btn){
      btn.addEventListener('click', function(){
        buttons.forEach(function(b){ b.setAttribute('aria-selected', b === btn ? 'true' : 'false'); });
        document.querySelectorAll('.sku-panel[data-group="' + group + '"]').forEach(function(p){
          p.hidden = p.getAttribute('data-sku') !== btn.getAttribute('data-sku');
        });
      });
    });
  });

  // 체크리스트 (주차별로 이 기기에만 저장)
  var key = 'rennocent-checklist-' + (document.body.getAttribute('data-week') || 'dec');
  var boxes = document.querySelectorAll('#checklist input[type="checkbox"]');
  var text = document.getElementById('progress-text');
  var bar = document.getElementById('progress-bar');
  function load(){
    try{
      var s = JSON.parse(localStorage.getItem(key) || '{}');
      boxes.forEach(function(b){ if(s[b.id]) b.checked = true; });
    }catch(e){}
  }
  function save(){
    try{
      var s = {};
      boxes.forEach(function(b){ s[b.id] = b.checked; });
      localStorage.setItem(key, JSON.stringify(s));
    }catch(e){}
  }
  function update(){
    var done = 0;
    boxes.forEach(function(b){ if(b.checked) done++; });
    if(text) text.textContent = done + ' / ' + boxes.length;
    if(bar) bar.style.width = (boxes.length ? done / boxes.length * 100 : 0) + '%';
  }
  boxes.forEach(function(b){ b.addEventListener('change', function(){ save(); update(); }); });
  load(); update();

  // 복사 버튼
  function fallbackCopy(t){
    var ta = document.createElement('textarea');
    ta.value = t; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    try{ document.execCommand('copy'); }catch(e){}
    document.body.removeChild(ta);
  }
  document.querySelectorAll('.copy-btn').forEach(function(btn){
    btn.addEventListener('click', function(){
      var t = document.getElementById(btn.getAttribute('data-copy')).textContent;
      var done = function(){
        btn.textContent = '복사됨'; btn.classList.add('copied');
        setTimeout(function(){ btn.textContent = '복사'; btn.classList.remove('copied'); }, 1500);
      };
      if(navigator.clipboard && navigator.clipboard.writeText){
        navigator.clipboard.writeText(t).then(done, function(){ fallbackCopy(t); done(); });
      } else { fallbackCopy(t); done(); }
    });
  });

  // 상단 메뉴 현재 위치 표시
  var links = Array.prototype.slice.call(document.querySelectorAll('.nav a'));
  var secs = links.map(function(a){ return document.querySelector(a.getAttribute('href')); });
  function onScroll(){
    var pos = window.scrollY + 80, cur = null;
    secs.forEach(function(s, i){ if(s && s.offsetTop <= pos) cur = i; });
    links.forEach(function(a, i){
      var on = i === cur;
      if(on && !a.classList.contains('active')){
        var bar = a.parentNode;
        bar.scrollLeft = a.offsetLeft - bar.clientWidth / 2 + a.offsetWidth / 2;
      }
      a.classList.toggle('active', on);
    });
  }
  window.addEventListener('scroll', onScroll, {passive:true});
  onScroll();
})();
