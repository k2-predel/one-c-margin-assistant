'use strict';
(() => {
  const all = sel => Array.from(document.querySelectorAll(sel));
  const get = sel => document.querySelector(sel);
  const cards = all('.card');
  const search = get('.search input');
  const tabs = all('[data-filter]');
  const dialog = get('dialog');
  const content = get('.content');
  const feedback = get('.feedback');
  let filter = 'all', notice;
  const norm = s => s.toLowerCase().replace(/ё/g,'е').replace(/1c/g,'1с').replace(/[^а-яa-z0-9]+/g,' ').trim();
  const index = cards.map(el => norm([el.dataset.tags,el.id,el.textContent].join(' ')));
  function apply() {
    const terms = norm(search.value).split(' ');
    let count = 0;
    cards.forEach((el,i) => {
      el.hidden = (filter !== 'all' && el.dataset.group !== filter) || !terms.every(word => index[i].includes(word));
      if (!el.hidden) count++;
    });
    tabs.forEach(button => button.setAttribute('aria-pressed',String(filter===button.dataset.filter)));
    get('.empty').hidden = count!==0;
    get('#count').textContent = 'Найдено ' + count + ' из ' + cards.length;
  }
  tabs.forEach(button => button.onclick = () => { filter=button.dataset.filter; apply(); });
  search.oninput=apply;
  get('#reset').onclick = () => { filter='all'; search.value=''; apply(); search.focus(); };
  get('.filters').hidden = get('.search').hidden = false;
  apply();
  function selected() {
    return cards.find(card => '#'+card.id===location.hash);
  }
  if (typeof dialog.showModal !== 'function') {
    if (selected()) selected().querySelector('details').open=true;
    return;
  }
  function sync() {
    const card=selected();
    if(!card) {
      if(dialog.open) dialog.close();
      return;
    }
    dialog.dataset.group=card.dataset.group;
    get('.dialog-bar span').textContent=card.querySelector('.kind').textContent;
    const title = document.createElement('h2');
    title.id='selected';
    title.textContent=card.querySelector('.name').textContent;
    content.replaceChildren(title, card.querySelector('.question').cloneNode(true), card.querySelector('.body').cloneNode(true));
    content.querySelectorAll('[data-copy]').forEach(b => b.hidden=false);
    feedback.textContent='';
    if(!dialog.open) dialog.showModal();
    dialog.scrollTop=0;
  }
  for(const card of cards) {
    const summary=card.querySelector('summary');
    summary.setAttribute('aria-haspopup','dialog');
    summary.onclick=event=>{
      event.preventDefault();
      history.pushState({skill:card.id},'', '#'+card.id);
      sync();
    };
  }
  function dismiss() {
    if(history.state?.skill && selected()?.id===history.state.skill) {
      history.back();
    } else {
      history.replaceState(null,'',location.pathname+location.search);
      sync();
    }
  }
  get('.dialog-bar button').onclick=dismiss;
  dialog.oncancel=event=>{event.preventDefault();dismiss();};
  dialog.onclick=event=>{
    if(event.target!==dialog)return;
    const r=dialog.getBoundingClientRect();
    if(event.clientX<r.left||event.clientX>r.right||event.clientY<r.top||event.clientY>r.bottom)dismiss();
  };
  content.addEventListener('click',async event=>{
    const button=event.target.closest('button[data-copy]');
    if(!button)return;
    const type=button.dataset.copy;
    const str=type==='link'?location.href:button.previousElementSibling.textContent;
    clearTimeout(notice);
    try {
      await navigator.clipboard.writeText(str);
      feedback.textContent={link:'Ссылка скопирована',install:'Команда скопирована',prompt:'Запрос скопирован'}[type];
    } catch {
      let src=button.previousElementSibling;
      if(type==='link') {
        src=content.querySelector('code.address')||document.createElement('code');
        src.className='address'; src.textContent=str; button.after(src);
      }
      const range=document.createRange();
      range.selectNodeContents(src);
      const selection=getSelection();
      selection.removeAllRanges(); selection.addRange(range);
      feedback.textContent='Скопируйте выделенный текст вручную';
    }
    notice=setTimeout(()=>{feedback.textContent='';},2400);
  });
  window.addEventListener('hashchange',sync);
  window.addEventListener('pageshow',apply);
  sync();
})();
