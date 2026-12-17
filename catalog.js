'use strict';
(() => {
  const all = sel => Array.from(document.querySelectorAll(sel));
  const get = sel => document.querySelector(sel);
  const cards = all('.card');
  const search = get('.search input');
  const role = get('#role');
  const reset = get('#reset');
  const roleNames = new Map(Array.from(role.options,option=>[option.value,option.textContent]));
  const canShareRole = ['http:','https:'].includes(location.protocol);
  const tabs = all('[data-filter]');
  const dialog = get('dialog');
  const content = get('.content');
  const feedback = get('.feedback');
  let filter = 'all', notice;
  const norm = s => s.toLowerCase().replace(/ё/g,'е').replace(/1c/g,'1с').replace(/[^а-яa-z0-9]+/g,' ').trim();
  const roles = cards.map(el=>el.dataset.roles.split(' '));
  const index = cards.map((el,i) => norm([el.dataset.tags,el.id,el.textContent,...roles[i].map(id=>roleNames.get(id))].join(' ')));
  function apply() {
    const terms = norm(search.value).split(' ');
    const counts = {all:0};
    let count = 0;
    cards.forEach((el,i) => {
      const group = el.dataset.group;
      const match = (role.value==='all' || roles[i].includes(role.value)) && terms.every(word=>index[i].includes(word));
      if(match) {
        counts.all++;
        counts[group] = (counts[group] || 0) + 1;
      }
      el.hidden = !match || (filter!=='all' && group!==filter);
      if (!el.hidden) count++;
    });
    tabs.forEach(button => {
      const group = button.dataset.filter;
      button.setAttribute('aria-pressed',String(filter===group));
      button.querySelector('span').textContent = counts[group] || 0;
      button.disabled = group!=='all' && filter!==group && !counts[group];
    });
    get('.empty').hidden = count!==0;
    get('#count').textContent = 'Найдено ' + count + ' из ' + cards.length;
    reset.hidden = filter==='all' && role.value==='all' && !search.value;
  }
  function refreshRole() {
    if(filter!=='all' && role.value!=='all' && !cards.some((el,i)=>el.dataset.group===filter && roles[i].includes(role.value))) filter='all';
    apply();
  }
  function restoreRole() {
    const preset = new URL(location.href).searchParams.get('role');
    if(canShareRole || roleNames.has(preset)) role.value = roleNames.has(preset) ? preset : 'all';
    refreshRole();
  }
  function changeRole() {
    const url = new URL(location.href);
    if(role.value==='all') url.searchParams.delete('role');
    else url.searchParams.set('role',role.value);
    if(canShareRole && url.href!==location.href) history.replaceState(history.state,'',url);
    refreshRole();
  }
  tabs.forEach(button => button.onclick = () => { filter=button.dataset.filter; apply(); });
  search.oninput=apply;
  role.onchange=changeRole;
  reset.onclick = () => { filter='all'; role.value='all'; search.value=''; changeRole(); search.focus(); };
  get('.filters').hidden = get('.role').hidden = get('.search').hidden = false;
  window.addEventListener('pageshow',restoreRole);
  window.addEventListener('popstate',restoreRole);
  restoreRole();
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
    const str=type==='link'?get('link[rel="canonical"]').href+location.hash:button.previousElementSibling.textContent;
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
  sync();
})();
