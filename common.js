const MENUS = [
  { id: 'home', name: '홈', url: 'index.html' },
  { id: 'overtime', name: '초과근무 정산', url: 'overtime-settlement.html' },
  { id: 'meal', name: '급량비 계산', url: 'meal.html' },
  { id: 'travel', name: '출장여비 정산', url: 'travel.html' }
];

document.addEventListener('DOMContentLoaded', () => {
  const nav = document.getElementById('nav');
  if (!nav) return;
  const cur = document.body.dataset.page || 'home';
  nav.innerHTML = `
    <header>
      <div class="wrap">
        <a href="index.html" class="logo">서무 업무 지원 포탈</a>
        <nav>${MENUS.map(m => `<a href="${m.url}" class="${m.id === cur ? 'active' : ''}">${m.name}</a>`).join('')}</nav>
      </div>
    </header>
  `;
});
