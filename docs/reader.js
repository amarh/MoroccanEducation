const languageLinks = document.querySelectorAll('[data-language]');
const contentsLinks = document.querySelectorAll('.desktop-contents a, .mobile-contents a');

function syncNavigation() {
  const hash = location.hash;
  for (const link of languageLinks) link.hash = hash;
  for (const link of contentsLinks) {
    if (link.hash === hash) link.setAttribute('aria-current', 'location');
    else link.removeAttribute('aria-current');
  }
}

for (const link of document.querySelectorAll('.mobile-contents nav a')) {
  link.addEventListener('click', () => link.closest('details').open = false);
}
window.addEventListener('hashchange', syncNavigation);
syncNavigation();
