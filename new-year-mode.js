/* PP-TOMSK seasonal theme: one site-wide switch.
   To remove every New Year accent immediately, set ENABLE_NEW_YEAR_THEME to false.
   The theme also expires automatically at 00:00 Tomsk time on 1 January 2027. */
(function () {
  'use strict';

  const ENABLE_NEW_YEAR_THEME = true;
  const EXPIRES_AT = Date.parse('2027-01-01T00:00:00+07:00');
  const isActive = ENABLE_NEW_YEAR_THEME && Date.now() < EXPIRES_AT;
  const root = document.documentElement;

  root.classList.add(isActive ? 'pp-ny-active' : 'pp-ny-off');
  if (!isActive) return;

  function addScrollAccents() {
    const main = document.querySelector('main');
    if (!main) return;

    const sections = Array.from(main.children).filter((element) =>
      element.tagName === 'SECTION' && !element.classList.contains('hero')
    );
    if (!sections.length) return;

    const indexes = Array.from(new Set([
      Math.floor((sections.length - 1) * 0.16),
      Math.floor((sections.length - 1) * 0.52),
      Math.floor((sections.length - 1) * 0.84)
    ]));

    indexes.forEach((index, order) => {
      const section = sections[index];
      if (!section || section.querySelector('.pp-nyflake')) return;
      section.classList.add('pp-nyflake-host');

      const flake = document.createElement('span');
      flake.className = `pp-nyflake pp-nyflake--${(order % 3) + 1}`;
      flake.setAttribute('aria-hidden', 'true');
      section.appendChild(flake);
    });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', addScrollAccents, { once: true });
  } else {
    addScrollAccents();
  }
})();
