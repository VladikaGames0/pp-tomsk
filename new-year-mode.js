/* PP-TOMSK seasonal theme: one site-wide switch.
   To remove every New Year accent immediately, set ENABLE_NEW_YEAR_THEME to false.
   The theme also expires automatically at 00:00 Tomsk time on 1 January 2027. */
(function () {
  'use strict';

  const ENABLE_NEW_YEAR_THEME = true;
  const EXPIRES_AT = Date.parse('2027-01-01T00:00:00+07:00');
  const isActive = ENABLE_NEW_YEAR_THEME && Date.now() < EXPIRES_AT;

  document.documentElement.classList.add(isActive ? 'pp-ny-active' : 'pp-ny-off');
})();
