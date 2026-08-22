'use strict';

// Assembles the installable Zoho CRM widget package in widget/ from the
// root dashboard files. Run `npm run build:widget` after editing
// dashboard.html or logic.js, then zip the widget/ folder (or `zet pack`).

const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const appDir = path.join(root, 'widget', 'app');

const fullCalendarSrc = path.join(root, 'node_modules', 'fullcalendar', 'index.global.min.js');
if (!fs.existsSync(fullCalendarSrc)) {
  console.error('fullcalendar not found — run `npm install` first.');
  process.exit(1);
}

fs.mkdirSync(appDir, { recursive: true });

// Vendor FullCalendar so the widget has no CDN dependency inside Zoho's iframe
fs.copyFileSync(fullCalendarSrc, path.join(appDir, 'fullcalendar.min.js'));

// logic.js is used as-is
fs.copyFileSync(path.join(root, 'logic.js'), path.join(appDir, 'logic.js'));

// dashboard.html: point the FullCalendar script tag at the vendored copy
const html = fs.readFileSync(path.join(root, 'dashboard.html'), 'utf8');
const patched = html.replace(
  /<script src=['"]https:\/\/cdn\.jsdelivr\.net\/npm\/fullcalendar[^'"]*['"]><\/script>/,
  '<script src="./fullcalendar.min.js"></script>'
);
if (patched === html) {
  console.error('Could not find the FullCalendar CDN script tag in dashboard.html.');
  process.exit(1);
}
fs.writeFileSync(path.join(appDir, 'dashboard.html'), patched);

// Manifest required by Zoho's widget hosting
const manifest = {
  locale: ['en'],
  service: 'CRM',
  storage: {}
};
fs.writeFileSync(
  path.join(root, 'widget', 'plugin-manifest.json'),
  JSON.stringify(manifest, null, 2) + '\n'
);

console.log('Widget package assembled in widget/');
console.log('Next: cd widget && zip -r ../command-center-widget.zip .  (or `zet pack`)');
