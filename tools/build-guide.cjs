const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname, '..');
const source = fs.readFileSync(path.join(root, 'Code.gs'), 'utf8').replace(/\r\n/g, '\n');
const escape = s => s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
const version = source.match(/version: '([\d.]+)'/)[1];
const html = `<!doctype html>
<html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>LeaveSync · First setup</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f6f4;color:#193b43;font:16px/1.55 system-ui,sans-serif}main{width:min(92%,770px);margin:3rem auto}header{background:#133d46;color:white;padding:2em;border-radius:18px 18px 0 0}small{color:#96e5cb;letter-spacing:.14em;font-weight:700}h1{font-size:clamp(29px,5vw,42px);line-height:1.1;margin:.45em 0}header p{color:#dcf2ec;margin:0}section{background:white;padding:1.4em 2em;border-bottom:1px solid #d7e2df}h2{font-size:19px;line-height:1.35;margin:0}p{margin:.55em 0}a{color:#00685a}button,.cta{display:inline-block;background:#076657;color:white;font:inherit;font-weight:650;border:none;border-radius:8px;padding:.6em 1em;cursor:pointer;text-decoration:none;margin:.4em 0}button:hover,.cta:hover{background:#12424b}details{margin:.6em 0}summary{cursor:pointer;color:#00685a}textarea{width:100%;height:15em;margin-top:1em;font:13px/1.4 monospace}aside{background:#d8f0e6;padding:1em 2em;border-radius:0 0 18px 18px}footer{font-size:14px;margin-top:1.4em}#msg{font-size:14px;margin-left:.5em} @media(max-width:520px){main{margin:1rem auto}section,header,aside{padding:1.2em}}
</style>
<main>
<header><small>LEAVESYNC &nbsp; / &nbsp; V${version}</small>
<h1>Set up your employee tracker</h1>
<p>Record leave and remote work in Google Sheets. Sync availability to a dedicated Google Calendar.</p></header>
<section><h2>1 &nbsp; Start with a blank spreadsheet</h2>
<p>Use a desktop browser and the Google account that will manage the tracker. Keep the sheet private. Check the time zone under <b>File → Settings</b>.</p>
<a class="cta" href="https://sheets.new" target="_blank" rel="noopener noreferrer">Open a new Google Sheet ↗</a></section>
<section><h2>2 &nbsp; Add the script</h2>
<p>In your new sheet, open <b>Extensions → Apps Script</b>. Replace all starter text in <b>Code.gs</b> with the code below and save.</p>
<button id="copy">Copy script</button><span id="msg" role="status"></span>
<details id="box"><summary>View or manually copy the script</summary>
<textarea id="source" aria-label="LeaveSync Apps Script" readonly spellcheck="false">${escape(source)}</textarea></details></section>
<section><h2>3 &nbsp; Connect Sheets and Calendar</h2>
<p>Reload the spreadsheet. Open <b>LeaveSync → 1. Set up / repair installation</b>. Review the requested access to Sheets, Calendar and triggers. Authorize only if you trust the script. If prompted, run setup again.</p>
<p>Setup creates a calendar and schedules a sync every five minutes. Check sharing on both resources before using real data.</p></section>
<section><h2>4 &nbsp; Run a fictional example</h2>
<p>Choose <b>LeaveSync → Try a sample employee</b>, then <b>Sync now</b>. Look for Riley Example in MASTERLIST and on the new calendar in March of the report year.</p>
<p>To clear the demo, set <b>AF2:AF4</b> on Riley’s tab to <b>Cancelled</b>, sync, then check the statuses before deleting that tab.</p></section>
<aside><b>Expected March totals</b><br>3 vacation days &nbsp; · &nbsp; 0.5 sick day &nbsp; · &nbsp; 1 remote day</aside>
<footer>For daily use, privacy and removal, see <a href="README.md">README.md</a> in the extracted folder. This guide runs offline. Google services require internet access.</footer>
</main>
<script>
const field=document.getElementById('source'),msg=document.getElementById('msg');
document.getElementById('copy').onclick=async()=>{
 try{await navigator.clipboard.writeText(field.value);msg.textContent='Copied. Paste into Code.gs.'}
 catch{document.getElementById('box').open=true;field.focus();field.select();msg.textContent='Selected. Press Ctrl+C or ⌘C.'}
};
</script></html>
`;
fs.writeFileSync(path.join(root,'START-HERE.html'),html);
