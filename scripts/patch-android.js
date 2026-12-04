// Run once after `npx cap add android`: adds microphone permission and the <queries> entries
// Android 11+ needs to find the speech-recognition and text-to-speech services.
const fs = require('fs');
const path = require('path');

const manifest = path.join(__dirname, '..', 'android', 'app', 'src', 'main', 'AndroidManifest.xml');
if (!fs.existsSync(manifest)) {
  console.error('patch-android: AndroidManifest.xml tidak ditemukan. Jalankan `npx cap add android` dulu.');
  process.exit(1);
}
let xml = fs.readFileSync(manifest, 'utf8');

const perms = [
  'android.permission.INTERNET',
  'android.permission.RECORD_AUDIO',
  'android.permission.WAKE_LOCK'
];
for (const p of perms) {
  if (!xml.includes(p)) {
    xml = xml.replace('</manifest>', '    <uses-permission android:name="' + p + '" />\n</manifest>');
  }
}

if (!xml.includes('android.speech.RecognitionService')) {
  const queries = [
    '    <queries>',
    '        <intent>',
    '            <action android:name="android.speech.RecognitionService" />',
    '        </intent>',
    '        <intent>',
    '            <action android:name="android.intent.action.TTS_SERVICE" />',
    '        </intent>',
    '    </queries>',
    ''
  ].join('\n');
  xml = xml.replace(/(\s*)<application/, '\n' + queries + '$1<application');
}

// Keep the screen on while presenting is handled in JS (Wake Lock); allow rotation freely.
fs.writeFileSync(manifest, xml);
console.log('patch-android: AndroidManifest.xml diperbarui');
