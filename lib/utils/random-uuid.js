const crypto = require('crypto');

const HEX = [];
for (let i = 0; i < 256; i++) {
  HEX.push((i + 0x100).toString(16).substr(1));
}

// Returns a lowercase RFC 4122 version 4 UUID string.
// Prefers the built-in crypto.randomUUID (Node >= 14.17, secure browser contexts);
// otherwise builds one from crypto.randomBytes, which exists in every supported
// Node version and is shimmed by browserify for the browser bundle.
function randomUUID() {
  if (typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  const b = crypto.randomBytes(16);
  b[6] = (b[6] % 0x10) + 0x40;
  b[8] = (b[8] % 0x40) + 0x80;
  const h = i => HEX[b[i]];
  return (
    `${h(0)}${h(1)}${h(2)}${h(3)}-${h(4)}${h(5)}-${h(6)}${h(7)}-${h(8)}${h(9)}-` +
    `${h(10)}${h(11)}${h(12)}${h(13)}${h(14)}${h(15)}`
  );
}

module.exports = randomUUID;
