"use strict";

const fs = require("node:fs");
const path = require("node:path");
const zlib = require("node:zlib");

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) {
      crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const name = Buffer.from(type);
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length);
  const checksum = Buffer.alloc(4);
  checksum.writeUInt32BE(crc32(Buffer.concat([name, data])));
  return Buffer.concat([length, name, data, checksum]);
}

function roundedBoxDistance(x, y, halfWidth, halfHeight, radius) {
  const dx = Math.abs(x) - halfWidth + radius;
  const dy = Math.abs(y) - halfHeight + radius;
  return Math.hypot(Math.max(dx, 0), Math.max(dy, 0)) + Math.min(Math.max(dx, dy), 0) - radius;
}

const target = path.join(__dirname, "..", "assets");
fs.mkdirSync(target, { recursive: true });
for (const size of [16, 32, 64, 80, 128]) {
  const scanlines = Buffer.alloc(size * (size * 4 + 1));
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      let white = 0;
      let opacity = 0;
      for (let sy = 0; sy < 4; sy++) {
        for (let sx = 0; sx < 4; sx++) {
          const px = (x + (sx + .5) / 4) / size - .5;
          const py = (y + (sy + .5) / 4) / size - .5;
          if (roundedBoxDistance(px, py, .48, .48, .12) > 0) continue;
          opacity++;
          const u = (px - py) / Math.SQRT2;
          const v = (px + py) / Math.SQRT2;
          const ring1 = Math.abs(roundedBoxDistance(u + .13, v, .19, .105, .085)) < .025;
          const ring2 = Math.abs(roundedBoxDistance(u - .13, v, .19, .105, .085)) < .025;
          const bridge = Math.abs(u) < .11 && Math.abs(v) < .022;
          if (ring1 || ring2 || bridge) white++;
        }
      }
      const offset = y * (size * 4 + 1) + 1 + x * 4;
      const amount = opacity ? white / opacity : 0;
      scanlines[offset] = Math.round(15 + 240 * amount);
      scanlines[offset + 1] = Math.round(108 + 147 * amount);
      scanlines[offset + 2] = Math.round(189 + 66 * amount);
      scanlines[offset + 3] = Math.round(255 * opacity / 16);
    }
  }
  const header = Buffer.alloc(13);
  header.writeUInt32BE(size, 0);
  header.writeUInt32BE(size, 4);
  header[8] = 8;
  header[9] = 6;
  fs.writeFileSync(path.join(target, `icon-${size}.png`), Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", header),
    chunk("IDAT", zlib.deflateSync(scanlines)),
    chunk("IEND", Buffer.alloc(0))
  ]));
}
console.log("Built toolbar and add-in PNG icons.");
