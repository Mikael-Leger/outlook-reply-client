import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { deflateSync } from "node:zlib";

const __dirname = dirname(fileURLToPath(import.meta.url));
const assetsDir = join(__dirname, "..", "assets");
mkdirSync(assetsDir, { recursive: true });

const CRC_TABLE = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) {
    c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  }
  CRC_TABLE[n] = c >>> 0;
}

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeChunk(type, data) {
  const typeBuf = Buffer.from(type, "ascii");
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

function encodePng(width, height, rgba) {
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const stride = width * 4;
  const raw = Buffer.alloc((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (stride + 1)] = 0;
    rgba.copy(raw, y * (stride + 1) + 1, y * stride, (y + 1) * stride);
  }

  const compressed = deflateSync(raw, { level: 9 });
  return Buffer.concat([
    signature,
    makeChunk("IHDR", ihdr),
    makeChunk("IDAT", compressed),
    makeChunk("IEND", Buffer.alloc(0)),
  ]);
}

function pointInSegment(px, py, x1, y1, x2, y2, radius) {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const lenSq = dx * dx + dy * dy;
  const t = lenSq === 0 ? 0 : Math.max(0, Math.min(1, ((px - x1) * dx + (py - y1) * dy) / lenSq));
  const cx = x1 + t * dx;
  const cy = y1 + t * dy;
  const distSq = (px - cx) ** 2 + (py - cy) ** 2;
  return distSq <= radius * radius;
}

function sampleIcon(u, v) {
  // Rounded square background (#0F6CBD -> #115EA3 vertical gradient)
  const margin = 0.06;
  const radius = 0.22;
  const min = margin;
  const max = 1 - margin;

  let insideBg = false;
  if (u >= min && u <= max && v >= min && v <= max) {
    const cx = Math.max(min + radius, Math.min(max - radius, u));
    const cy = Math.max(min + radius, Math.min(max - radius, v));
    insideBg = (u - cx) ** 2 + (v - cy) ** 2 <= radius * radius;
  }
  if (!insideBg) return [0, 0, 0, 0];

  // Subtle vertical Outlook blue gradient
  const rBg = Math.round(15 + (1 - v) * 18);
  const gBg = Math.round(94 + (1 - v) * 28);
  const bBg = Math.round(168 + (1 - v) * 32);

  // Double reply-all chevron + curved tail in crisp white
  const stroke = 0.052;
  let isFg = false;

  // Front chevron pointing left at x=0.22..0.37, y=0.44
  if (
    pointInSegment(u, v, 0.37, 0.29, 0.22, 0.44, stroke) ||
    pointInSegment(u, v, 0.22, 0.44, 0.37, 0.59, stroke)
  ) {
    isFg = true;
  }

  // Second chevron pointing left at x=0.38..0.53, y=0.44
  if (
    pointInSegment(u, v, 0.53, 0.29, 0.38, 0.44, stroke) ||
    pointInSegment(u, v, 0.38, 0.44, 0.53, 0.59, stroke)
  ) {
    isFg = true;
  }

  // Horizontal shaft from second chevron to curved tail
  if (pointInSegment(u, v, 0.41, 0.44, 0.62, 0.44, stroke)) {
    isFg = true;
  }

  // Curved sweep downward on the right (quarter circle centered at 0.62, 0.64, radius 0.20)
  const cx = 0.62;
  const cy = 0.64;
  const arcR = 0.20;
  if (u >= cx && v >= 0.44 - stroke && v <= 0.72 + stroke) {
    const d = Math.hypot(u - cx, v - cy);
    if (Math.abs(d - arcR) <= stroke && v <= cy + 0.08) {
      isFg = true;
    }
  }

  if (isFg) return [255, 255, 255, 255];
  return [rBg, gBg, bBg, 255];
}

function renderIcon(size) {
  const rgba = Buffer.alloc(size * size * 4);
  const ss = 4; // 4x4 supersampling for crisp edges
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      let r = 0, g = 0, b = 0, a = 0;
      for (let sy = 0; sy < ss; sy++) {
        for (let sx = 0; sx < ss; sx++) {
          const u = (x + (sx + 0.5) / ss) / size;
          const v = (y + (sy + 0.5) / ss) / size;
          const [sr, sg, sb, sa] = sampleIcon(u, v);
          r += sr * (sa / 255);
          g += sg * (sa / 255);
          b += sb * (sa / 255);
          a += sa;
        }
      }
      const totalA = a / (ss * ss);
      const idx = (y * size + x) * 4;
      if (totalA > 0) {
        const factor = (ss * ss) / (totalA / 255);
        rgba[idx] = Math.min(255, Math.round((r / (ss * ss)) * (255 / totalA)));
        rgba[idx + 1] = Math.min(255, Math.round((g / (ss * ss)) * (255 / totalA)));
        rgba[idx + 2] = Math.min(255, Math.round((b / (ss * ss)) * (255 / totalA)));
        rgba[idx + 3] = Math.min(255, Math.round(totalA));
      }
    }
  }
  return encodePng(size, size, rgba);
}

for (const size of [16, 32, 64, 80, 128]) {
  const png = renderIcon(size);
  writeFileSync(join(assetsDir, `icon-${size}.png`), png);
  console.log(`Generated assets/icon-${size}.png (${png.length} bytes)`);
}
