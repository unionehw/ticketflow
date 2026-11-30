/**
 * CueOn — QR 코드 생성기 (외부 서비스 없이 Apps Script 안에서 직접 생성)
 *
 * - QR 인코딩: 바이트 모드, 오류 정정 M(약 15% 복원), 버전 1~40 자동 선택
 *   (Project Nayuki의 공개 QR 생성 알고리즘을 참고해 필요한 부분만 옮김, MIT)
 * - PNG 만들기: 1비트 흑백 PNG를 직접 조립 (압축 없는 deflate 블록 + CRC32 + Adler-32)
 *   메일 앱 대부분이 SVG를 못 보여줘서 PNG로 만듦
 *
 * 사용: qrPngBlob_(text) → Blob(image/png)
 */

const QR_ECC_PER_BLOCK_M = [-1, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26, 30, 22, 22, 24, 24, 28, 28, 26, 26, 26, 26, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28];
const QR_NUM_BLOCKS_M = [-1, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5, 5, 8, 9, 9, 10, 10, 11, 13, 14, 16, 17, 17, 18, 20, 21, 23, 25, 26, 28, 29, 31, 33, 35, 37, 38, 40, 43, 45, 47, 49];
const QR_ECL_FORMAT_M = 0; // 형식 정보에서 M은 00

/** 텍스트 → QR 모듈 행렬 (true = 검정) */
function qrMatrix_(text) {
  const bytes = utf8Bytes_(String(text));
  // 1) 데이터가 들어가는 가장 작은 버전 찾기
  let ver = 1, dataCap = 0;
  for (; ver <= 40; ver++) {
    dataCap = qrNumDataCodewords_(ver) * 8;
    const used = 4 + (ver <= 9 ? 8 : 16) + bytes.length * 8;
    if (used <= dataCap) break;
  }
  if (ver > 40) throw new Error('QR에 담기엔 너무 긴 텍스트예요.');

  // 2) 비트열: 모드(0100) + 길이 + 데이터 + 종결 + 패딩
  const bits = [];
  const put = (val, len) => { for (let i = len - 1; i >= 0; i--) bits.push((val >>> i) & 1); };
  put(4, 4); put(bytes.length, ver <= 9 ? 8 : 16);
  bytes.forEach(b => put(b, 8));
  put(0, Math.min(4, dataCap - bits.length));
  put(0, (8 - bits.length % 8) % 8);
  for (let pad = 0xEC; bits.length < dataCap; pad ^= 0xEC ^ 0x11) put(pad, 8);
  const data = [];
  for (let i = 0; i < bits.length; i += 8) { let b = 0; for (let j = 0; j < 8; j++) b = (b << 1) | bits[i + j]; data.push(b); }

  // 3) 블록 나누기 + Reed-Solomon 오류 정정 + 섞기
  const codewords = qrAddEcc_(data, ver);

  // 4) 모듈 배치
  const size = ver * 4 + 17;
  const mod = Array.from({ length: size }, () => Array(size).fill(false));
  const fn = Array.from({ length: size }, () => Array(size).fill(false));
  const set = (x, y, dark) => { mod[y][x] = dark; fn[y][x] = true; };
  qrDrawFunctionPatterns_(ver, size, set);
  qrDrawCodewords_(codewords, size, mod, fn);

  // 5) 마스크 8개 중 벌점이 가장 낮은 것 선택
  let best = null, bestScore = Infinity;
  for (let m = 0; m < 8; m++) {
    const t = mod.map(r => r.slice());
    qrApplyMask_(t, fn, m, size);
    qrDrawFormatBits_(m, size, (x, y, d) => { t[y][x] = d; });
    const score = qrPenalty_(t, size);
    if (score < bestScore) { bestScore = score; best = t; }
  }
  return best;
}

function utf8Bytes_(s) {
  const out = [];
  for (let i = 0; i < s.length; i++) {
    let c = s.charCodeAt(i);
    if (c >= 0xD800 && c <= 0xDBFF && i + 1 < s.length) { c = 0x10000 + ((c - 0xD800) << 10) + (s.charCodeAt(++i) - 0xDC00); }
    if (c < 0x80) out.push(c);
    else if (c < 0x800) out.push(0xC0 | (c >> 6), 0x80 | (c & 63));
    else if (c < 0x10000) out.push(0xE0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
    else out.push(0xF0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
  }
  return out;
}

function qrNumRawModules_(ver) {
  let r = (16 * ver + 128) * ver + 64;
  if (ver >= 2) { const n = Math.floor(ver / 7) + 2; r -= (25 * n - 10) * n - 55; if (ver >= 7) r -= 36; }
  return r;
}
function qrNumDataCodewords_(ver) {
  return Math.floor(qrNumRawModules_(ver) / 8) - QR_ECC_PER_BLOCK_M[ver] * QR_NUM_BLOCKS_M[ver];
}

function qrGfMul_(x, y) {
  let z = 0;
  for (let i = 7; i >= 0; i--) { z = (z << 1) ^ ((z >>> 7) * 0x11D); z ^= ((y >>> i) & 1) * x; }
  return z & 0xFF;
}
function qrRsDivisor_(degree) {
  const r = Array(degree - 1).fill(0).concat([1]);
  let root = 1;
  for (let i = 0; i < degree; i++) {
    for (let j = 0; j < r.length; j++) { r[j] = qrGfMul_(r[j], root); if (j + 1 < r.length) r[j] ^= r[j + 1]; }
    root = qrGfMul_(root, 2);
  }
  return r;
}
function qrRsRemainder_(data, div) {
  const r = div.map(() => 0);
  data.forEach(b => {
    const f = b ^ r.shift(); r.push(0);
    div.forEach((c, i) => { r[i] ^= qrGfMul_(c, f); });
  });
  return r;
}
function qrAddEcc_(data, ver) {
  const numBlocks = QR_NUM_BLOCKS_M[ver], eccLen = QR_ECC_PER_BLOCK_M[ver];
  const raw = Math.floor(qrNumRawModules_(ver) / 8);
  const numShort = numBlocks - raw % numBlocks, shortLen = Math.floor(raw / numBlocks);
  const div = qrRsDivisor_(eccLen), blocks = [];
  for (let i = 0, k = 0; i < numBlocks; i++) {
    const dat = data.slice(k, k + shortLen - eccLen + (i < numShort ? 0 : 1));
    k += dat.length;
    const ecc = qrRsRemainder_(dat, div);
    if (i < numShort) dat.push(0);
    blocks.push(dat.concat(ecc));
  }
  const out = [];
  for (let i = 0; i < blocks[0].length; i++) {
    blocks.forEach((b, j) => { if (i !== shortLen - eccLen || j >= numShort) out.push(b[i]); });
  }
  return out;
}

function qrDrawFunctionPatterns_(ver, size, set) {
  for (let i = 0; i < size; i++) { set(6, i, i % 2 === 0); set(i, 6, i % 2 === 0); } // 타이밍
  const finder = (x, y) => {
    for (let dy = -4; dy <= 4; dy++) for (let dx = -4; dx <= 4; dx++) {
      const d = Math.max(Math.abs(dx), Math.abs(dy)), xx = x + dx, yy = y + dy;
      if (xx >= 0 && xx < size && yy >= 0 && yy < size) set(xx, yy, d !== 2 && d !== 4);
    }
  };
  finder(3, 3); finder(size - 4, 3); finder(3, size - 4);
  const pos = qrAlignPositions_(ver, size), n = pos.length;
  for (let i = 0; i < n; i++) for (let j = 0; j < n; j++) {
    if ((i === 0 && j === 0) || (i === 0 && j === n - 1) || (i === n - 1 && j === 0)) continue;
    for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) set(pos[i] + dx, pos[j] + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1);
  }
  qrDrawFormatBits_(0, size, set); // 자리만 예약 (나중에 실제 값으로 덮어씀)
  if (ver >= 7) {
    let rem = ver;
    for (let i = 0; i < 12; i++) rem = (rem << 1) ^ ((rem >>> 11) * 0x1F25);
    const bits = ver << 12 | rem;
    for (let i = 0; i < 18; i++) {
      const bit = ((bits >>> i) & 1) !== 0, a = size - 11 + i % 3, b = Math.floor(i / 3);
      set(a, b, bit); set(b, a, bit);
    }
  }
}
function qrAlignPositions_(ver, size) {
  if (ver === 1) return [];
  const n = Math.floor(ver / 7) + 2;
  const step = ver === 32 ? 26 : Math.ceil((ver * 4 + 4) / (n * 2 - 2)) * 2;
  const r = [6];
  for (let p = size - 7; r.length < n; p -= step) r.splice(1, 0, p);
  return r;
}
function qrDrawFormatBits_(mask, size, set) {
  const data = QR_ECL_FORMAT_M << 3 | mask;
  let rem = data;
  for (let i = 0; i < 10; i++) rem = (rem << 1) ^ ((rem >>> 9) * 0x537);
  const bits = (data << 10 | rem) ^ 0x5412, bit = i => ((bits >>> i) & 1) !== 0;
  for (let i = 0; i <= 5; i++) set(8, i, bit(i));
  set(8, 7, bit(6)); set(8, 8, bit(7)); set(7, 8, bit(8));
  for (let i = 9; i < 15; i++) set(14 - i, 8, bit(i));
  for (let i = 0; i < 8; i++) set(size - 1 - i, 8, bit(i));
  for (let i = 8; i < 15; i++) set(8, size - 15 + i, bit(i));
  set(8, size - 8, true);
}
function qrDrawCodewords_(data, size, mod, fn) {
  let i = 0;
  for (let right = size - 1; right >= 1; right -= 2) {
    if (right === 6) right = 5;
    for (let v = 0; v < size; v++) for (let j = 0; j < 2; j++) {
      const x = right - j, up = ((right + 1) & 2) === 0, y = up ? size - 1 - v : v;
      if (!fn[y][x] && i < data.length * 8) { mod[y][x] = ((data[i >>> 3] >>> (7 - (i & 7))) & 1) !== 0; i++; }
    }
  }
}
function qrApplyMask_(mod, fn, m, size) {
  for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) {
    let inv;
    switch (m) {
      case 0: inv = (x + y) % 2 === 0; break;
      case 1: inv = y % 2 === 0; break;
      case 2: inv = x % 3 === 0; break;
      case 3: inv = (x + y) % 3 === 0; break;
      case 4: inv = (Math.floor(x / 3) + Math.floor(y / 2)) % 2 === 0; break;
      case 5: inv = x * y % 2 + x * y % 3 === 0; break;
      case 6: inv = (x * y % 2 + x * y % 3) % 2 === 0; break;
      default: inv = ((x + y) % 2 + x * y % 3) % 2 === 0;
    }
    if (!fn[y][x] && inv) mod[y][x] = !mod[y][x];
  }
}
/** 마스크 고르기용 벌점 (같은 색 연속, 2x2 덩어리, 검정 비율) */
function qrPenalty_(mod, size) {
  let p = 0, dark = 0;
  const runs = get => {
    for (let a = 0; a < size; a++) {
      let run = 1;
      for (let b = 1; b < size; b++) {
        if (get(a, b) === get(a, b - 1)) { run++; if (run === 5) p += 3; else if (run > 5) p++; } else run = 1;
      }
    }
  };
  runs((a, b) => mod[a][b]); runs((a, b) => mod[b][a]);
  for (let y = 0; y < size - 1; y++) for (let x = 0; x < size - 1; x++) {
    const c = mod[y][x];
    if (c === mod[y][x + 1] && c === mod[y + 1][x] && c === mod[y + 1][x + 1]) p += 3;
  }
  mod.forEach(r => r.forEach(v => { if (v) dark++; }));
  const total = size * size;
  p += Math.max(0, Math.ceil(Math.abs(dark * 20 - total * 10) / total) - 1) * 10;
  return p;
}

/** QR 행렬 → 1비트 흑백 PNG 바이트 (0~255 숫자 배열) */
function qrPngBytes_(matrix, scale, margin) {
  scale = scale || 8; margin = margin == null ? 4 : margin;
  const n = matrix.length, w = (n + margin * 2) * scale, rowLen = Math.ceil(w / 8);
  const raw = [];
  for (let py = 0; py < w; py++) {
    raw.push(0); // 필터 없음
    const my = Math.floor(py / scale) - margin;
    for (let bx = 0; bx < rowLen; bx++) {
      let byte = 0;
      for (let k = 0; k < 8; k++) {
        const px = bx * 8 + k, mx = Math.floor(px / scale) - margin;
        const black = px < w && my >= 0 && my < n && mx >= 0 && mx < n && matrix[my][mx];
        byte = (byte << 1) | (black ? 0 : 1); // 흑백 1비트: 0 = 검정, 1 = 흰색
      }
      raw.push(byte);
    }
  }
  // zlib (압축 없는 deflate 블록)
  const z = [0x78, 0x01];
  for (let i = 0; i < raw.length; i += 65535) {
    const len = Math.min(65535, raw.length - i), last = i + len >= raw.length;
    z.push(last ? 1 : 0, len & 255, len >>> 8, ~len & 255, (~len >>> 8) & 255);
    for (let j = 0; j < len; j++) z.push(raw[i + j]);
  }
  let a = 1, b = 0;
  raw.forEach(v => { a = (a + v) % 65521; b = (b + a) % 65521; });
  const adler = ((b << 16) | a) >>> 0;
  z.push(adler >>> 24, (adler >>> 16) & 255, (adler >>> 8) & 255, adler & 255);

  const out = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];
  const u32 = v => [(v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255];
  const chunk = (type, body) => {
    const t = type.split('').map(c => c.charCodeAt(0));
    out.push(...u32(body.length));
    const td = t.concat(body);
    td.forEach(v => out.push(v));
    out.push(...u32(crc32_(td)));
  };
  chunk('IHDR', u32(w).concat(u32(w), [1, 0, 0, 0, 0])); // 1비트, 흑백
  chunk('IDAT', z);
  chunk('IEND', []);
  return out;
}

let CRC_TABLE_ = null;
function crc32_(bytes) {
  if (!CRC_TABLE_) {
    CRC_TABLE_ = [];
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; CRC_TABLE_.push(c >>> 0); }
  }
  let c = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE_[(c ^ bytes[i]) & 255] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

/** Apps Script용: 텍스트 → PNG Blob */
function qrPngBlob_(text) {
  const bytes = qrPngBytes_(qrMatrix_(text), 8, 4).map(v => (v > 127 ? v - 256 : v)); // Blob은 -128~127 바이트
  return Utilities.newBlob(bytes, 'image/png', 'qr.png');
}

// Node 환경 테스트용 (Apps Script에서는 무시됨)
if (typeof module !== 'undefined') module.exports = { qrMatrix_, qrPngBytes_ };
