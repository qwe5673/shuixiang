(() => {
  'use strict';

  const MAX_METADATA = 8 * 1024 * 1024;
  const typeAt = (view, offset) => String.fromCharCode(...new Uint8Array(view.buffer, view.byteOffset + offset, 4));

  function boxAt(view, offset) {
    const size = view.getUint32(offset);
    const header = size === 1 ? 16 : 8;
    const length = size === 1 ? Number(view.getBigUint64(offset + 8)) : size || view.byteLength - offset;
    if (length < header || !Number.isSafeInteger(length)) throw new Error('Invalid media box');
    return { type: typeAt(view, offset + 4), header, length };
  }

  function* boxes(view) {
    for (let offset = 0; offset + 8 <= view.byteLength;) {
      const { type, header, length } = boxAt(view, offset);
      if (offset + length > view.byteLength) throw new Error('Incomplete media box');
      yield { type, data: new DataView(view.buffer, view.byteOffset + offset + header, length - header) };
      offset += length;
    }
  }

  function child(view, type) {
    return view && [...boxes(view)].find(box => box.type === type)?.data;
  }

  function editOffset(edits, movieScale, mediaScale) {
    if (!edits) return 0;
    const version = edits.getUint8(0);
    const count = edits.getUint32(4);
    const entrySize = version === 1 ? 20 : 12;
    let empty = 0;
    for (let index = 0; index < count; index++) {
      const at = 8 + index * entrySize;
      const duration = version === 1 ? Number(edits.getBigUint64(at)) : edits.getUint32(at);
      const start = version === 1 ? Number(edits.getBigInt64(at + 8)) : edits.getInt32(at + 4);
      if (start >= 0) return empty / movieScale - start / mediaScale;
      empty += duration;
    }
    return 0;
  }

  function presentationTimes(movie) {
    const movieHeader = child(movie, 'mvhd');
    const scaleOf = view => view.getUint32(view.getUint8(0) === 1 ? 20 : 12);
    for (const track of boxes(movie)) {
      if (track.type !== 'trak') continue;
      const media = child(track.data, 'mdia');
      const handler = child(media, 'hdlr');
      if (!handler || typeAt(handler, 8) !== 'vide') continue;
      const scale = scaleOf(child(media, 'mdhd'));
      const table = child(child(media, 'minf'), 'stbl');
      const decoding = child(table, 'stts');
      const composition = child(table, 'ctts');
      const offset = editOffset(child(child(track.data, 'edts'), 'elst'), scaleOf(movieHeader), scale);
      if (!scale || !decoding) return [];
      const times = [];
      let clock = 0;
      let compositionIndex = 8;
      let remaining = 0;
      let adjustment = 0;
      for (let at = 8; at + 8 <= decoding.byteLength; at += 8) {
        const count = decoding.getUint32(at);
        const delta = decoding.getUint32(at + 4);
        if (count > 2_000_000 - times.length) return [];
        for (let sample = 0; sample < count; sample++) {
          if (composition) {
            if (!remaining) {
              remaining = composition.getUint32(compositionIndex);
              adjustment = composition.getUint8(0) === 1
                ? composition.getInt32(compositionIndex + 4) : composition.getUint32(compositionIndex + 4);
              compositionIndex += 8;
            }
            remaining--;
          }
          times.push(((clock + adjustment) / scale + offset) * 1000);
          clock += delta;
        }
      }
      return times.filter(time => time >= -0.001).map(time => Math.max(0, time)).sort((a, b) => a - b);
    }
    return [];
  }

  async function readFrameTimes(source, signal) {
    let whole;
    async function read(offset, length) {
      if (whole) return whole.slice(offset, offset + length);
      const response = await fetch(source, { headers: { Range: `bytes=${offset}-${offset + length - 1}` }, signal });
      if (response.status === 206) return response.arrayBuffer();
      const size = Number(response.headers.get('Content-Length'));
      if (response.ok && size > 0 && size <= MAX_METADATA) {
        whole = await response.arrayBuffer();
        return whole.slice(offset, offset + length);
      }
      await response.body?.cancel();
      return new ArrayBuffer(0);
    }
    try {
      for (let offset = 0, index = 0; index < 128; index++) {
        const header = new DataView(await read(offset, 16));
        if (header.byteLength < 8 || header.getUint32(0) === 0) return [];
        const box = boxAt(header, 0);
        if (box.type === 'moov') {
          if (box.length > MAX_METADATA) return [];
          return presentationTimes(new DataView(await read(offset + box.header, box.length - box.header)));
        }
        offset += box.length;
      }
    } catch { /* Unsupported sources can still be adjusted in small time increments. */ }
    return [];
  }

  function adjacentFrame(times, current, direction) {
    let lo = 0;
    let hi = times.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (times[mid] <= current + 0.05) lo = mid + 1;
      else hi = mid;
    }
    return direction > 0 ? times[lo] : times[Math.max(0, lo - 2)];
  }

  window.FramewordsVideoFrames = { readFrameTimes, adjacentFrame };
})();
