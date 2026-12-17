// ============================================================================
//  pptxEngine.js - Pure-JS OOXML .pptx generator with real PowerPoint
//  animations, click triggers (<p:timing>), slide-jump hyperlinks, and images.
//  Zero external dependencies. Produces 100% valid 16:9 Widescreen .pptx.
// ============================================================================

(function (global) {
  'use strict';

  const SLIDE_W_PT = 960;
  const SLIDE_H_PT = 540;
  const emu = (pt) => Math.round(pt * 12700);

  function xmlEsc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function hex(color) {
    return String(color || 'FFFFFF').replace(/^#/, '').toUpperCase();
  }

  // ---- Pure-JS ZIP builder (STORE method 0 + CRC32) -------------------------
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[i] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  const utf8Enc = new TextEncoder();

  function buildZip(entries) {
    // entries: Array<{ name: string, data: Uint8Array | string }>
    const locals = [];
    const centrals = [];
    let offset = 0;

    for (const entry of entries) {
      const nameBytes = utf8Enc.encode(entry.name);
      const dataBytes = (typeof entry.data === 'string') ? utf8Enc.encode(entry.data) : entry.data;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local file header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034B50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8 flag
      lv.setUint16(8, 0, true); // method 0 = STORE
      lv.setUint16(10, 0, true); // time
      lv.setUint16(12, 0x5421, true); // date
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      // Central directory header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014B50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x5421, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);

      locals.push(lh, dataBytes);
      centrals.push(ch);
      offset += lh.length + dataBytes.length;
    }

    const cdStart = offset;
    let cdSize = 0;
    for (const c of centrals) cdSize += c.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054B50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, cdStart, true);
    ev.setUint16(20, 0, true);

    const out = new Uint8Array(cdStart + cdSize + 22);
    let pos = 0;
    for (const part of locals) { out.set(part, pos); pos += part.length; }
    for (const part of centrals) { out.set(part, pos); pos += part.length; }
    out.set(eocd, pos);
    return out;
  }

  function bytesToBase64(bytes) {
    let binary = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function dataUrlToBytes(dataUrl) {
    const m = /^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i.exec(dataUrl || '');
    if (!m) return null;
    const ext = m[1].toLowerCase() === 'jpeg' ? 'jpg' : m[1].toLowerCase();
    const bin = atob(m[2]);
    const arr = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    return { ext, bytes: arr };
  }

  // ---- Slide class ----------------------------------------------------------
  class Slide {
    constructor(deck, index) {
      this.deck = deck;
      this.index = index; // 1-based
      this.bg1 = 'FFFFFF';
      this.bg2 = null;
      this.shapes = [];
      this.nextSpId = 2;
      this.rels = []; // { id, type, target }
      this.nextRelId = 2; // rId1 is always slideLayout1
      this.triggers = new Map(); // triggerSpId -> Array<{ targetId, kind: 'entr'|'exit', dur }>
    }

    setBg(c1, c2) {
      this.bg1 = hex(c1);
      this.bg2 = c2 ? hex(c2) : null;
      return this;
    }

    _addRel(type, target) {
      const id = 'rId' + (this.nextRelId++);
      this.rels.push({ id, type, target });
      return id;
    }

    addShape(opts) {
      const spid = this.nextSpId++;
      const o = Object.assign({
        spid,
        type: 'roundRect', // rect, roundRect, ellipse, star5, heart, triangle, rightArrow
        x: 0, y: 0, w: 100, h: 50,
        fill: null,
        fillAlpha: null, // 0..100000
        line: null,
        lineW: 1.5,
        radius: 0.14, // for roundRect (0..0.5)
        text: '',
        font: 'Arial',
        fontSize: 20,
        bold: false,
        italic: false,
        color: '1F2937',
        align: 'ctr', // l, ctr, r
        valign: 'ctr', // t, ctr, b
        marginX: 8,
        marginY: 6,
        shadow: false,
        jumpSlide: null, // 1-based slide index
        name: 'Shape ' + spid
      }, opts);
      o.spid = spid;
      this.shapes.push({ kind: 'sp', o });
      return spid;
    }

    addImage(opts) {
      const parsed = dataUrlToBytes(opts.dataUrl);
      if (!parsed) return null;
      const mediaName = this.deck._addMedia(parsed.ext, parsed.bytes);
      const rId = this._addRel(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        '../media/' + mediaName
      );
      const spid = this.nextSpId++;
      this.shapes.push({
        kind: 'pic',
        o: {
          spid,
          rId,
          x: opts.x || 0,
          y: opts.y || 0,
          w: opts.w || 200,
          h: opts.h || 150,
          name: opts.name || ('Picture ' + spid)
        }
      });
      return spid;
    }

    // Add interactive trigger: clicking triggerId runs entrance or exit fade on targetId
    addTrigger(triggerId, targetId, kind = 'entr', dur = 350) {
      if (!this.triggers.has(triggerId)) this.triggers.set(triggerId, []);
      this.triggers.get(triggerId).push({ targetId, kind, dur });
      return this;
    }

    _renderShape(item) {
      if (item.kind === 'pic') {
        const p = item.o;
        return `<p:pic>
          <p:nvPicPr>
            <p:cNvPr id="${p.spid}" name="${xmlEsc(p.name)}"/>
            <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
            <p:nvPr/>
          </p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="${p.rId}"/>
            <a:stretch><a:fillRect/></a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm><a:off x="${emu(p.x)}" y="${emu(p.y)}"/><a:ext cx="${emu(p.w)}" cy="${emu(p.h)}"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
        </p:pic>`;
      }

      const o = item.o;
      let hlinkXml = '';
      if (o.jumpSlide != null) {
        const rId = this._addRel(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
          `slide${o.jumpSlide}.xml`
        );
        hlinkXml = `<a:hlinkClick r:id="${rId}" action="ppaction://hlinksldjump"/>`;
      }

      let fillXml = '<a:noFill/>';
      if (o.fill) {
        const alphaXml = (o.fillAlpha != null) ? `<a:alpha val="${Math.round(o.fillAlpha)}"/>` : '';
        fillXml = `<a:solidFill><a:srgbClr val="${hex(o.fill)}">${alphaXml}</a:srgbClr></a:solidFill>`;
      }

      const lineXml = o.line
        ? `<a:ln w="${emu(o.lineW)}"><a:solidFill><a:srgbClr val="${hex(o.line)}"/></a:solidFill></a:ln>`
        : `<a:ln><a:noFill/></a:ln>`;

      const shadowXml = o.shadow
        ? `<a:effectLst><a:outerShdw blurRad="63500" dist="38100" dir="5400000" algn="ctr"><a:srgbClr val="000000"><a:alpha val="22000"/></a:srgbClr></a:outerShdw></a:effectLst>`
        : '';

      const avLst = (o.type === 'roundRect')
        ? `<a:avLst><a:gd name="adj" fmla="val ${Math.round((o.radius || 0.14) * 100000)}"/></a:avLst>`
        : '<a:avLst/>';

      const lines = String(o.text == null ? '' : o.text).split('\n');
      const paras = lines.map((ln) => {
        const rPr = `<a:rPr lang="vi-VN" sz="${Math.round(o.fontSize * 100)}" b="${o.bold ? 1 : 0}" i="${o.italic ? 1 : 0}" dirty="0"><a:solidFill><a:srgbClr val="${hex(o.color)}"/></a:solidFill><a:latin typeface="${xmlEsc(o.font)}"/><a:cs typeface="${xmlEsc(o.font)}"/></a:rPr>`;
        if (!ln) return `<a:p><a:pPr algn="${o.align}"/><a:endParaRPr lang="vi-VN" sz="${Math.round(o.fontSize * 100)}"/></a:p>`;
        return `<a:p><a:pPr algn="${o.align}"/><a:r>${rPr}<a:t>${xmlEsc(ln)}</a:t></a:r></a:p>`;
      }).join('');

      return `<p:sp>
        <p:nvSpPr>
          <p:cNvPr id="${o.spid}" name="${xmlEsc(o.name)}">${hlinkXml}</p:cNvPr>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="${emu(o.x)}" y="${emu(o.y)}"/><a:ext cx="${emu(o.w)}" cy="${emu(o.h)}"/></a:xfrm>
          <a:prstGeom prst="${o.type}">${avLst}</a:prstGeom>
          ${fillXml}
          ${lineXml}
          ${shadowXml}
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" lIns="${emu(o.marginX)}" tIns="${emu(o.marginY)}" rIns="${emu(o.marginX)}" bIns="${emu(o.marginY)}" anchor="${o.valign}" anchorCtr="0"/>
          <a:lstStyle/>
          ${paras}
        </p:txBody>
      </p:sp>`;
    }

    _renderTiming() {
      if (this.triggers.size === 0) return '';
      let nid = 3;
      const bldIds = new Set();
      let seqsXml = '';

      for (const [triggerId, actions] of this.triggers.entries()) {
        const seqId = nid++;
        const parOuter = nid++;
        const parInner = nid++;
        let effectsXml = '';

        actions.forEach((act, idx) => {
          const effId = nid++;
          const setId = nid++;
          const animId = nid++;
          const isEntr = act.kind === 'entr';
          const nodeType = idx === 0 ? 'clickEffect' : 'withEffect';
          if (isEntr) bldIds.add(act.targetId);

          if (isEntr) {
            effectsXml += `<p:par>
              <p:cTn id="${effId}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="${nodeType}">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                  <p:set>
                    <p:cBhvr>
                      <p:cTn id="${setId}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                      <p:tgtEl><p:spTgt spid="${act.targetId}"/></p:tgtEl>
                      <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                    </p:cBhvr>
                    <p:to><p:strVal val="visible"/></p:to>
                  </p:set>
                  <p:animEffect transition="in" filter="fade">
                    <p:cBhvr>
                      <p:cTn id="${animId}" dur="${act.dur}"/>
                      <p:tgtEl><p:spTgt spid="${act.targetId}"/></p:tgtEl>
                    </p:cBhvr>
                  </p:animEffect>
                </p:childTnLst>
              </p:cTn>
            </p:par>`;
          } else {
            effectsXml += `<p:par>
              <p:cTn id="${effId}" presetID="10" presetClass="exit" presetSubtype="0" fill="hold" nodeType="${nodeType}">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                  <p:animEffect transition="out" filter="fade">
                    <p:cBhvr>
                      <p:cTn id="${animId}" dur="${act.dur}"/>
                      <p:tgtEl><p:spTgt spid="${act.targetId}"/></p:tgtEl>
                    </p:cBhvr>
                  </p:animEffect>
                  <p:set>
                    <p:cBhvr>
                      <p:cTn id="${setId}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${act.dur - 1}"/></p:stCondLst></p:cTn>
                      <p:tgtEl><p:spTgt spid="${act.targetId}"/></p:tgtEl>
                      <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                    </p:cBhvr>
                    <p:to><p:strVal val="hidden"/></p:to>
                  </p:set>
                </p:childTnLst>
              </p:cTn>
            </p:par>`;
          }
        });

        seqsXml += `<p:seq concurrent="1" nextAc="seek">
          <p:cTn id="${seqId}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst>
              <p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${triggerId}"/></p:tgtEl></p:cond>
            </p:stCondLst>
            <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
            <p:childTnLst>
              <p:par>
                <p:cTn id="${parOuter}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="${parInner}" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>${effectsXml}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
          <p:nextCondLst>
            <p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${triggerId}"/></p:tgtEl></p:cond>
          </p:nextCondLst>
        </p:seq>`;
      }

      const bldXml = bldIds.size > 0
        ? `<p:bldLst>${Array.from(bldIds).map((id) => `<p:bldP spid="${id}" grpId="0"/>`).join('')}</p:bldLst>`
        : '';

      return `<p:timing>
        <p:tnLst>
          <p:par>
            <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
              <p:childTnLst>
                <p:seq concurrent="1" nextAc="seek">
                  <p:cTn id="2" dur="indefinite" nodeType="mainSeq"/>
                  <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
                  <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
                </p:seq>
                ${seqsXml}
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:tnLst>
        ${bldXml}
      </p:timing>`;
    }

    toXml() {
      const shapesXml = this.shapes.map((it) => this._renderShape(it)).join('');
      const bgPr = this.bg2
        ? `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${this.bg1}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${this.bg2}"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>`
        : `<a:solidFill><a:srgbClr val="${this.bg1}"/></a:solidFill>`;

      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr>${bgPr}<a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${shapesXml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
  ${this._renderTiming()}
</p:sld>`;
    }

    relsXml() {
      const items = [
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`
      ];
      for (const r of this.rels) {
        items.push(`<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"/>`);
      }
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
    }
  }

  // ---- Deck class -----------------------------------------------------------
  class Deck {
    constructor() {
      this.slides = [];
      this.media = []; // { name, ext, bytes }
    }

    addSlide() {
      const s = new Slide(this, this.slides.length + 1);
      this.slides.push(s);
      return s;
    }

    _addMedia(ext, bytes) {
      const name = `image${this.media.length + 1}.${ext}`;
      this.media.push({ name, ext, bytes });
      return name;
    }

    toUint8Array() {
      const entries = [];
      const slideOverrides = this.slides.map((s) =>
        `<Override PartName="/ppt/slides/slide${s.index}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
      ).join('');

      const mediaExts = new Set(this.media.map((m) => m.ext));
      const extraDefaults = [];
      if (mediaExts.has('png')) extraDefaults.push('<Default Extension="png" ContentType="image/png"/>');
      if (mediaExts.has('jpg')) extraDefaults.push('<Default Extension="jpg" ContentType="image/jpeg"/>');
      if (mediaExts.has('gif')) extraDefaults.push('<Default Extension="gif" ContentType="image/gif"/>');

      entries.push({
        name: '[Content_Types].xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${extraDefaults.join('')}
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  ${slideOverrides}
</Types>`
      });

      entries.push({
        name: '_rels/.rels',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
      });

      const sldIdLst = this.slides.map((s) =>
        `<p:sldId id="${255 + s.index}" r:id="rId${s.index + 5}"/>`
      ).join('');

      entries.push({
        name: 'ppt/presentation.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="${emu(SLIDE_W_PT)}" cy="${emu(SLIDE_H_PT)}"/>
  <p:notesSz cx="${emu(SLIDE_H_PT)}" cy="${emu(SLIDE_W_PT)}"/>
</p:presentation>`
      });

      const slideRels = this.slides.map((s) =>
        `<Relationship Id="rId${s.index + 5}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${s.index}.xml"/>`
      ).join('');

      entries.push({
        name: 'ppt/_rels/presentation.xml.rels',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
  ${slideRels}
</Relationships>`
      });

      entries.push({
        name: 'ppt/presProps.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`
      });

      entries.push({
        name: 'ppt/viewProps.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr></p:viewPr>`
      });

      entries.push({
        name: 'ppt/tableStyles.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`
      });

      entries.push({
        name: 'ppt/theme/theme1.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`
      });

      entries.push({
        name: 'ppt/slideMasters/slideMaster1.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`
      });

      entries.push({
        name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`
      });

      entries.push({
        name: 'ppt/slideLayouts/slideLayout1.xml',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`
      });

      entries.push({
        name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`
      });

      for (const s of this.slides) {
        // Render XML first so hyperlinks register their rels before relsXml()!
        const xml = s.toXml();
        entries.push({ name: `ppt/slides/slide${s.index}.xml`, data: xml });
        entries.push({ name: `ppt/slides/_rels/slide${s.index}.xml.rels`, data: s.relsXml() });
      }

      for (const m of this.media) {
        entries.push({ name: `ppt/media/${m.name}`, data: m.bytes });
      }

      return buildZip(entries);
    }

    toBase64() {
      return bytesToBase64(this.toUint8Array());
    }
  }

  global.PptxEngine = { Deck, SLIDE_W_PT, SLIDE_H_PT };
})(typeof window !== 'undefined' ? window : globalThis);
