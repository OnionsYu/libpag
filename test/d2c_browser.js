/**
 * Run from the repository root. See src/pagx/html/d2c/README.md for input formats.
 * The comparison writes the differences for inspection. Missing text and broken references fail.
 */
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const puppeteer = require('puppeteer');

async function openPage(browser, file, width) {
  const page = await browser.newPage();
  try {
    await page.setViewport({ width, height: 900, deviceScaleFactor: 1 });
    await page.goto(pathToFileURL(path.resolve(file)).href);
    await page.evaluate(() => document.fonts.ready);
    return page;
  } catch (error) {
    await page.close();
    throw error;
  }
}

async function snapshot(browser, file, width, screenshot) {
  const page = await openPage(browser, file, width);
  try {
    const result = await page.evaluate(() => {
      const tree = [], anchors = [], broken = [];
      const occurrences = new Map();
      const properties = ['position', 'display', 'fontSize', 'fontWeight', 'lineHeight',
        'whiteSpace', 'textAlign', 'color', 'backgroundColor', 'flexDirection', 'alignItems',
        'justifyContent', 'marginLeft', 'marginTop', 'padding', 'borderRadius', 'overflow'];
      function visit(el, parent) {
        const { localName: tag, dataset: data } = el;
        const textElement = el.matches('p,h1,h2,h3,h4,h5,h6,span,input');
        const text = textElement ? (tag === 'input' ? el.placeholder : el.textContent) : '';
        const ph = el.hasAttribute('data-ph') ? [data.nodeId, data.export, data.ph, data.src] : null;
        const index = tree.length;
        const box = el.getBoundingClientRect();
        const style = getComputedStyle(el);
        tree.push({ tag, parent, text, component: data.compId, name: data.name, ph,
          box: [box.x, box.y, box.width, box.height],
          style: Object.fromEntries(properties.map(key => [key, style[key]])) });
        function anchor(kind, value) {
          const key = JSON.stringify([kind, value]);
          const count = (occurrences.get(key) || 0) + 1;
          occurrences.set(key, count);
          anchors.push({ kind, key: key + ':' + count, index });
        }
        if (textElement && !el.parentElement.closest('p,h1,h2,h3,h4,h5,h6,span')) anchor('text', text);
        if (ph && data.nodeId) anchor('ph', data.nodeId);
        if (data.compId) anchor('component', data.compId);
        for (const child of el.children) visit(child, index);
      }
      visit(document.querySelector('.page'), -1);
      function checkReferences(root) {
        for (const el of root.querySelectorAll('use,img,[fill],[stroke],[mask],[clip-path]')) {
          if (el.localName === 'img' && (!el.complete || !el.naturalWidth)) {
            // Template content is inert until instantiated.
            if (el.isConnected) broken.push(el.src);
          }
          for (const name of ['href', 'fill', 'stroke', 'mask', 'clip-path']) {
            const value = el.getAttribute(name) || '';
            const match = /^#(.+)$/.exec(name === 'href' ? value : '') || /^url\(#(.+)\)$/.exec(value);
            if (match && !document.getElementById(match[1])) broken.push(value);
          }
        }
      }
      checkReferences(document);
      for (const template of document.querySelectorAll('template')) checkReferences(template.content);
      return { tree, anchors, broken };
    });
    if (screenshot) await page.screenshot({ path: screenshot, fullPage: true });
    return result;
  } finally {
    await page.close();
  }
}

function compare(reference, native) {
  const index = snapshot => new Map(snapshot.anchors.map(a => [a.key, a]));
  const a = index(reference), b = index(native);
  const missing = [], extra = [], geometry = [], styles = [];
  for (const [key, anchor] of a) {
    if (!b.has(key)) {
      missing.push(anchor);
      continue;
    }
    const left = reference.tree[anchor.index], right = native.tree[b.get(key).index];
    const delta = Math.max(...left.box.map((v, i) => Math.abs(v - right.box[i])));
    if (delta > 0.5) geometry.push({ key, delta, reference: left.box, native: right.box });
    const changed = Object.keys(left.style).filter(k => left.style[k] !== right.style[k]);
    if (changed.length) styles.push({ key, changed });
  }
  for (const [key, anchor] of b) if (!a.has(key)) extra.push(anchor);
  const structure = s => s.tree.map(n => [n.tag, n.parent, n.text, n.component, n.ph]);
  const equalTree = JSON.stringify(structure(reference)) === JSON.stringify(structure(native));
  return { equalTree, missing, extra, geometry, styles };
}

async function corpus(browser, args) {
  const [nativeDir, referenceDir, out, flag] = args;
  assert(out && (!flag || flag === '--screenshots'), 'compare NATIVE_DIR REFERENCE_DIR OUT [--screenshots]');
  fs.mkdirSync(out, { recursive: true });
  const summary = [];
  let failures = 0;
  for (const mode of ['default', 'svg']) {
    const pages = dir => fs.readdirSync(path.join(dir, mode)).filter(f => f.endsWith('.html')).sort();
    const files = pages(nativeDir);
    assert(files.length > 0);
    assert.deepEqual(files, pages(referenceDir), mode + ' page selection');
    for (const file of files) {
      const stem = path.basename(file, '.html');
      const reports = dir => fs.readFileSync(path.join(dir, mode, stem + '.log'), 'utf8');
      const nativeFrame = /^frame=(.*?) width=([\d.]+) height=([\d.]+) fit=(\w+)/m.exec(reports(nativeDir));
      const referenceFrame = /^画板: (.*?)\s+([\d.]+)x([\d.]+)\s+适配: (\w+)/m.exec(reports(referenceDir));
      assert(nativeFrame && referenceFrame, stem + ' needs both --report logs');
      assert.equal(nativeFrame[1], referenceFrame[1], file);
      assert.equal(nativeFrame[4], referenceFrame[4], file);
      for (let i = 2; i <= 3; i++) assert(Math.abs(nativeFrame[i] - referenceFrame[i]) <= 0.01, file);
      for (const width of new Set([Math.round(Number(nativeFrame[2])), 375])) {
        const prefix = path.join(out, mode + '-' + stem + '-' + width);
        const capture = (dir, label) => snapshot(browser, path.join(dir, mode, file), width,
          flag ? prefix + '-' + label + '.png' : undefined);
        const reference = await capture(referenceDir, 'mjs');
        const native = await capture(nativeDir, 'cpp');
        const diff = compare(reference, native);
        const textChanges = [...diff.missing, ...diff.extra].filter(a => a.kind === 'text').length;
        failures += textChanges + native.broken.length;
        const row = { mode, frame: stem, width, equalTree: diff.equalTree, textChanges,
          missing: diff.missing.length, extra: diff.extra.length, geometry: diff.geometry.length,
          maxDelta: Math.max(0, ...diff.geometry.map(e => e.delta)), broken: native.broken.length };
        summary.push(row);
        console.log(JSON.stringify(row));
        fs.writeFileSync(prefix + '.json', JSON.stringify({ row, diff, reference, native }));
      }
    }
  }
  fs.writeFileSync(path.join(out, 'summary.json'), JSON.stringify(summary, null, 2));
  assert.equal(failures, 0, 'text or resource differences; inspect the case reports');
}

async function themedPaint(browser, cli, out) {
  const src = path.join(out, 'theme.pagx'), dst = path.join(out, 'theme.html');
  fs.writeFileSync(src, `<pagx width="320" height="140"><Resources>
    <Composition id="icon" width="20" height="20"><Layer width="20" height="20">
      <Group><Rectangle position="10,10" size="20,20"/><Fill><LinearGradient startPoint="0,0" endPoint="1,0">
        <ColorStop offset="0" color="#12345677" data-css-color="stop-color: var(--theme, #123456)"/>
        <ColorStop offset="1" color="#FFFFFF"/></LinearGradient></Fill></Group>
      <Group><Ellipse position="10,10" size="4,4"/><Stroke width="2" data-css-color="var(--theme, #123456)"/></Group>
    </Layer></Composition></Resources>
    <Layer name="A" data-component-id="a" composition="@icon" width="20" height="20"/>
    <Layer name="B" data-component-id="b" composition="@icon" x="40" width="20" height="20"/>
    <Layer id="caption" y="50"><Text text="Brand"/><Fill alpha="0.5" data-css-color="var(--theme, #123456)"/></Layer>
    </pagx>`);
  execFileSync(cli, ['export', '--html-profile', 'd2c', '--html-fit', 'none', '--html-svg-icons', '--input', src, '--output', dst]);
  const page = await openPage(browser, dst, 320);
  try {
    const values = await page.evaluate(() => {
      const vectors = [...document.querySelectorAll('.page svg')];
      const fallback = getComputedStyle(vectors[0].querySelector('stop')).stopColor;
      const colors = ['rgb(170, 0, 0)', 'rgb(0, 0, 170)'];
      const paints = vectors.map((svg, i) => {
        svg.closest('[data-comp-id]').style.setProperty('--theme', colors[i]);
        const gradient = svg.querySelector('linearGradient'), stop = gradient.querySelector('stop');
        const usage = [...svg.querySelectorAll('[fill]')].find(el => el.getAttribute('fill') === 'url(#' + gradient.id + ')');
        return [getComputedStyle(stop).stopColor, getComputedStyle(stop).stopOpacity,
          getComputedStyle(svg.querySelector('[stroke]')).stroke, Boolean(usage && document.getElementById(gradient.id) === gradient)];
      });
      const caption = document.querySelector('.page [data-node-id="caption"]');
      caption.style.setProperty('--theme', 'rgba(20,40,60,0.5)');
      const canvas = document.createElement('canvas').getContext('2d');
      canvas.fillStyle = getComputedStyle(caption).color;
      canvas.fillRect(0, 0, 1, 1);
      return { fallback, paints, alpha: canvas.getImageData(0, 0, 1, 1).data[3] };
    });
    assert.equal(values.fallback, 'rgb(18, 52, 86)');
    assert.deepEqual(values.paints, ['rgb(170, 0, 0)', 'rgb(0, 0, 170)'].map(c => [c, '1', c, true]));
    assert(Math.abs(values.alpha - 64) <= 1);
  } finally {
    await page.close();
  }
}

async function visibilityLayout(browser, cli, out) {
  const src = path.join(out, 'visibility.pagx'), dst = path.join(out, 'visibility.html');
  fs.writeFileSync(src, `<pagx width="320" height="160"><Layer id="stack" width="240" height="64"
    layout="horizontal" padding="8" gap="-4" alignment="start">
    <Layer id="fixed" width="32" height="16" alpha="0" flex="9"/>
    <Layer id="weighted" flex="3" visible="false" height="20"/>
    <Layer id="excluded" includeInLayout="false" data-stack-positioning="auto" visible="false" width="40" height="12"/>
    <Layer id="visible" flex="1" height="20"><Rectangle position="5,5" size="10,10"/><Fill color="#445566"/></Layer>
    <Layer id="faint" width="20" height="16" alpha="0.00001"><Text text="Faint"/></Layer>
    </Layer></pagx>`);
  execFileSync(cli, ['export', '--html-profile', 'd2c', '--html-fit', 'none', '--input', src, '--output', dst]);
  const page = await openPage(browser, dst, 320);
  try {
    const sizes = await page.evaluate(() => {
      const stack = document.querySelector('.page [data-node-id="stack"]');
      const slots = [...stack.querySelectorAll(':scope > [aria-hidden="true"]')];
      const visible = stack.querySelector('[data-node-id="visible"]');
      const box = e => e.getBoundingClientRect();
      const measure = () => [box(slots[0]).width, box(slots[1]).width, box(visible).width, box(visible).left - box(stack).left];
      const before = measure();
      stack.style.width = '320px';
      return { before, after: measure(), slots: slots.length, opacity: +getComputedStyle(stack.querySelector('[data-node-id="faint"]')).opacity,
        anonymous: slots.every(s => !s.hasAttribute('data-node-id') && !s.textContent.trim()) };
    });
    assert.equal(sizes.slots, 2);
    assert(sizes.anonymous && Math.abs(sizes.opacity - 0.00001) < 1e-10);
    // Available main size minus fixed children and three negative gaps, in a 3:1 ratio.
    for (const [i, width] of [240, 320].entries()) {
      const unit = (width - 16 - 32 - 20 + 12) / 4;
      const measured = i ? sizes.after : sizes.before;
      [32, unit * 3, unit, 8 + 32 + unit * 3 - 8].forEach((v, j) =>
        assert(Math.abs(measured[j] - v) <= 0.5, JSON.stringify({ width, measured, expected: v })));
    }
  } finally {
    await page.close();
  }
}

async function textBoxLayout(browser, cli, out) {
  const src = path.join(out, 'text-boxes.pagx'), dst = path.join(out, 'text-boxes.html');
  const run = (value, size = 14) => `<Text text="${value}" fontSize="${size}"/>`;
  const paragraph = (id, runs, box = '', resize = 'height') => `<Layer id="${id}" data-text-auto-resize="${resize}">
    <TextBox width="120" lineHeight="20" ${box}>${runs}</TextBox></Layer>`;
  const clip = 'height="44" overflow="hidden" data-max-lines="1" data-text-truncation="1"';
  const fixedText = `<TextBox width="40" height="30" lineHeight="20">${run('Label')}</TextBox>`;
  fs.writeFileSync(src, `<pagx width="320" height="600"><Layer width="240" layout="vertical" alignment="start">
    ${paragraph('plain', run('Label'))}
    ${paragraph('leading', run('&#10;One'))}
    ${paragraph('trailing', run('One&#10;'))}
    ${paragraph('blank', run('&#10;&#10;'))}
    ${paragraph('multi', run('One&#10;') + run('Two&#10;&#10;', 16) + run(''))}
    <Layer id="card" layout="horizontal" padding="6,4" data-cocraft-height-size-type="hug">
      ${paragraph('label', run('Label&#10;'), clip + ' paragraphAlign="middle"', 'none')}
    </Layer>
    ${paragraph('bottom', run('Label'), 'height="44" paragraphAlign="far"', 'none')}
    <Layer id="auto-card" layout="vertical" padding="6" data-cocraft-height-size-type="hug">
      ${paragraph('editable', run('Short'), 'height="44"')}
    </Layer>
    <Layer id="rich"><TextBox width="200">${run('Long first run&#10;')}${run('B&#10;', 28)}</TextBox></Layer>
    <Layer id="allocation" layout="horizontal" width="240" height="84" padding="2">
      <Layer id="ratio" width="40" height="50%">${fixedText}</Layer>
      <Layer id="stretch" width="40" data-stack-child-align-self="stretch">${fixedText}</Layer>
    </Layer>
    </Layer></pagx>`);
  execFileSync(cli, ['export', '--html-profile', 'd2c', '--html-fit', 'none', '--input', src, '--output', dst]);
  const page = await openPage(browser, dst, 320);
  try {
    const values = await page.evaluate(() => {
      const get = id => document.querySelector(`.page [data-node-id="${id}"]`);
      const heights = ids => ids.map(id => get(id).offsetHeight);
      const glyphTop = id => {
        const el = get(id), range = document.createRange();
        range.setStart(el.firstChild, 0);
        range.setEnd(el.firstChild, 1);
        return range.getBoundingClientRect().top - el.getBoundingClientRect().top;
      };
      const lines = heights(['plain', 'leading', 'trailing', 'blank', 'multi']);
      const boxes = heights(['label', 'card', 'bottom', 'editable', 'auto-card']);
      const text = get('multi').textContent;
      const middle = glyphTop('label') - glyphTop('plain'), far = glyphTop('bottom') - glyphTop('plain');
      const edited = ['New\n', 'New', ''].map(value => {
        get('multi').textContent = value;
        return get('multi').offsetHeight;
      });
      const rich = get('rich'), richHeight = rich.offsetHeight;
      rich.querySelector('span').textContent += 'X';
      const allocation = [84, 124].map(h => {
        get('allocation').style.height = h + 'px';
        return heights(['ratio', 'stretch']);
      });
      get('label').textContent = 'Long label '.repeat(20);
      get('editable').textContent = 'Long paragraph '.repeat(20);
      const label = get('label');
      return { lines, boxes, text, middle, far, edited, richHeights: [richHeight, rich.offsetHeight], allocation,
        after: heights(['label', 'card', 'editable', 'auto-card']),
        truncated: label.scrollWidth > label.clientWidth && getComputedStyle(label).textOverflow === 'ellipsis' };
    });
    assert.deepEqual(values.lines, [20, 40, 40, 60, 80]);
    assert.deepEqual(values.boxes, [44, 56, 44, 20, 32]);
    assert.equal(values.text, 'One\nTwo\n\n');
    assert.equal(values.middle, 12);
    assert.equal(values.far, 24);
    assert.deepEqual(values.edited, [40, 20, 0]);
    assert.equal(values.richHeights[0], values.richHeights[1]);
    assert.deepEqual(values.allocation, [[40, 80], [60, 120]]);
    assert.deepEqual(values.after.slice(0, 2), [44, 56]);
    assert(values.truncated && values.after[2] > 44 && values.after[3] === values.after[2] + 12);
  } finally { await page.close(); }
}

async function localFlow(browser, cli, out) {
  const src = path.join(out, 'local-flow.pagx'), dst = path.join(out, 'local-flow.html');
  const rect = (id, x, y, w, h) => `<Layer id="${id}" x="${x}" y="${y}" width="${w}" height="${h}"><Rectangle position="${w/2},${h/2}" size="${w},${h}"/><Fill color="#334455"/></Layer>`;
  fs.writeFileSync(src, `<pagx width="140" height="120"><Layer id="panel" width="120" height="100" scrollRect="0,0,120,100">
    ${rect('under', 8, 60, 20, 16)}${rect('back', -10, 0, 160, 40)}
    <Layer id="time" x="6" y="4" width="22" height="12"><Text text="9:41" fontSize="9"/></Layer>
    ${rect('icon', 88, 7, 8, 6)}${rect('end', 102, 6, 12, 8)}${rect('front', 16, 70, 80, 28)}
    </Layer></pagx>`);
  execFileSync(cli, ['export', '--html-profile', 'd2c', '--html-fit', 'none', '--input', src, '--output', dst]);
  for (const width of [140, 375]) {
    const page = await openPage(browser, dst, width);
    try {
      const result = await page.evaluate(() => {
        const get = id => document.querySelector('.page [data-node-id="' + id + '"]');
        const panel = get('panel').getBoundingClientRect();
        const box = id => { const r = get(id).getBoundingClientRect(); return [r.x-panel.x, r.y-panel.y, r.width, r.height]; };
        const hit = (x, y) => document.elementFromPoint(panel.x+x, panel.y+y)?.dataset.nodeId;
        const before = box('icon'), gap = hit(60, 10), overlap = hit(20, 74);
        const text = get('time'), edit = 'office e\u0301 👩‍💻 '.repeat(20);
        text.textContent = edit;
        return { before, after: box('icon'), gap, overlap, edited: text.textContent === edit,
          flex: [text, get('icon'), get('end')].every(n => getComputedStyle(n.parentElement).display === 'flex' && getComputedStyle(n).position !== 'absolute') };
      });
      assert.deepEqual(result.before, [88, 7, 8, 6]);
      assert.equal(result.gap, 'back');
      assert.equal(result.overlap, 'front');
      assert(result.flex && result.edited && result.after[0] > result.before[0] + 100);
    } finally { await page.close(); }
  }
}

async function responsive(browser, args) {
  const [cli, fragmentPair, out] = args;
  assert(out, 'responsive PAGX_CLI FRAGMENT_PAIR OUTPUT_DIR');
  fs.mkdirSync(out, { recursive: true });
  await themedPaint(browser, cli, out);
  await visibilityLayout(browser, cli, out);
  await textBoxLayout(browser, cli, out);
  await localFlow(browser, cli, out);
  const near = (v, expected) => assert(Math.abs(v - expected) <= 0.5, v + ' differs from ' + expected);
  const page = await openPage(browser, fragmentPair, 900);
  try {
    const values = await page.evaluate(() => {
      const [a, b] = document.querySelectorAll('[data-pagx-d2c]');
      const box = e => e.getBoundingClientRect();
      const offset = root => box(root.querySelectorAll('p')[1]).top - box(root).top;
      const before = [offset(a), offset(b)];
      a.querySelector('p').textContent = 'Change the text length. '.repeat(30);
      const ids = Array.from(document.querySelectorAll('[id]'), e => e.id);
      return { before, after: [offset(a), offset(b)],
        widths: [a, b].map(root => box(root.querySelector('.page')).width),
        font: getComputedStyle(document.documentElement).fontSize,
        hostMargin: getComputedStyle(document.querySelector('#host')).marginTop,
        unique: ids.length === new Set(ids).size,
        local: [a, b].every(root => Array.from(root.querySelectorAll('use')).every(
          use => root.contains(document.getElementById(use.getAttribute('href').slice(1))))) };
    });
    near(values.widths[0], 240);
    near(values.widths[1], 375);
    assert(values.after[0] > values.before[0] + 100);
    near(values.after[1], values.before[1]);
    assert.equal(values.font, '19px');
    assert(parseFloat(values.hostMargin) > 0 && values.unique && values.local);
  } finally {
    await page.close();
  }
  const layoutSource = path.join(out, 'layout.pagx');
  const layoutPage = path.join(out, 'layout.html');
  fs.writeFileSync(layoutSource, `<pagx width="320" height="180">
    <Layer name="Layout" width="320" height="180" data-node-type="15" layout="vertical" gap="-4">
      <Layer width="100" height="20" data-node-type="13"><TextBox width="100" lineHeight="20" data-max-lines="1" data-text-truncation="1"><Text text="Short" fontSize="16"/></TextBox></Layer>
      <Layer width="100" height="30" scrollRect="0,0,100,30" data-component-id="viewport" layout="vertical">
        <Layer width="100" height="20" data-node-type="13"><TextBox width="100" lineHeight="20"><Text text="Body text" fontSize="16"/></TextBox></Layer>
        <Layer width="50" height="20" data-node-type="13" includeInLayout="false" x="80" y="30"><Text text="Edge" fontSize="16"/></Layer>
      </Layer>
    </Layer></pagx>`);
  execFileSync(cli, ['export', '--html-profile', 'd2c', '--html-fit', 'none',
    '--input', layoutSource, '--output', layoutPage]);
  const layout = await openPage(browser, layoutPage, 375);
  try {
    const dimensions = await layout.evaluate(() => {
      const single = document.querySelector('.page p');
      const clip = document.querySelector('[data-comp-id="viewport"]');
      const text = clip.querySelector('p');
      const before = single.offsetHeight;
      single.textContent = 'Long single-line title '.repeat(40);
      text.textContent = 'Wrapped body '.repeat(30);
      return { before, after: single.offsetHeight, ellipsis: getComputedStyle(single).textOverflow,
        truncated: single.scrollWidth > single.clientWidth, clipped: getComputedStyle(clip).overflow,
        window: clip.clientHeight, body: clip.scrollHeight,
        gap: clip.getBoundingClientRect().top - single.getBoundingClientRect().bottom };
    });
    near(dimensions.gap, -4);
    near(dimensions.after, dimensions.before);
    near(dimensions.window, 30);
    assert.equal(dimensions.ellipsis, 'ellipsis');
    assert.equal(dimensions.clipped, 'hidden');
    assert(dimensions.truncated && dimensions.body > dimensions.window);
  } finally {
    await layout.close();
  }
  for (const design of [750, 751]) {
    const src = path.join(out, design + '.pagx');
    fs.writeFileSync(src, '<pagx width="' + design + '" height="100"><Layer><Text text="Fit"/></Layer></pagx>');
    for (const fit of ['auto', 'rem', 'vw', 'scale', 'zoom', 'none']) {
      const dst = path.join(out, design + '-' + fit + '.html');
      execFileSync(cli, ['export', '--html-profile', 'd2c', '--html-fit', fit, '--input', src, '--output', dst]);
      for (const viewport of [375, 1000]) {
        const fitPage = await openPage(browser, dst, viewport);
        try {
          const actual = await fitPage.$eval('.page', el => el.getBoundingClientRect().width);
          near(actual, fit === 'none' ? design : Math.min(viewport, design));
        } finally {
          await fitPage.close();
        }
      }
    }
  }
  console.log('Passed themed paints, invisible flex items, local flow hit testing, fragment isolation, text box sizing, editable line breaks and 24 viewport/fit checks.');
}

async function main() {
  const [mode, ...args] = process.argv.slice(2);
  assert(mode === 'compare' || mode === 'responsive', 'expected compare or responsive');
  const browser = await puppeteer.launch({ headless: true, args: ['--no-sandbox', '--hide-scrollbars'] });
  try {
    if (mode === 'compare') await corpus(browser, args);
    else await responsive(browser, args);
  } finally {
    await browser.close();
  }
}
main().catch(error => { console.error(error); process.exitCode = 1; });
