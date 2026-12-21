const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');
const path = require('node:path');

const read = file => fs.readFileSync(path.join(__dirname, '..', file), 'utf8');
const front = read('Reverse Front Template.html');
const back = read('Reverse Back Template.html');
const scripts = html => [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(match => match[1]);
const keyboard = scripts(front).find(code => code.includes('window.reverseCardKeyHandler ='));
const rating = scripts(back).find(code => code.includes('function rateReverseCard'));

function reviewer(platform = 'desk') {
  const commands = [];
  const listeners = new Map();
  const buttons = [1, 3].map(ease => ({
    dataset: { ease: String(ease) },
    addEventListener(type, callback) { this[type] = callback; },
  }));
  const context = vm.createContext({
    document: {
      activeElement: { matches: () => false },
      querySelector: () => (context.hasReverseCard ? {} : null),
      querySelectorAll: () => buttons,
      addEventListener(type, callback) { listeners.set(type, callback); },
      removeEventListener(type, callback) {
        if (listeners.get(type) === callback) listeners.delete(type);
      },
    },
    isFrontSide: true,
    hasReverseCard: true,
    platform,
    putOnCD() {},
    flipToBack: () => commands.push('ans'),
    pycmd: command => commands.push(command),
    awRate: ease => commands.push(`web:${ease}`),
    buttonAnswerEase1: () => commands.push('android:1'),
    buttonAnswerEase3: () => commands.push('android:3'),
  });
  context.window = context;
  vm.runInContext(keyboard, context);
  function key(key, options = {}) {
    const event = {
      key, code: key === ' ' ? 'Space' : key, type: 'keydown',
      preventDefault() { this.prevented = true; },
      stopImmediatePropagation() { this.stopped = true; },
      ...options,
    };
    listeners.get(event.type)(event);
    return event;
  }
  function showBack() {
    context.isFrontSide = false;
    vm.runInContext(keyboard, context);
    vm.runInContext(rating, context);
  }
  return { context, commands, key, showBack, buttons, listeners };
}

test('all template scripts parse; rating controls exist only on the revealed back', () => {
  for (const code of [...scripts(front), ...scripts(back)]) new vm.Script(code);
  assert(!front.includes('data-ease='));
  assert(!front.includes('mode="mchoice"'));
  assert(back.includes('id="backwrap" class="backside"'));
  assert(back.includes('data-ease="1"'));
  assert(back.includes('data-ease="3"'));
  assert(!back.includes('setCorrectClass'));
  assert(!back.includes('activeTimeout ='));
});

test('Enter and Space reveal without rating; keyup and repeats never submit', () => {
  for (const reveal of ['Enter', ' ']) {
    const r = reviewer();
    assert(r.key(reveal).prevented);
    assert.deepEqual(r.commands, ['ans']);
    r.showBack();
    for (const options of [{ type: 'keyup' }, { repeat: true }, {}]) {
      const event = r.key(reveal, options);
      assert(event.prevented && event.stopped);
    }
    assert.deepEqual(r.commands, ['ans']);
    assert.equal(r.listeners.size, 2);
  }
});

test('rating requires an explicit key on the back and is sent once', () => {
  for (const ease of [1, 2, 3, 4]) {
    const r = reviewer();
    r.key(String(ease));
    assert.deepEqual(r.commands, []);
    r.showBack();
    r.key(String(ease), { repeat: true });
    r.key(String(ease), { type: 'keyup' });
    assert.deepEqual(r.commands, []);
    r.key(String(ease));
    r.key(String(ease));
    assert.deepEqual(r.commands, [`ease${ease}`]);
  }
});

test('Remember and Forgot buttons send Good and Again on supported platforms', () => {
  for (const platform of ['desk', 'android', 'ankiweb']) {
    for (const ease of [1, 3]) {
      const r = reviewer(platform);
      r.showBack();
      r.buttons.find(button => Number(button.dataset.ease) === ease).click();
      const prefix = { desk: 'ease', android: 'android:', ankiweb: 'web:' }[platform];
      assert.deepEqual(r.commands, [`${prefix}${ease}`]);
    }
  }
});

test('cooldown suppresses actions while still blocking native Enter behavior', () => {
  const r = reviewer();
  r.context.ongcd = true;
  assert(r.key('Enter').prevented);
  assert.deepEqual(r.commands, []);
});

test('focused recall controls support Enter but held Enter remains blocked', () => {
  const r = reviewer();
  r.showBack();
  r.context.document.activeElement.matches = selector => selector.includes('.reverse-rating button');
  assert(!r.key('Enter').prevented);
  assert(r.key('Enter', { repeat: true }).prevented);
  assert.deepEqual(r.commands, []);
});

test('listener leaves other card types and modified shortcuts alone', () => {
  const r = reviewer();
  assert(!r.key('Enter', { ctrlKey: true }).prevented);
  r.context.hasReverseCard = false;
  assert(!r.key('Enter').prevented);
  assert.deepEqual(r.commands, []);
});
