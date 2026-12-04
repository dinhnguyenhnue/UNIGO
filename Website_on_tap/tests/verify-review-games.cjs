// Run: node tests/verify-review-games.cjs
// The browser is offline: local assets are fulfilled from disk and all external
// requests (including Google Sheets) are intercepted. No test hook is shipped.
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');
let playwright;
try { playwright = require('playwright'); } catch {
  playwright = require(process.env.PLAYWRIGHT_MODULE || path.join(require('node:os').homedir(), '.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/playwright'));
}
const root = path.resolve(__dirname, '..');
const origin = 'https://unigo.test';
const output = process.env.UNIGO_TEST_ARTIFACTS || fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'unigo-review-'));
fs.mkdirSync(output, { recursive: true });
const results = [];
const check = (name, data = {}) => { results.push({ name, ...data }); console.log('PASS', name, JSON.stringify(data)); };
const digest = s => crypto.createHash('sha256').update(s).digest('hex');
const constant = (source, name) => {
  const line = source.split(/\r?\n/).find(l => new RegExp('\\bconst\\s+' + name + '\\s*=').test(l));
  assert.ok(line, 'Missing protected constant: ' + name);
  return line.trim();
};
function verifyProtectedData() {
  const protectedNames = {
    'on-tap-tin-hoc-hk1.html': ['D', 'DEFAULT_ROSTERS', 'WEBHOOK_KEY', 'DEFAULT_WEBHOOK_URL', 'HK1_HIST_KEY'],
    'index.html': ['DEFAULT_STUDENT_ROSTERS', 'OFFICIAL_EXAM_BANK_BY_GRADE', 'QUESTION_BANK_BY_GRADE', 'SGK_ALIGNMENT_ROWS', 'WEBHOOK_KEY', 'DEFAULT_WEBHOOK_URL']
  };
  for (const [file, names] of Object.entries(protectedNames)) {
    const baseline = execFileSync('git', ['show', 'HEAD:Website_on_tap/GK1/' + file], { cwd: root, encoding: 'utf8', maxBuffer: 8 * 1024 * 1024 });
    const current = fs.readFileSync(path.join(root, 'GK1', file), 'utf8');
    for (const name of names) {
      const hash = digest(constant(baseline, name));
      assert.equal(digest(constant(current, name)), hash, name + ' changed');
      check(file + ': preserved ' + name, { sha256: hash });
    }
  }
  assert.deepEqual(fs.readFileSync(path.join(root, 'GK1/index.html')), fs.readFileSync(path.join(root, 'GK1/trang_n_t_p_tin_h_c_unigo.html')));
  check('Main page mirror is byte-identical');
}
function instrument(html) {
  const hook = `window.__reviewTest={D,GT,home,advLevels,advPlay,P,stationList,save,getHk1History,
    identity:()=>({lop,curClass,curStudent,idLocked}),progress:()=>P()};\n`;
  assert.ok(html.includes('home();\n})();') || html.includes('home();\r\n})();'), 'Expected module closure');
  html = html.replace(/home\(\);\r?\n\}\)\(\);/, hook + 'home();\n})();');
  html = html.replace('s.ans=(q,ok,stay)=>', 'window.__activeGame=s;s.ans=(q,ok,stay)=>');
  return html;
}
async function makeContext(browser, options = {}) {
  const context = await browser.newContext({ viewport: { width: 1280, height: 900 }, serviceWorkers: 'block', ...options });
  const blocked = [];
  await context.route('**/*', async route => {
    const request = route.request();
    const url = new URL(request.url());
    if (url.origin !== origin) {
      blocked.push({ url: url.origin + url.pathname, method: request.method() });
      // A successful mocked reply keeps test submissions local without network.
      return route.fulfill({ status: 200, contentType: 'application/json', body: '{"ok":true}', headers: { 'access-control-allow-origin': '*' } });
    }
    const filename = path.resolve(root, '.' + decodeURIComponent(url.pathname));
    if (!filename.startsWith(root + path.sep) || !fs.existsSync(filename)) return route.fulfill({ status: 404, body: 'Not found' });
    let body = fs.readFileSync(filename);
    const ext = path.extname(filename);
    if (filename.endsWith('on-tap-tin-hoc-hk1.html')) body = instrument(body.toString());
    return route.fulfill({ body, contentType: ({ '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8', '.js': 'text/javascript', '.svg': 'image/svg+xml', '.png': 'image/png' })[ext] || 'application/octet-stream' });
  });
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  return { context, page, errors, blocked };
}
async function openStudent(page, grade = 3) {
  await page.goto(origin + '/GK1/on-tap-tin-hoc-hk1.html?lop=' + grade + '&cls=' + grade + 'A1&name=Ki%E1%BB%83m%20th%E1%BB%AD%20UNIGO');
  await page.waitForFunction(() => !!window.__reviewTest);
  await page.getByRole('button', {name: 'Xác nhận và vào ôn tập cuối kì'}).click();
}
async function verifyInitialRendering(browser) {
  const { context, page, errors } = await makeContext(browser);
  await openStudent(page);
  assert.ok(await page.locator('main').innerText());
  const counts = await page.evaluate(() => Object.fromEntries(Object.entries(window.__reviewTest.D).map(([g, d]) => [g, [d.q.length, d.e.length]])));
  for (let g = 1; g <= 8; g++) assert.deepEqual(counts[g], [g < 3 ? 54 : 56, 24]);
  const duplicateIds = await page.evaluate(() => [...new Set([...document.querySelectorAll('[id]')].map(e => e.id))].filter(id => document.querySelectorAll('[id="' + id + '"]').length > 1));
  assert.deepEqual(duplicateIds, []);
  assert.deepEqual(errors, []);
  check('Eight question banks, initial DOM and JavaScript', { counts });
  await page.screenshot({ path: path.join(output, 'review-home-desktop.png'), fullPage: true });
  await context.close();
}
async function gameSnapshot(page) {
  return page.evaluate(() => {
    const s = window.__activeGame;
    return { ok: s.ok.size, wrong: s.w, xp: s.xp, remaining: s.pool.length, n: s.n, won: !!s.won };
  });
}
async function answerInline(page, correct, duplicate = false) {
  const data = await page.evaluate(correct => {
    const h = document.querySelector('.gm-q h2');
    const t = window.__reviewTest;
    const q = t.D[t.identity().lop].q.find(q => q.s === h.textContent);
    if (!q) throw new Error('Rendered question not in protected bank');
    return { questionId: q.i, answer: q.o[correct ? q.a : (q.a + 1) % q.o.length] };
  }, correct);
  const button = page.locator('.gm-q .opt').filter({ has: page.getByText(data.answer, { exact: true }) });
  if (duplicate) await button.evaluate(b => { b.click(); b.click(); });
  else await button.click();
  return data;
}
async function nextInline(page) {
  await page.waitForFunction(() => {
    const b = document.querySelector('.gm-q .fb button');
    return b && !b.disabled;
  });
  await page.locator('.gm-q .fb button').first().click();
}
async function verifyAnimalGame(browser, label, animal, mobile) {
  const viewport=mobile?{width:390,height:844}:{width:1280,height:900};
  const {context,page,errors,blocked}=await makeContext(browser,{viewport,isMobile:mobile,hasTouch:mobile});
  await openStudent(page);
  const homeButton=page.locator('.mode').filter({has:page.getByText(label,{exact:true})});
  await (mobile?homeButton.tap():homeButton.click());
  const levels=page.getByRole('button',{name:/^Vào màn \d+:/});
  const total=(await levels.count());
  assert.ok(total>1);
  assert.equal(await page.locator('.path .btn:disabled').count(),0,'Every level is playable before earning stars');
  await levels.last().click();
  assert.equal(await page.evaluate(()=>window.__activeGame.i),total-1);
  const stage=page.locator('.gm-animal-stage');
  const target=n=>page.getByRole('button',{name:animal+' số '+n,exact:true});
  const lastAnimal=(await gameSnapshot(page)).n;
  const marker=target(1),start=await marker.getAttribute('style');
  await page.waitForFunction(st=>document.querySelector('.gm-target[data-animal="1"]').getAttribute('style')!==st,start);
  if(process.env.UNIGO_TEST_ARTIFACTS)await stage.screenshot({path:path.join(output,mobile?'animal-cow-board.png':'animal-fish-board.png')});
  await stage.scrollIntoViewIfNeeded();
  const movingBox=await marker.boundingBox();
  assert.ok(movingBox);
  const touchX=movingBox.x+movingBox.width/2,touchY=movingBox.y+movingBox.height/2;
  await (mobile?page.touchscreen.tap(touchX,touchY):page.mouse.click(touchX,touchY));
  assert.equal(await page.locator('.gm-q .chip').innerText(),animal+' số 1');
  await page.getByRole('button',{name:'Chọn con khác',exact:true}).click();
  const pause=page.getByRole('button',{name:'Dừng chuyển động',exact:true});
  await pause.click();
  const frozen=await marker.getAttribute('style');
  await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve))));
  assert.equal(await marker.getAttribute('style'),frozen);
  const selectZone=page.getByRole('combobox',{name:/Chọn khu/});
  if(lastAnimal>4)await selectZone.selectOption(String(Math.floor((lastAnimal-1)/4)));
  const last=target(lastAnimal);
  const lastBox=await last.boundingBox();
  assert.ok(lastBox.width>=44&&lastBox.height>=44,'Animal remains a full size tap target');
  await (mobile?last.tap():last.click());
  assert.match(await page.locator('.gm-q .chip').innerText(),new RegExp(String(lastAnimal)+'$'));
  const original=await page.locator('.gm-q h2').innerText();
  await page.getByRole('button',{name:'Bật chuyển động',exact:true}).click();
  const wrong=await answerInline(page,false,true);
  assert.equal((await gameSnapshot(page)).wrong,1);
  assert.equal((await gameSnapshot(page)).ok,0);
  const actor=page.locator('.gm-actor'),rope=page.locator('.gm-line');
  assert.equal(await actor.getAttribute('visibility'),'visible');
  const firstLine=await rope.getAttribute('d');
  const bubble=page.locator('.gm-escape-bubble');
  await bubble.waitFor();
  assert.equal(await bubble.innerText(),'Hehe, hụt rồi!');
  assert.notEqual(await rope.getAttribute('d'),firstLine,'The line recoils when the animal escapes');
  if(process.env.UNIGO_TEST_ARTIFACTS)await stage.screenshot({path:path.join(output,mobile?'animal-cow-escape.png':'animal-fish-escape.png')});
  await page.waitForFunction(()=>document.querySelector('.gm-actor').getAttribute('visibility')==='hidden');
  assert.equal(await page.locator('.gm-actor').getAttribute('visibility'),'hidden');
  assert.equal(await last.isVisible(),true,'A wrong answer leaves the same animal in the field');
  assert.match(await page.locator('.gm-scene-caption strong').innerText(),/^0\//);
  await page.getByRole('button',{name:/^Thử lại/}).click();
  assert.equal(await page.locator('.gm-q h2').innerText(),original);
  await actor.evaluate(node=>{
    window.__pullPositions=[];
    new MutationObserver(()=>{
      if(node.getAttribute('visibility')==='visible'){
        const x=node.getAttribute('transform')?.match(/translate\(([-.\d]+)/)?.[1];
        if(x!==undefined)window.__pullPositions.push(Number(x));
      }
    }).observe(node,{attributes:true,attributeFilter:['transform']});
  });
  const right=await answerInline(page,true,true);
  assert.equal(right.questionId,wrong.questionId);
  assert.equal((await gameSnapshot(page)).xp,5);
  assert.equal(await actor.getAttribute('visibility'),'visible','Correct answer shows the chosen animal being pulled');
  const pulledFrom=await actor.getAttribute('transform'),line=await rope.getAttribute('d');
  await page.waitForFunction(({a,d})=>document.querySelector('.gm-actor').getAttribute('transform')!==a&&document.querySelector('.gm-line').getAttribute('d')!==d,
    {a:pulledFrom,d:line});
  await nextInline(page);
  const positions=await page.evaluate(()=>window.__pullPositions);
  assert.ok(positions.some((x,i)=>i>0&&x>positions[i-1]+.15),'The animal resists before being reeled in');
  assert.ok(positions.some((x,i)=>i>0&&x<positions[i-1]-.15),'The player pulls the animal back');
  assert.equal(await last.count(),0,'Captured animal is no longer offered');
  assert.match(await page.locator('.gm-scene-caption strong').innerText(),/^1\//);
  await page.getByRole('button',{name:'Dừng chuyển động',exact:true}).click();
  const visited=new Set([right.questionId]);
  for(let n=1;n<lastAnimal;n++){
    if(lastAnimal>4)await selectZone.selectOption(String(Math.floor((n-1)/4)));
    const button=target(n);
    await (mobile?button.tap():button.click());
    const {questionId}=await answerInline(page,true,true);
    assert.ok(!visited.has(questionId),'Each animal has its own question');
    visited.add(questionId);
    await nextInline(page);
  }
  await page.waitForSelector('.adv-win');
  const history=await page.evaluate(()=>window.__reviewTest.getHk1History());
  assert.equal(history.length,1);
  assert.equal(history[0].correctCount,lastAnimal-1);
  assert.equal(history[0].totalQuestions,lastAnimal);
  assert.equal(blocked.filter(request=>request.method==='POST').length,1);
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  assert.deepEqual(errors,[]);
  check(label+': direct entry, highest level first, fixed questions, struggle, escape, retry and capture',
    {levels:total,questions:visited.size,viewport:viewport.width,mockedExternalRequests:blocked.length});
  await context.close();
}
async function answerPopup(page, correct, double=false){
  const q=await page.evaluate(()=>{
    const question=document.querySelector('.adv-dlg h2').textContent;
    const t=window.__reviewTest;
    return t.D[t.identity().lop].q.find(q=>q.s===question);
  });
  assert.ok(q,'The popup uses a question from the correct grade');
  const option=page.getByRole('dialog').locator('.opt').filter({
    has:page.getByText(q.o[correct?q.a:(q.a+1)%q.o.length],{exact:true})
  });
  if(double)await option.evaluate(button=>{button.click();button.click()});
  else await option.click();
  return q.i;
}
async function verifyCheckpointGame(browser, game, label, mobile) {
  const viewport=mobile?{width:390,height:844}:{width:1280,height:900};
  const { context, page, errors, blocked } = await makeContext(browser, { viewport,isMobile:mobile,hasTouch:mobile,reducedMotion:'reduce' });
  await openStudent(page);
  await page.getByRole('button',{name:/Phiêu lưu qua màn/}).click();
  await page.getByRole('combobox',{name:'Chọn trò chơi cho màn 1',exact:true}).selectOption(String(game));
  await page.getByRole('button',{name:/^Vào màn 1:/}).click();
  const trigger=game===0?page.getByRole('button',{name:/Đi tới trạm gần nhất/}):page.locator('.gm-waypoint');
  const actor=game===0?page.locator('.adv-hero'):page.locator('.gm-actor');
  const position=()=>actor.getAttribute(game===0?'style':'transform');
  const modal=page.getByRole('dialog'),confirm=()=>modal.locator('.fb button').click();
  const start=async()=>{await (mobile?trigger.tap():trigger.click());await modal.waitFor()};
  const initial = await gameSnapshot(page);
  const startPosition=await position();
  await start();
  assert.equal(await page.evaluate(()=>document.querySelector('main').inert),true);
  assert.equal(await modal.getAttribute('aria-modal'),'true');
  const first=await answerPopup(page,true,true);await confirm();
  assert.equal((await gameSnapshot(page)).ok,1);
  const checkpoint=await position();assert.notEqual(checkpoint,startPosition);

  await start();
  const atQuestion=await position();
  const wrong=await answerPopup(page,false,true);await confirm();
  const scoreboard=await gameSnapshot(page);
  assert.equal(scoreboard.ok,1);assert.equal(scoreboard.wrong,1);assert.equal(scoreboard.xp,10);
  if(game===0)assert.notEqual(await position(),atQuestion,'ROBO retreats from the blocked station');
  else assert.equal(await position(),checkpoint);
  const stopped=await position();
  const panel=page.locator('.gm-obstacle'),streak=panel.locator('.gm-streak');
  assert.equal(await panel.isVisible(),true);
  assert.equal(await streak.getAttribute('data-streak'),'0');
  if(game===0){
    assert.equal(await page.locator('.adv-foe').isVisible(),true);
    assert.equal(await page.locator('.t.sd').count(),1);
    assert.equal(await trigger.isDisabled(),true);
  }else{
    assert.equal(await stageObstacle().getAttribute('visibility'),'visible');
    assert.equal(await trigger.isVisible(),false);
    const premature=page.locator('.gm-route-result');
    assert.equal(await premature.isVisible(),false);
    await premature.evaluate(button=>button.click());
    assert.deepEqual(await gameSnapshot(page),scoreboard,'Results cannot bypass the challenge');
  }
  if(process.env.UNIGO_TEST_ARTIFACTS)await page.screenshot({path:path.join(output,'checkpoint-'+game+'-blocked.png')});
  const challenge=()=>page.getByRole('button',{name:'Trả lời thử thách',exact:true}).click();
  const answerChallenge=async(correct,expected)=>{
    await answerPopup(page,correct,true);
    assert.equal(await streak.getAttribute('data-streak'),String(expected));
    assert.deepEqual(await gameSnapshot(page),scoreboard,'Challenge answers never alter the main round');
    assert.equal(await position(),stopped,'ROBO stays put until the challenge is cleared');
    await confirm();
  };
  await challenge();
  if(process.env.UNIGO_TEST_ARTIFACTS)await page.screenshot({path:path.join(output,'checkpoint-'+game+'-popup.png')});
  assert.notEqual(await modal.locator('h2').innerText(),await page.evaluate(id=>window.__reviewTest.D[3].q.find(q=>q.i===id).s,wrong));
  await answerChallenge(true,1);
  assert.equal(await panel.isVisible(),true,'One correct answer does not unlock the path');
  await page.keyboard.press('Escape');
  assert.equal(await modal.count(),0);
  assert.equal(await streak.getAttribute('data-streak'),'1');
  await challenge();
  await answerChallenge(false,0);
  await answerChallenge(true,1);
  assert.equal(await panel.isVisible(),true);
  await answerChallenge(true,2);
  assert.equal(await panel.isVisible(),false);
  assert.equal(await page.evaluate(()=>document.querySelector('main').inert),false);
  if(game===0)assert.equal(await page.locator('.adv-foe').isVisible(),false);
  else assert.equal(await stageObstacle().getAttribute('visibility'),'hidden');
  const visited=new Set([first]);
  for(let i=1;i<initial.n;i++){
    await start();const id=await answerPopup(page,true);visited.add(id);await confirm();
  }
  assert.ok(visited.has(wrong),'The missed checkpoint question remains in the round');
  assert.equal(visited.size,initial.n);
  const finish=game===0?page.getByRole('button',{name:/Đi tới kho báu/}):page.getByRole('button',{name:'Xem kết quả',exact:true});
  await finish.click();await page.locator('.adv-win').waitFor();
  const history=await page.evaluate(()=>window.__reviewTest.getHk1History());
  assert.equal(history.length,1);assert.equal(history[0].correctCount,initial.n-1);
  assert.equal(history[0].totalQuestions,initial.n);
  assert.equal(blocked.filter(req=>req.method==='POST').length,1);
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  assert.deepEqual(errors,[]);
  check(label+': popups, obstacle, two consecutive correct answers and completion',{viewport:viewport.width,questions:initial.n});
  await context.close();
  function stageObstacle(){return page.locator('.gm-route-foe')}
}
async function verifyEntryAndMotion(browser) {
  const {context,page,errors} = await makeContext(browser);
  await page.goto(origin + '/GK1/index.html');
  await page.locator('#student-class-select').selectOption('1A1');
  assert.equal(await page.getByRole('radio',{name:'Giữa kì 1'}).isDisabled(),true);
  await page.locator('#student-entry-more summary').click();
  await page.locator('#player-name-input').fill('Học sinh kiểm thử');
  await page.getByRole('button',{name:'Bắt đầu',exact:true}).click();
  await page.waitForURL('**/on-tap-tin-hoc-hk1.html?period=CK1&lop=1');
  await page.getByRole('heading',{name:'Chọn phần chơi'}).waitFor();
  assert.equal(await page.locator('#hk1-student-select').count(),0);
  assert.equal(new URL(page.url()).searchParams.get('name'),null);
  await page.reload();
  await page.getByRole('button', {name:'Phiêu lưu qua màn',exact:false}).click();
  assert.equal(await page.locator('.path .btn:disabled').count(),0);
  await page.getByRole('combobox', {name:'Chọn trò chơi cho màn 1',exact:true}).selectOption('2');
  await page.getByRole('button', {name:/^Vào màn 1:/}).click();
  assert.match(await page.locator('h1').innerText(),/Leo núi/);
  const before=await page.locator('.gm-actor').getAttribute('transform');
  await page.getByRole('button',{name:'Mỏm đá 1',exact:true}).click();
  await answerPopup(page,true);
  await page.getByRole('button',{name:'Bám mỏm đá',exact:true}).click();
  assert.equal(await page.locator('.gm-waypoint').isDisabled(),true);
  await page.waitForFunction(initial=>document.querySelector('.gm-actor').getAttribute('transform')!==initial,before);
  await page.getByRole('button',{name:'Mỏm đá 2',exact:true}).waitFor();
  await page.getByRole('button',{name:'← Các màn'}).click();
  await page.getByRole('button',{name:'← Chọn phần khác'}).click();
  await page.getByRole('button',{name:'Đổi học sinh'}).click();
  assert.equal(await page.locator('#hk1-student-custom').inputValue(),'');
  await page.locator('#hk1-student-custom').fill('Học sinh kiểm thử khác');
  await page.getByRole('button', {name:'Xác nhận và vào ôn tập cuối kì'}).click();
  assert.equal(await page.evaluate(()=>window.__reviewTest.P().xp),0);
  await page.getByRole('link',{name:'Đổi đợt ôn tập'}).click();
  await page.waitForURL('**/index.html?grade=1');
  assert.match(await page.locator('#student-class-select').inputValue(),/^1/);
  assert.deepEqual(errors,[]);
  check('Separate GK1 and CK1, identity transfer, refresh, profile separation, all adventure levels open');
  await context.close();
}
async function verifyMidtermEntry(browser,mobile) {
  const width=mobile?390:1280,height=mobile?844:900;
  const {context,page,errors}=await makeContext(browser,{viewport:{width,height},hasTouch:mobile,isMobile:mobile});
  if(!mobile)await context.addInitScript(()=>{
    localStorage.setItem('UNIGO_CLASS_CODE_CFG_V2',JSON.stringify({enabled:true,code:'GK1TEST'}));
  });
  await page.goto(origin+'/GK1/index.html');
  const start=page.getByRole('button',{name:'Bắt đầu',exact:true});
  const box=await start.boundingBox();
  assert.ok(box && box.y+box.height<=height,'Start button fits without scrolling');
  if(process.env.UNIGO_TEST_ARTIFACTS)await page.screenshot({path:path.join(output,mobile?'entry-mobile.png':'entry-desktop.png')});
  assert.equal(await page.locator('#section-step-4').isVisible(),false);
  await start.click();
  assert.equal(await page.locator('#student-entry-error').isVisible(),true);
  await page.locator('#student-class-select').selectOption('6A1');
  await page.locator('#student-fallback-select').selectOption({index:1});
  await page.getByRole('radio',{name:'Giữa kì 1'}).check();
  if(!mobile){
    await start.click();
    assert.match(await page.locator('#student-entry-error').innerText(),/mã xác nhận lớp/);
    await page.locator('#section-step-1').getByLabel('Mã xác nhận lớp').fill('gk1test');
  }
  await start.click();
  await page.getByRole('heading',{name:'Ôn tập giữa học kì 1'}).waitFor();
  assert.equal(await page.locator('#section-step-1').isVisible(),false);
  assert.equal(await page.locator('#stage-cards-container, #lesson-subfilter-bar, #exam-quick-options').count(),0);
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  await page.getByRole('button',{name:/Ôn bằng trò chơi/}).click();
  await page.locator('#screen-quiz.active').waitFor();
  assert.match(await page.locator('#quiz-period-badge').innerText(),/GK1/);
  await page.locator('#btn-top-home').click();
  await page.getByRole('button',{name:/Luyện đề/}).click();
  await page.locator('#screen-exam.active').waitFor();
  assert.match(await page.locator('#exam-cur-student-info').innerText(),/GK1/);
  assert.deepEqual(errors,[]);
  check(mobile?'Mobile entry fits the viewport, opens GK1 menu and starts play/exam':'Desktop entry opens GK1 menu and starts play/exam');
  await context.close();
}
async function verifyMatch(browser,mobile) {
  const {page,context,errors}=await makeContext(browser,mobile?{viewport:{width:390,height:844},isMobile:true,hasTouch:true,reducedMotion:'reduce'}:{});
  await openStudent(page);
  await page.evaluate(()=>window.__reviewTest.advPlay(0,5));
  const question=page.locator('.match-question').first();
  const qText=(await question.locator('span').nth(1).innerText()).trim();
  const answerText=await page.evaluate(text=>{const q=window.__reviewTest.D[3].q.find(q=>q.s===text);return q.o[q.a]},qText);
  const answer=page.locator('.match-answer').filter({has:page.getByText(answerText,{exact:true})});
  const wrong=page.locator('.match-answer').filter({hasNot:page.getByText(answerText,{exact:true})}).first();
  await question.click();
  await wrong.click();
  assert.match(await page.locator('.match-status').innerText(),/Chưa khớp/);
  assert.equal((await gameSnapshot(page)).ok,0);
  await question.scrollIntoViewIfNeeded();
  const from=await question.locator('.match-port').boundingBox(),to=await answer.boundingBox();
  if(mobile){
    const client=await context.newCDPSession(page);
    const x=from.x+from.width/2,y=from.y+from.height/2;
    await client.send('Input.dispatchTouchEvent',{type:'touchStart',touchPoints:[{x,y}]});
    for(let i=1;i<=12;i++){
      await client.send('Input.dispatchTouchEvent',{type:'touchMove',touchPoints:[{x:x+(to.x+to.width/2-x)*i/12,y:y+(to.y+to.height/2-y)*i/12}]});
    }
    assert.equal(await page.locator('.match-wire.preview').count(),1);
    await client.send('Input.dispatchTouchEvent',{type:'touchEnd',touchPoints:[]});
  }else{
    await page.mouse.move(from.x+from.width/2,from.y+from.height/2);
    await page.mouse.down();
    await page.mouse.move(to.x+to.width/2,to.y+Math.min(26,to.height/2),{steps:13});
    assert.equal(await page.locator('.match-wire.preview').count(),1);
    await page.mouse.up();
  }
  assert.equal((await gameSnapshot(page)).ok,1);
  assert.equal(await page.locator('.match-wire').count(),1);
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  assert.deepEqual(errors,[]);
  await page.screenshot({path:path.join(output,mobile?'ghep-cot-mobile.png':'ghep-cot.png')});
  check(mobile?'Touch drag matching, reduced motion, no horizontal overflow':'Desktop drag matching and wrong feedback');
  await context.close();
}
async function verifyStudyModes(browser) {
  const {page,context,errors}=await makeContext(browser,{reducedMotion:'reduce'});
  await context.addInitScript(()=>{
    localStorage.setItem('UNIGO_CLASS_CODE_CFG_V2',JSON.stringify({enabled:true,code:'TESTCK'}));
  });
  await page.goto(origin+'/GK1/on-tap-tin-hoc-hk1.html?lop=3');
  await page.locator('#hk1-student-custom').fill('Học sinh kiểm thử');
  const submit=page.getByRole('button',{name:'Xác nhận và vào ôn tập cuối kì'});
  await submit.click();
  assert.equal(await page.locator('#hk1-id-error').isVisible(),true);
  await page.getByLabel('Mã xác nhận lớp').fill('testck');
  await submit.click();
  await page.getByRole('button',{name:'Giao diện: Sáng'}).click();
  assert.equal(await page.locator('html').getAttribute('data-theme'),'dark');
  await page.getByRole('button',{name:/Thi thử cuối kì/}).click();
  assert.match(await page.locator('#hk1-timer').innerText(),/00:/);
  await page.locator('.opts .opt').first().click();
  assert.equal(await page.locator('.fb').isVisible(),true);
  await page.getByRole('button',{name:'Thoát',exact:true}).click();
  await page.getByRole('button',{name:/Tự luận/}).click();
  await page.getByRole('button',{name:'Xem đáp án mẫu'}).click();
  await page.getByRole('button',{name:'Em làm đúng hoàn toàn'}).click();
  await page.goto(origin+'/GK1/index.html');
  await page.locator('#btn-teacher-view').click();
  await page.locator('#input-teacher-pin').fill('2026');
  await page.locator('#btn-submit-teacher-pin').click();
  assert.equal(await page.locator('#dashboard-modal').isVisible(),true);
  assert.deepEqual(errors,[]);
  check('Class code, dark theme, quiz, essay and teacher dashboard');
  await context.close();
}
async function main() {
  verifyProtectedData();
  const browser = await playwright.chromium.launch({ headless: true, channel: 'chrome' });
  try {
    await verifyInitialRendering(browser);
    await verifyEntryAndMotion(browser);
    await verifyMidtermEntry(browser,false);
    await verifyMidtermEntry(browser,true);
    await verifyCheckpointGame(browser,0,'Kho báu',false);
    await verifyCheckpointGame(browser,2,'Leo núi',false);
    await verifyCheckpointGame(browser,3,'Đua thuyền',true);
    await verifyAnimalGame(browser,'Câu cá','Cá',false);
    await verifyAnimalGame(browser,'Kéo bò','Bò',true);
    await verifyMatch(browser,false);
    await verifyMatch(browser,true);
    await verifyStudyModes(browser);
  } finally {
    await browser.close();
    fs.writeFileSync(path.join(output, 'review-games-results.json'), JSON.stringify(results, null, 2));
    console.log('Test artifacts:', output);
  }
}
main().catch(e => { console.error(e); process.exitCode = 1; });
