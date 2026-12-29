#!/usr/bin/env node
'use strict';

const fs = require('fs');
const vm = require('vm');
const path = require('path');
const assert = require('assert');

const ROOT = path.resolve(__dirname, '..');

function readText(relPath) {
  const full = path.join(ROOT, relPath);
  assert(fs.existsSync(full), `필수 파일 누락: ${relPath}`);
  return fs.readFileSync(full, 'utf8');
}

console.log('=== [CI] 공동 여행 플래너(travel-planner) 빌드 및 무결성 검증 시작 ===');

// 1. 필수 파일 및 appsscript.json 매니페스트 검증
const manifest = JSON.parse(readText('appsscript.json'));
assert.strictEqual(manifest.runtimeVersion, 'V8', 'runtimeVersion은 V8이어야 합니다.');
assert(manifest.webapp && manifest.webapp.executeAs === 'USER_ACCESSING', 'webapp.executeAs는 USER_ACCESSING을 유지해야 합니다.');
assert(Array.isArray(manifest.oauthScopes), 'oauthScopes 배열이 필요합니다.');
assert(manifest.oauthScopes.includes('https://www.googleapis.com/auth/spreadsheets'), 'spreadsheets 스코프가 누락되었습니다.');
assert(manifest.oauthScopes.includes('https://www.googleapis.com/auth/userinfo.email'), 'userinfo.email 스코프가 누락되었습니다.');
console.log('[PASS] 1. appsscript.json 매니페스트 및 권한 스코프 검증');

// 2. Code.js / SeedData.js / Script.html JavaScript 구문 검증
const codeSrc = readText('Code.js');
const seedSrc = readText('SeedData.js');
const indexHtml = readText('Index.html');
const stylesHtml = readText('Styles.html');
const scriptHtml = readText('Script.html');

new vm.Script(codeSrc, { filename: 'Code.js' });
new vm.Script(seedSrc, { filename: 'SeedData.js' });
const scriptMatch = scriptHtml.match(/^<script>([\s\S]*)<\/script>\s*$/i);
assert(scriptMatch, 'Script.html은 <script>...</script>로 감싸져 있어야 합니다.');
new vm.Script(scriptMatch[1], { filename: 'Script.html' });
console.log('[PASS] 2. Code.js, SeedData.js, Script.html JavaScript 구문 검증');

// 3. Index.html 필수 진입점 및 구조 검증
assert(indexHtml.includes("include('Styles')"), "Index.html에 Styles include가 누락되었습니다.");
assert(indexHtml.includes("include('Script')"), "Index.html에 Script include가 누락되었습니다.");
assert(indexHtml.includes('bootJson'), 'Index.html에 bootJson 전달 구문이 누락되었습니다.');
console.log('[PASS] 3. Index.html 템플릿 구조 검증');

// 4. Styles.html CSS 중괄호 및 변수 검증
const styleMatch = stylesHtml.match(/^<style>([\s\S]*)<\/style>\s*$/i);
assert(styleMatch, 'Styles.html은 <style>...</style>로 감싸져 있어야 합니다.');
const cssBody = styleMatch[1];
const openBraces = (cssBody.match(/\{/g) || []).length;
const closeBraces = (cssBody.match(/\}/g) || []).length;
assert.strictEqual(openBraces, closeBraces, `CSS 중괄호 불일치: {=${openBraces}, }=${closeBraces}`);
const definedVars = new Set([...cssBody.matchAll(/(--[a-z0-9-]+)\s*:/gi)].map(m => m[1]));
const usedVars = new Set([...cssBody.matchAll(/var\((--[a-z0-9-]+)\)/gi)].map(m => m[1]));
const undefinedVars = [...usedVars].filter(v => !definedVars.has(v));
assert.strictEqual(undefinedVars.length, 0, '정의되지 않은 CSS 변수: ' + undefinedVars.join(', '));
console.log(`[PASS] 4. Styles.html CSS 구문 및 변수 검증 (${openBraces}개 블록, ${definedVars.size}개 토큰)`);

// 5. 인증 토큰 및 개인정보 하드코딩 차단 검사
const trackedFiles = ['Code.js', 'SeedData.js', 'Index.html', 'Styles.html', 'Script.html', 'appsscript.json'];
trackedFiles.forEach(file => {
  const txt = readText(file);
  assert(!/refresh_token\s*["']?\s*[:=]\s*["'][A-Za-z0-9_\-/]{10,}/i.test(txt), `${file}에 refresh_token으로 의심되는 값이 있습니다.`);
  assert(!/access_token\s*["']?\s*[:=]\s*["']ya29\./i.test(txt), `${file}에 Google access_token이 포함되어 있습니다.`);
  assert(!/OWNER_EMAIL\s*:\s*['"][^'"]+@[^'"]+['"]/.test(txt), `${file}에 개인 OWNER_EMAIL이 하드코딩되어 있습니다.`);
  assert(!/Booking\.com\s*#\d+/i.test(txt), `${file}에 실제 예약번호가 포함되어 있습니다.`);
});
console.log('[PASS] 5. 인증 토큰·이메일·예약번호 하드코딩 차단 검증');

// 6. SeedData.js 및 Code.js 인증 로직 기본 단위 테스트
let activeEmail = 'unauthorized@example.com';
const mockProps = {
  ALLOWED_USERS_JSON: JSON.stringify([
    { email: 'admin@example.com', name: '관리자', role: 'admin', active: true, addedAt: '2026-01-01T00:00:00Z' }
  ])
};
const sandbox = {
  console, Date, Math, Number, String, Boolean, Array, Object, JSON, Error, RegExp, encodeURIComponent, isFinite,
  Session: { getActiveUser: () => ({ getEmail: () => activeEmail }) },
  PropertiesService: {
    getScriptProperties: () => ({
      getProperty: k => mockProps[k] || null,
      setProperty: (k, v) => { mockProps[k] = String(v); }
    })
  },
  CacheService: { getScriptCache: () => ({ get: () => null, put: () => {}, remove: () => {} }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Utilities: {
    getUuid: () => '11111111-0000-4000-8000-000000000000',
    formatDate: () => '2026-12-29'
  }
};
vm.createContext(sandbox);
vm.runInContext(codeSrc, sandbox);
vm.runInContext(seedSrc, sandbox);

// 6-1. 개인 시드 제거 상태 및 스위스 교통권 비교표 무결성 확인
assert.strictEqual(sandbox.getInitialHoneymoonSeed_(), null, '개인 여행 시드는 null이어야 합니다.');
const swiss = sandbox.getSwissPassComparisonTable_();
assert(swiss && Array.isArray(swiss.rows) && swiss.rows.length > 0, '스위스 비교표 데이터가 올바르지 않습니다.');

// 6-2. 허용/비허용 계정 권한 검증
const denied = sandbox.authorizeActiveUser_();
assert.strictEqual(denied.authorized, false, '미허용 계정은 차단되어야 합니다.');
activeEmail = 'admin@example.com';
const allowed = sandbox.authorizeActiveUser_();
assert.strictEqual(allowed.authorized, true, '허용된 관리자 계정은 통과해야 합니다.');
assert.strictEqual(allowed.user.role, 'admin');

console.log('[PASS] 6. 정적 참조 데이터 및 서버 인증 로직 단위 테스트 통과');
console.log('=== [CI] 모든 검증을 성공적으로 통과했습니다 ===');
