import test from 'node:test';
import assert from 'node:assert/strict';
import {
  AUTH_REQUIRED_MESSAGE,
  forwardWebhookPost,
  testAppsScriptWebhook,
  validateAppsScriptWebhookUrl,
} from './webhookProxy';

test('validateAppsScriptWebhookUrl allows only HTTPS script.google.com /macros/s/.../exec URLs and blocks SSRF targets', () => {
  const valid = validateAppsScriptWebhookUrl(
    '[https://script.google.com/macros/s/AKfycbzTEST_123/dev](https://script.google.com/macros/s/AKfycbzTEST_123/dev)'
  );
  assert.equal(valid.ok, true);
  if (valid.ok) {
    assert.equal(
      valid.url,
      'https://script.google.com/macros/s/AKfycbzTEST_123/exec'
    );
  }

  const blockedHosts = [
    'http://script.google.com/macros/s/ABC/exec',
    'https://localhost/macros/s/ABC/exec',
    'https://127.0.0.1/macros/s/ABC/exec',
    'https://169.254.169.254/latest/meta-data/',
    'https://evil.example.com/macros/s/ABC/exec',
    'https://user:pass@script.google.com/macros/s/ABC/exec',
    'https://script.google.com/home',
  ];

  for (const bad of blockedHosts) {
    const res = validateAppsScriptWebhookUrl(bad);
    assert.equal(res.ok, false, `Expected ${bad} to be rejected`);
  }
});

test('forwardWebhookPost detects Google Sign-In redirect and reports authRequired instead of false success', async () => {
  const mockFetch = (async () =>
    new Response(null, {
      status: 302,
      headers: {
        location: 'https://accounts.google.com/v3/signin/identifier?continue=...',
      },
    })) as unknown as typeof fetch;

  const res = await forwardWebhookPost({
    rawUrl: 'https://script.google.com/macros/s/AKfycbTEST_AUTH/exec',
    target: 'NTT',
    tabName: 'NTT OUT & QUA',
    rows: [['12/1/2026', 'aanri', 'NTT-1', '00123']],
    fetchImpl: mockFetch,
  });

  assert.equal(res.ok, false);
  assert.equal(res.authRequired, true);
  assert.equal(res.httpStatus, 401);
  assert.equal(res.inserted, 0);
  assert.equal(res.message, AUTH_REQUIRED_MESSAGE);
});

test('forwardWebhookPost follows 302 from POST to GET on script.googleusercontent.com and parses real Apps Script JSON', async () => {
  const calls: Array<{ url: string; method: string; body?: unknown }> = [];
  const mockFetch = (async (url: string | URL, init?: RequestInit) => {
    const u = String(url);
    calls.push({ url: u, method: init?.method || 'GET', body: init?.body });
    if (calls.length === 1) {
      return new Response(null, {
        status: 302,
        headers: {
          location: 'https://script.googleusercontent.com/macros/echo?user_content_key=abc',
        },
      });
    }
    return new Response(
      JSON.stringify({
        status: 'success',
        inserted: 2,
        skipped: 1,
        sheet: 'NTT OUT & QUA',
        datesProcessed: 1,
      }),
      { status: 200, headers: { 'Content-Type': 'application/json' } }
    );
  }) as unknown as typeof fetch;

  const res = await forwardWebhookPost({
    rawUrl: 'https://script.google.com/macros/s/AKfycbTEST_OK/exec',
    target: 'NTT',
    tabName: 'NTT OUT & QUA',
    rows: [
      ['12/1/2026', 'aanri', 'NTT-1', "'00123"],
      ['12/1/2026', 'aanri', 'NTT-2', "'00456"],
    ],
    fetchImpl: mockFetch,
  });

  assert.equal(calls.length, 2);
  assert.equal(calls[0].method, 'POST');
  assert.equal(calls[1].method, 'GET');
  assert.equal(res.ok, true);
  assert.equal(res.authRequired, false);
  assert.equal(res.inserted, 2);
  assert.equal(res.skipped, 1);
  assert.equal(res.sheet, 'NTT OUT & QUA');
  assert.equal(res.datesProcessed, 1);
});

test('forwardWebhookPost blocks redirect to unauthorized external host and preserves skipped=N when inserted=0', async () => {
  const badRedirectFetch = (async () =>
    new Response(null, {
      status: 302,
      headers: { location: 'https://evil.example.com/steal' },
    })) as unknown as typeof fetch;

  const blocked = await forwardWebhookPost({
    rawUrl: 'https://script.google.com/macros/s/AKfycbTEST_BAD/exec',
    target: 'HIU',
    tabName: 'Update HIU',
    rows: [['12/1/2026', "'00123", 'FRM-1', "'0044", 'aanri']],
    fetchImpl: badRedirectFetch,
  });
  assert.equal(blocked.ok, false);
  assert.match(blocked.message, /diblokir/i);

  const skippedFetch = (async () =>
    new Response(
      JSON.stringify({
        status: 'success',
        inserted: 0,
        skipped: 3,
        message: 'Data user untuk tanggal tersebut sudah ada di GSheet (dilewati).',
      }),
      { status: 200 }
    )) as unknown as typeof fetch;

  const skippedRes = await forwardWebhookPost({
    rawUrl: 'https://script.google.com/macros/s/AKfycbTEST_SKIP/exec',
    target: 'NTT',
    tabName: 'NTT OUT & QUA',
    rows: [['12/1/2026', 'aanri', 'NTT-1', "'00123"]],
    fetchImpl: skippedFetch,
  });
  assert.equal(skippedRes.ok, true);
  assert.equal(skippedRes.inserted, 0);
  assert.equal(skippedRes.skipped, 3);
  assert.match(skippedRes.message, /dilewati/i);

  const onlineFetch = (async () =>
    new Response(
      JSON.stringify({ status: 'online', message: 'Webhook aktif!' }),
      { status: 200 }
    )) as unknown as typeof fetch;

  const testRes = await testAppsScriptWebhook({
    rawUrl: 'https://script.google.com/macros/s/AKfycbTEST_ONLINE/exec',
    fetchImpl: onlineFetch,
  });
  assert.equal(testRes.ok, true);
  assert.equal(testRes.message, 'Webhook aktif!');
});
