import 'dotenv/config';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { runGeminiAutoFill } from './server/geminiService.ts';
import {
  forwardWebhookPost,
  testAppsScriptWebhook,
} from './server/webhookProxy.ts';
import type { AiAutoFillRequest } from './src/types/sheets.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

async function startServer() {
  const app = express();
  const PORT = Number(process.env.PORT || 3000);

  app.use(express.json({ limit: '5mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ status: 'ok' });
  });

  app.post('/api/webhook-test', async (req, res) => {
    try {
      const body = req.body as { url?: unknown };
      const rawUrl = typeof body?.url === 'string' ? body.url : '';
      const result = await testAppsScriptWebhook({ rawUrl });
      res.status(200).json(result);
    } catch (err: unknown) {
      res.status(502).json({
        ok: false,
        authRequired: false,
        httpStatus: 502,
        url: '',
        message:
          err instanceof Error
            ? `Gagal menghubungi Apps Script: ${err.message}`
            : 'Gagal menghubungi Webhook Google Apps Script.',
        rawResponse: '',
      });
    }
  });

  app.post('/api/webhook-proxy', async (req, res) => {
    try {
      const body = req.body as {
        url?: unknown;
        target?: unknown;
        tabName?: unknown;
        rows?: unknown;
      };
      const result = await forwardWebhookPost({
        rawUrl: typeof body?.url === 'string' ? body.url : '',
        target: typeof body?.target === 'string' ? body.target : '',
        tabName: typeof body?.tabName === 'string' ? body.tabName : '',
        rows: Array.isArray(body?.rows) ? body.rows : [],
      });
      res.status(200).json(result);
    } catch (err: unknown) {
      res.status(502).json({
        ok: false,
        authRequired: false,
        httpStatus: 502,
        url: '',
        sheet: '',
        inserted: 0,
        startRow: null,
        skipped: 0,
        datesProcessed: null,
        message:
          err instanceof Error
            ? `Gagal meneruskan data ke Apps Script: ${err.message}`
            : 'Terjadi kesalahan jaringan saat menghubungi Google Apps Script.',
        rawResponse: '',
      });
    }
  });

  app.post('/api/ai-autofill', async (req, res) => {
    try {
      const body = req.body as Partial<AiAutoFillRequest>;
      if (!body || !body.tabKey) {
        res.status(400).json({ error: 'Parameter tabKey wajib disertakan.' });
        return;
      }

      const result = await runGeminiAutoFill({
        tabKey: body.tabKey,
        rawText: typeof body.rawText === 'string' ? body.rawText : '',
        existingRows: Array.isArray(body.existingRows) ? body.existingRows : [],
        defaults: {
          user: body.defaults?.user ?? '',
          date: body.defaults?.date ?? '',
          time: body.defaults?.time ?? '',
        },
        autoFillEnabled: body.autoFillEnabled !== false,
      });

      res.json(result);
    } catch (err: unknown) {
      const message =
        err instanceof Error
          ? err.message
          : 'Terjadi kesalahan saat memproses AI Auto-Fill.';

      let statusCode = 500;
      let userMessage = message;

      if (
        message.includes('API_KEY_INVALID') ||
        message.includes('PERMISSION_DENIED') ||
        message.includes('GEMINI_API_KEY')
      ) {
        statusCode = 403;
        userMessage =
          'Kunci Gemini API tidak valid atau belum diatur. Periksa API key pada panel Settings > Secrets.';
      } else if (message.includes('RESOURCE_EXHAUSTED') || message.includes('429')) {
        statusCode = 429;
        userMessage =
          'Kuota Gemini API sedang penuh (429). Tunggu sebentar atau periksa konfigurasi billing API key di Settings > Secrets.';
      }

      res.status(statusCode).json({ error: userMessage });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`SheetOps server running on http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
