import 'dotenv/config';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import express from 'express';
import OpenAI from 'openai';

const app = express();
const port = Number(process.env.PORT || 3001);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const distPath = path.resolve(__dirname, '../dist');
app.use(express.json({ limit: '20kb' }));

const requestCounts = new Map();
function basicRateLimit(req, res, next) {
  const now = Date.now();
  const key = req.ip || 'local';
  const recent = (requestCounts.get(key) || []).filter((time) => now - time < 60_000);
  if (recent.length >= 5) return res.status(429).json({ error: 'Too many generation requests. Please wait a minute and try again.' });
  recent.push(now);
  requestCounts.set(key, recent);
  next();
}

app.get('/api/health', (_req, res) => {
  res.json({ ok: true, configured: Boolean(process.env.OPENAI_API_KEY) });
});

app.post('/api/generate-deck', basicRateLimit, async (req, res) => {
  const { company, brief, audience } = req.body || {};
  if (!process.env.OPENAI_API_KEY) {
    return res.status(503).json({ error: 'OpenAI API key is not configured. Add OPENAI_API_KEY to your local .env file and restart the app.' });
  }
  if (typeof brief !== 'string' || brief.trim().length < 12) {
    return res.status(400).json({ error: 'Please enter a little more detail about your business idea.' });
  }

  try {
    const client = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });
    const response = await client.responses.create({
      model: process.env.OPENAI_MODEL || 'gpt-4.1-mini',
      instructions: `You are an experienced startup pitch-deck strategist. Create a concise, credible investor presentation. Return ONLY a valid JSON object with one property "slides", an array of exactly 10 slide objects. Each slide object must have: type (short section name), title (clear headline), kicker (short uppercase eyebrow), body (short sentence or empty string), bullets (array of 2-4 concise strings), metric (short metric text or empty string), metricLabel (short explanation or empty string), note (speaker notes). Use this order: Cover, Problem, Solution, Product, Market, Business model, Traction, Competition, Go to market, The ask. Tailor the narrative to the supplied brief and audience. Never invent customers, revenue, market sizes, growth rates, partnerships, or traction. If facts are missing, clearly label metrics as "To validate" or use non-numeric placeholders. Do not make up citations. Keep slide copy presentation-ready and compact.`,
      input: JSON.stringify({
        company: typeof company === 'string' ? company.slice(0, 100) : 'Untitled startup',
        brief: brief.trim().slice(0, 6000),
        audience: typeof audience === 'string' ? audience.slice(0, 100) : 'Seed investors'
      }),
      text: { format: { type: 'json_object' } }
    });

    const parsed = JSON.parse(response.output_text);
    if (!Array.isArray(parsed.slides) || parsed.slides.length !== 10) {
      throw new Error('The model did not return the required 10-slide structure.');
    }
    const slides = parsed.slides.map((slide, index) => ({
      type: String(slide.type || `Slide ${index + 1}`).slice(0, 60),
      title: String(slide.title || 'Untitled slide').slice(0, 180),
      kicker: String(slide.kicker || '').slice(0, 80),
      body: String(slide.body || '').slice(0, 500),
      bullets: Array.isArray(slide.bullets) ? slide.bullets.slice(0, 4).map((item) => String(item).slice(0, 220)) : [],
      metric: String(slide.metric || '').slice(0, 40),
      metricLabel: String(slide.metricLabel || '').slice(0, 120),
      note: String(slide.note || '').slice(0, 1000)
    }));
    res.json({ slides });
  } catch (error) {
    console.error('Deck generation failed:', error?.message || error);
    res.status(502).json({ error: 'AI deck generation failed. Check your API key, API billing, model access, and try again.' });
  }
});

// Serve the built Vite frontend from the same Render web service.
app.use(express.static(distPath));
app.get('*', (_req, res) => {
  res.sendFile(path.join(distPath, 'index.html'));
});

app.listen(port, '0.0.0.0', () => {
  console.log(`Pitchcraft API server listening on http://localhost:${port}`);
});
