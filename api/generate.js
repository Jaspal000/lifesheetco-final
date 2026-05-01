// Vercel Serverless Function — /api/generate
// Proxies Claude API calls from browser to Anthropic server-side.
// ANTHROPIC_API_KEY must be set in Vercel environment variables.

export const config = { maxDuration: 60 };

export default async function handler(req, res) {
  // CORS headers — allow your Vercel domain
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  const apiKey = process.env.ANTHROPIC_API_KEY;
  if (!apiKey) {
    return res.status(500).json({
      error: { message: 'ANTHROPIC_API_KEY not configured. Add it in Vercel → Settings → Environment Variables.' }
    });
  }

  try {
    const body = req.body;

    // Validate required fields
    if (!body || !body.messages || !body.model) {
      return res.status(400).json({ error: { message: 'Invalid request body' } });
    }

    // Forward to Anthropic
    const response = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'Content-Type':         'application/json',
        'x-api-key':            apiKey,
        'anthropic-version':    '2023-06-01',
      },
      body: JSON.stringify({
        model:      body.model      || 'claude-sonnet-4-20250514',
        max_tokens: body.max_tokens || 7000,
        system:     body.system     || '',
        messages:   body.messages,
      }),
    });

    const data = await response.json();

    if (!response.ok) {
      return res.status(response.status).json(data);
    }

    return res.status(200).json(data);

  } catch (err) {
    console.error('Proxy error:', err);
    return res.status(500).json({
      error: { message: 'Proxy error: ' + (err.message || 'Unknown error') }
    });
  }
}
