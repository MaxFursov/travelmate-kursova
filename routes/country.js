const express = require('express');
const router  = express.Router();

// ── GET /api/country?name=France ──────────────────────────────────────────────
// Server-side proxy to REST Countries API (https://restcountries.com)
// Avoids exposing the external API call to the client and adds caching.
// ─────────────────────────────────────────────────────────────────────────────

const cache = new Map(); // simple in-memory cache (TTL 1 hour)
const CACHE_TTL_MS = 60 * 60 * 1000;

router.get('/', async (req, res) => {
  const name = (req.query.name || '').trim();
  if (!name) return res.status(400).json({ error: 'Country name is required.' });

  // Check cache
  const cached = cache.get(name.toLowerCase());
  if (cached && Date.now() - cached.ts < CACHE_TTL_MS) {
    return res.json(cached.data);
  }

  try {
    const url = `https://restcountries.com/v3.1/name/${encodeURIComponent(name)}` +
                `?fields=name,capital,flags,languages,currencies,region,population`;

    const upstream = await fetch(url);

    if (upstream.status === 404) {
      return res.status(404).json({ error: `Country "${name}" not found.` });
    }
    if (!upstream.ok) {
      throw new Error(`Upstream responded with ${upstream.status}`);
    }

    const list = await upstream.json();
    const country = list[0];

    // Normalize to a flat structure for the client
    const result = {
      name:       country.name?.common || name,
      official:   country.name?.official || '',
      capital:    country.capital?.[0]  || '—',
      region:     country.region        || '—',
      flagPng:    country.flags?.png    || '',
      flagAlt:    country.flags?.alt    || `Flag of ${name}`,
      population: country.population    || 0,
      languages:  Object.values(country.languages || {}).join(', ') || '—',
      currency:   Object.values(country.currencies || {})
                    .map(c => `${c.name} (${c.symbol || '?'})`)
                    .join(', ') || '—'
    };

    // Store in cache
    cache.set(name.toLowerCase(), { ts: Date.now(), data: result });

    res.json(result);
  } catch (err) {
    console.error('Country API error:', err.message);
    res.status(502).json({ error: 'Failed to fetch country information.' });
  }
});

module.exports = router;
