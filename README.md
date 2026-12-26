# Qualitative Research Platform

A browser app for coding and analysing qualitative data (interviews, field notes, open-ended responses) with AI assistance, built for a PhD project on serious leisure, recovery and leadership. It ships with a 53-code, 10-theme codebook and supports your own, and it includes inter-rater agreement (Cohen's kappa), quote verification, an audit trail, de-identification and a methods-statement generator.

**Live site:** https://brozilians.github.io/qualitative-research-platform/

## How it works

There is no server. The site is static files on GitHub Pages, so:

- **Your key stays in your browser.** Click **AI settings** (bottom right), choose Google Gemini (free tier available, key from https://aistudio.google.com/apikey) or Anthropic Claude, and paste your key.
- **Your transcripts go straight from your browser to the AI service you chose.** Nothing passes through this repository or any server of ours.
- **Your projects are saved in your browser** (IndexedDB), on that device only. Clearing site data deletes them, so press **💾 Save** in the app header now and then to keep a file copy, and **📂 Load** it on another device.

Use it on your own device only: anyone who can open your browser profile can read the saved key.

## Gemini free tier

The daily limit is low. If it runs out mid-analysis the app stops, keeps finished participants, and tells you. Use **Analyse remaining** on the Participants tab the next day. If Google blocks sensitive interviews, tick the safety option in AI settings. Check with your institution's data protection office that your chosen service is acceptable before sending real transcripts, and de-identify first with the 🔒 panel.

## Publishing (one time)

1. In the repository, open **Settings, Pages**, and set **Source** to **GitHub Actions**.
2. Push to `main`. The workflow in `.github/workflows/pages.yml` runs the tests, builds the site and publishes it.

## Updating the app

```
node scripts/update-app.js path/to/qrp-latest.jsx
git add -A && git commit -m "Update app" && git push
```

## Develop locally

```
npm install
npm run dev      # local preview
npm test         # tests for the AI handler and Gemini translation
npm run build    # production build into dist/
```

## Layout

- `src/App.jsx`: the platform itself
- `src/ai/`: browser-side AI handler, Gemini translation, and the settings panel
- `src/storage-shim.js`: saves projects to the browser database
