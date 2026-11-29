# AI Pitch Deck Generator

A responsive pitch deck studio that turns a startup brief into an editable 10-slide investor narrative and exports it to PowerPoint.

## Requirements

- Node.js 18+
- An OpenAI API key with API billing enabled for live AI generation

## Run locally on Windows

1. Pull the latest project changes:

   ```powershell
   git pull origin main
   ```

2. Install dependencies:

   ```powershell
   npm.cmd install
   ```

3. Create your local environment file:

   ```powershell
   Copy-Item .env.example .env
   ```

4. Open `.env` in VS Code and replace `your_secret_api_key_here` with your API key. Never commit or share this file.

5. Start the frontend and API server:

   ```powershell
   npm.cmd run dev
   ```

6. Open http://localhost:5173

## Features

- AI-generated 10-slide investor narrative using the OpenAI Responses API
- Editable slide titles, copy, bullets, metrics and speaker notes
- Add, remove and reorder slides
- 16:9 slide preview
- PowerPoint export via PptxGenJS
- Server-side API key handling; the key is never sent to the browser

## Security

- Keep your API key only in your local `.env` file.
- `.env` is ignored by Git.
- Do not paste your key into chat, source files, screenshots, or GitHub.
- Configure API usage limits and monitor billing in the OpenAI Platform.

## Accuracy

AI-generated market, competitor, traction and financial claims are drafts, not verified facts. Replace placeholders with evidence and sourced data before sharing with investors.
