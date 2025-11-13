# Apps Script with Gemini – Quick Start Guide (Source Code)

This repository contains the sample code from the **Apps Script with Gemini – Quick Start Guide**. fileciteturn0file0

## Files

- `Code.gs`  
  - Loads the `GEMINI_API_KEY` from Script Properties  
  - `callGemini_()` core helper for calling the Gemini API  
  - `testGeminiSimple()` first logger test  
  - `GEMINI_COMPLETE()` custom function for Sheets  
  - Sidebar + menu helpers for the "Gemini Prompt Pad"  
  - Docs example: `summarizeSelectionWithGemini()`  
  - Gmail example: `draftReplyWithGemini()`  
  - Mini practice examples and `safeGeminiExample()`

- `Sidebar.html`  
  - UI for the Gemini Prompt Pad sidebar in Google Sheets.

## Usage

1. Create a new Apps Script project (for Sheets, Docs, or standalone).
2. Add `Code.gs` and (for Sheets sidebar) `Sidebar.html`.
3. In **Project Settings → Script properties**, add:

   - Key: `GEMINI_API_KEY`  
   - Value: your Gemini API key from Google AI Studio.

4. Save, then run `testGeminiSimple()` to verify your setup.

For more Apps Script and Gemini content visit: https://basescripts.com/
