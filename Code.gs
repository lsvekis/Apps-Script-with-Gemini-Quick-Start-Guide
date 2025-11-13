/**
 * Apps Script with Gemini - Quick Start Guide
 * Core code for Sheets, Docs, and Gmail examples.
 *
 * Author: Laurence "Lars" Svekis
 */

/**
 * Load Gemini API key from Script Properties.
 * Set GEMINI_API_KEY in: Project Settings → Script properties.
 */
function getGeminiApiKey_() {
  const scriptProps = PropertiesService.getScriptProperties();
  const key = scriptProps.getProperty('GEMINI_API_KEY');
  if (!key) {
    throw new Error('GEMINI_API_KEY is not set in Script Properties.');
  }
  return key;
}

/**
 * Core helper: call Gemini with a text prompt and get back a string.
 *
 * @param {string} prompt The user prompt to send to Gemini.
 * @param {string} [modelId] Optional model ID, defaults to gemini-2.5-flash.
 * @returns {string} The plain text response from Gemini.
 */
function callGemini_(prompt, modelId) {
  modelId = modelId || 'gemini-2.5-flash';

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
    modelId + ':generateContent';

  const apiKey = getGeminiApiKey_();

  const payload = {
    contents: [
      {
        parts: [
          { text: String(prompt) }
        ]
      }
    ]
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey
    },
    muteHttpExceptions: true,
    payload: JSON.stringify(payload)
  };

  const response = UrlFetchApp.fetch(url, options);
  const code = response.getResponseCode();
  const text = response.getContentText();

  if (code !== 200) {
    console.error('Gemini error', code, text);
    throw new Error('Gemini API error: ' + code + ' ' + text);
  }

  const data = JSON.parse(text);
  const candidates = data.candidates || [];
  if (!candidates.length) {
    return '';
  }
  const parts = candidates[0].content && candidates[0].content.parts || [];
  const resultText = parts.map(function (p) { return p.text || ''; }).join('');
  return resultText;
}

/**
 * First tiny test: log a response.
 */
function testGeminiSimple() {
  const prompt = 'Write a two-line motivational quote about learning to code.';
  const reply = callGemini_(prompt);
  Logger.log(reply);
}

/**
 * Custom function: =GEMINI_COMPLETE("write a haiku about spreadsheets")
 *
 * @param {string} prompt
 * @return {string}
 * @customfunction
 */
function GEMINI_COMPLETE(prompt) {
  if (!prompt) {
    return 'Please provide a prompt, e.g. =GEMINI_COMPLETE("Explain VLOOKUP in simple terms")';
  }

  try {
    const result = callGemini_(String(prompt));
    return result;
  } catch (err) {
    console.error(err);
    return 'Error: ' + err.message;
  }
}

/**
 * Open the Gemini Prompt Pad sidebar.
 */
function showGeminiSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Gemini Prompt Pad');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Called from the sidebar to ask Gemini.
 */
function sidebarAskGemini(prompt) {
  return callGemini_(prompt);
}

/**
 * Insert text into the currently active cell.
 */
function insertResultIntoActiveCell(text) {
  const sheet = SpreadsheetApp.getActiveSheet();
  const cell = sheet.getActiveCell();
  cell.setValue(text);
}

/**
 * Add AI Tools menu in Sheets.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('AI Tools')
    .addItem('Open Gemini Prompt Pad', 'showGeminiSidebar')
    .addToUi();
}

/**
 * Summarize the current selection in a Google Doc.
 * (Use in a Docs-bound project – shares core helpers from this file.)
 */
function summarizeSelectionWithGemini() {
  const doc = DocumentApp.getActiveDocument();
  const selection = doc.getSelection();
  if (!selection) {
    DocumentApp.getUi().alert('Please select some text first.');
    return;
  }

  let text = '';
  const elements = selection.getRangeElements();
  elements.forEach(function (el) {
    if (el.getElement().editAsText) {
      const t = el.getElement().editAsText()
        .getText()
        .substring(el.getStartOffset(), el.getEndOffsetInclusive() + 1);
      text += t + '\n';
    }
  });

  const prompt =
    'Summarize the following text for a beginner in 3–5 bullet points:\\n\\n' +
    text;

  const summary = callGemini_(prompt);

  const body = doc.getBody();
  body.appendParagraph('---');
  body.appendParagraph('Gemini summary:');
  body.appendParagraph(summary);
}

/**
 * Docs onOpen hook – only used in a Docs-bound project.
 */
function onOpenDocs() {
  DocumentApp.getUi()
    .createMenu('AI Tools')
    .addItem('Summarize selection with Gemini', 'summarizeSelectionWithGemini')
    .addToUi();
}

/**
 * Draft a reply to the most recent email in your inbox using Gemini.
 * This is a simple demo for beginners, intended for a standalone script project.
 */
function draftReplyWithGemini() {
  const threads = GmailApp.getInboxThreads(0, 1); // newest thread
  if (!threads.length) {
    Logger.log('No threads in inbox.');
    return;
  }

  const thread = threads[0];
  const messages = thread.getMessages();
  const last = messages[messages.length - 1];

  const sender = last.getFrom();
  const subject = last.getSubject();
  const body = last.getPlainBody().slice(0, 2000); // keep it short for demo

  const prompt =
    'You are a polite and concise assistant. Read the email below and write a friendly, professional reply.\\n\\n' +
    'Subject: ' + subject + '\\n' +
    'From: ' + sender + '\\n\\n' +
    body;

  const replyText = callGemini_(prompt);

  const draftSubject = 'Re: ' + subject;
  GmailApp.createDraft(sender, draftSubject, replyText, { inReplyTo: last.getId() });

  Logger.log('Draft created. Check Gmail drafts.');
}

/**
 * Mini example: turn list into bullet points.
 */
function testGeminiBullets() {
  const prompt = 'Turn this list into clear bullet points for a beginner:\\n\\n' +
    '- HTML elements\\n' +
    '- CSS styling\\n' +
    '- JavaScript interactivity\\n';
  Logger.log(callGemini_(prompt));
}

/**
 * Mini example: explain code for a beginner.
 */
function explainCode() {
  const code = [
    'function add(a, b) {',
    '  return a + b;',
    '}'
  ].join('\\n');

  const prompt = 'Explain this JavaScript code step-by-step for a beginner:\\n\\n' + code;
  Logger.log(callGemini_(prompt));
}

/**
 * Mini example: generate quiz questions.
 */
function generateQuizQuestions() {
  const topic = 'variables and data types in JavaScript';
  const prompt =
    'Create 5 multiple-choice questions (with answers) for a beginner about ' +
    topic +
    '. Use plain text only.';
  Logger.log(callGemini_(prompt));
}

/**
 * Safe example with try/catch.
 */
function safeGeminiExample() {
  try {
    const result = callGemini_('Say hello in one short sentence.');
    Logger.log(result);
  } catch (e) {
    Logger.log('Something went wrong: ' + e.message);
  }
}
