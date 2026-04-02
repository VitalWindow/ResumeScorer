// ============================================================
// VIAMAGUS SELECT — AI RESUME SCORING SYSTEM v2.0
// ============================================================
//
// SETUP:
// 1. Open your Google Sheet (the one receiving Google Form responses)
// 2. Click Extensions > Apps Script
// 3. Delete any existing code
// 4. Paste this entire file
// 5. Replace the API keys below with your real keys
// 6. Save (Ctrl+S)
// 7. Create a tab named "JD" and paste the Job Description in cell A1
// 8. Refresh the sheet — "Resume Scorer" menu appears
// 9. Click Resume Scorer > Score all unscored resumes
//
// IMPORTANT: Enable the Google Drive API in Apps Script:
//   In the Apps Script editor, click "+" next to "Services" (left panel)
//   > scroll to "Drive API" > click Add
//
// ============================================================


// ─── CONFIGURATION (EDIT THESE) ─────────────────────────────

var ANTHROPIC_API_KEY = PropertiesService.getScriptProperties().getProperty('Claude_API_Key');
var GITHUB_TOKEN = PropertiesService.getScriptProperties().getProperty('Github_Tokens'); // Optional. Leave as-is to skip GitHub.
var CLAUDE_MODEL = 'claude-sonnet-4-20250514';

// Scoring weights — must add up to 100
var SCORING_CONFIG = {
  // Criteria 1: JD-profile match (68%)
  skill_match_weight: 22,
  experience_weight: 22,
  domain_weight: 18,
  form_answers_weight: 6,

  // Criteria 2: Credentials (17%)
  certifications_weight: 10,
  college_tier_weight: 7,

  // Criteria 3: Practical fit (15%)
  notice_period_weight: 10,
  resume_quality_weight: 5,

  // GitHub bonus (outside 100%)
  github_max_bonus: 2,
  github_max_penalty: -2,
};

// Premier colleges — ONLY Tier 1 gets a bonus. All others are neutral (no penalty).
var PREMIER_COLLEGES = [
  'iit', 'iit bombay', 'iit delhi', 'iit madras', 'iit kanpur',
  'iit kharagpur', 'iit roorkee', 'iit guwahati', 'iit hyderabad',
  'iit indore', 'iit bhu', 'iit varanasi', 'iit dhanbad', 'iit patna',
  'iit mandi', 'iit jodhpur', 'iit tirupati', 'iit palakkad',
  'iit gandhinagar', 'iit ropar', 'iit bhubaneswar', 'iit jammu',
  'nit', 'nit trichy', 'nit warangal', 'nit surathkal', 'nit calicut',
  'nit allahabad', 'nit nagpur', 'nit rourkela', 'nit durgapur',
  'nit jamshedpur', 'nit kurukshetra', 'nit silchar', 'nit hamirpur',
  'nit srinagar', 'nit jalandhar', 'nit bhopal', 'nit jaipur',
  'nit patna', 'nit raipur', 'nit agartala', 'nit meghalaya',
  'bits', 'bits pilani', 'bits goa', 'bits hyderabad',
  'iiit', 'iiit hyderabad', 'iiit bangalore', 'iiit delhi',
  'iiit allahabad', 'iiit gwalior', 'iiit jabalpur',
];


// ─── MENU ───────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Resume Scorer')
    .addItem('Score all unscored resumes', 'scoreUnscored')
    .addSeparator()
    .addItem('Re-score all resumes', 'rescoreAll')
    .addToUi();
}

function scoreUnscored() {
  runScoring(false);
}

function rescoreAll() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Re-score all resumes?',
    'This will clear ALL existing scores and re-evaluate every resume against the current JD. This cannot be undone.\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  if (resp === ui.Button.YES) {
    runScoring(true);
  }
}


// ─── MAIN SCORING LOOP ─────────────────────────────────────

function runScoring(rescoreAll) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getActiveSheet();

  // Read JD from the JD tab
  var jdSheet = ss.getSheetByName('JD');
  if (!jdSheet) {
    SpreadsheetApp.getUi().alert(
      'JD tab not found!\n\n' +
      'Please create a new sheet tab named "JD" (click the + at the bottom) ' +
      'and paste the full Job Description in cell A1.\n\n' +
      'Mark core skills with [CORE] and nice-to-haves with [NICE-TO-HAVE].'
    );
    return;
  }

  var jdText = jdSheet.getRange('A1').getValue();
  if (!jdText) {
    SpreadsheetApp.getUi().alert(
      'JD tab is empty!\n\n' +
      'Paste the full Job Description in cell A1 of the "JD" tab.\n' +
      'Include: experience range, core skills [CORE], nice-to-haves [NICE-TO-HAVE], ' +
      'domain, level (senior/not), and salary budget.'
    );
    return;
  }

  // Read all data
  var data = ws.getDataRange().getValues();
  if (data.length <= 1) {
    SpreadsheetApp.getUi().alert('No data rows found in the sheet.');
    return;
  }

  var headers = [];
  for (var h = 0; h < data[0].length; h++) {
    headers.push(data[0][h].toString().toLowerCase().trim());
  }

  // Find key columns
  var resumeCol = findCol(headers, ['resume', 'upload your resume', 'upload resume', 'cv', 'file upload', 'attachment']);
  var githubCol = findCol(headers, ['github']);
  var nameCol = findCol(headers, ['name', 'full name', 'candidate name']);

  if (resumeCol === -1) {
    SpreadsheetApp.getUi().alert(
      'Cannot find the resume column!\n\n' +
      'The script looks for a column header containing "resume", "upload", "cv", or "file".\n' +
      'Please check your Google Form response headers.'
    );
    return;
  }

  // Find or create output columns
  var scoreCol = findOrCreateCol(ws, headers, ['ai score'], 'AI Score');
  var recCol = findOrCreateCol(ws, headers, ['ai recommendation'], 'AI Recommendation');
  var summaryCol = findOrCreateCol(ws, headers, ['ai summary'], 'AI Summary');
  var ghSignalCol = findOrCreateCol(ws, headers, ['github signal'], 'GitHub Signal');
  var collegeTierCol = findOrCreateCol(ws, headers, ['college tier'], 'College Tier');
  var industryExpCol = findOrCreateCol(ws, headers, ['industry exp'], 'Industry exp');
  var internshipExpCol = findOrCreateCol(ws, headers, ['internship exp'], 'Internship exp');

  // Counters
  var scored = 0;
  var skipped = 0;
  var errors = 0;
  var total = data.length - 1;

  ss.toast('Starting... ' + total + ' rows to process.', 'Resume Scorer', 5);

  for (var i = 1; i < data.length; i++) {
    // Check if already scored
    var existingScore = ws.getRange(i + 1, scoreCol + 1).getValue();
    if (existingScore && !rescoreAll) {
      skipped++;
      continue;
    }

    // Get resume link
    var resumeLink = resumeCol >= 0 ? data[i][resumeCol] : '';
    if (!resumeLink || resumeLink.toString().trim() === '') {
      skipped++;
      continue;
    }

    // Get candidate name for progress display
    var candidateName = nameCol >= 0 ? data[i][nameCol] : 'Row ' + (i + 1);

    // Get GitHub URL
    var githubUrl = githubCol >= 0 ? data[i][githubCol] : '';

    // Show progress
    ss.toast(
      'Scoring ' + candidateName + '... (' + (scored + errors + 1) + ' of ' + (total - skipped) + ')',
      'Resume Scorer', 3
    );

    try {
      // Step 1: Extract resume text from Google Drive
      var resumeText = extractResumeFromDrive(resumeLink.toString());
      if (!resumeText || resumeText.length < 50) {
        ws.getRange(i + 1, summaryCol + 1).setValue('Error: Could not extract text from resume');
        errors++;
        continue;
      }

      // Step 2: Fetch GitHub data (if provided)
      var githubData = '';
      if (githubUrl && githubUrl.toString().indexOf('github.com') >= 0) {
        githubData = fetchGithubProfile(githubUrl.toString());
      }

      // Step 3: Collect all form answers (non-resume, non-system columns)
      var formAnswers = collectFormAnswers(headers, data[i]);

      // Step 4: Score with Claude API
      var result = scoreWithClaude(jdText, resumeText, githubData, formAnswers);

      // Step 5: Write results to the sheet
      ws.getRange(i + 1, scoreCol + 1).setValue(result.score || 0);
      ws.getRange(i + 1, recCol + 1).setValue(result.recommendation || 'Error');

      // Build summary with salary flag appended
      var summaryText = result.summary || '';
      if (result.salary_flag && result.salary_flag.length > 0) {
        summaryText += ' | Salary: ' + result.salary_flag;
      }
      ws.getRange(i + 1, summaryCol + 1).setValue(summaryText);

      ws.getRange(i + 1, ghSignalCol + 1).setValue(result.github_signal || '');

      // College tier: T1 for Premier, T2 for all others
      var tier = (result.college_tier && result.college_tier.toLowerCase().indexOf('premier') >= 0) ? 'T1' : 'T2';
      ws.getRange(i + 1, collegeTierCol + 1).setValue(tier);

      // Experience split
      ws.getRange(i + 1, industryExpCol + 1).setValue(result.industry_experience || '');
      ws.getRange(i + 1, internshipExpCol + 1).setValue(result.internship_experience || '');

      scored++;

    } catch (e) {
      ws.getRange(i + 1, summaryCol + 1).setValue('Error: ' + e.message);
      errors++;
    }

    // Rate limit buffer — avoid hitting API too fast
    Utilities.sleep(600);
  }

  // Final summary
  ss.toast(
    'Done! Scored: ' + scored + ' | Skipped: ' + skipped + ' | Errors: ' + errors,
    'Resume Scorer', 15
  );
}


// ─── HELPER: FIND COLUMN BY KEYWORDS ────────────────────────

function findCol(headers, keywords) {
  for (var i = 0; i < headers.length; i++) {
    for (var k = 0; k < keywords.length; k++) {
      if (headers[i].indexOf(keywords[k]) >= 0) {
        return i;
      }
    }
  }
  return -1;
}


// ─── HELPER: FIND OR CREATE OUTPUT COLUMN ───────────────────

function findOrCreateCol(ws, headers, keywords, label) {
  var col = findCol(headers, keywords);
  if (col === -1) {
    col = headers.length;
    headers.push(label.toLowerCase());
    ws.getRange(1, col + 1).setValue(label);
  }
  return col;
}


// ─── HELPER: COLLECT FORM ANSWERS ───────────────────────────

function collectFormAnswers(headers, row) {
  // Skip system columns — only collect actual form responses
  var skipKeywords = [
    'timestamp', 'resume', 'upload', 'cv', 'file', 'attachment',
    'email', 'e-mail', 'name', 'full name', 'phone', 'mobile', 'contact',
    'github', 'ai score', 'ai recommendation', 'ai summary', 'github signal',
    'fit for conversation', 'sync to db'
  ];

  var answers = [];

  for (var i = 0; i < headers.length; i++) {
    // Check if this column should be skipped
    var shouldSkip = false;
    for (var s = 0; s < skipKeywords.length; s++) {
      if (headers[i].indexOf(skipKeywords[s]) >= 0) {
        shouldSkip = true;
        break;
      }
    }

    if (!shouldSkip && row[i] && row[i].toString().trim() !== '') {
      answers.push(headers[i] + ': ' + row[i]);
    }
  }

  return answers.join('\n');
}


// ─── HELPER: EXTRACT RESUME FROM GOOGLE DRIVE ───────────────

function extractResumeFromDrive(link) {
  try {
    // Extract file ID from various Google Drive URL formats
    // Formats: /file/d/FILE_ID/view, /open?id=FILE_ID, id=FILE_ID
    var fileId = '';
    var patterns = [
      /\/file\/d\/([a-zA-Z0-9_-]{25,})/,
      /id=([a-zA-Z0-9_-]{25,})/,
      /([a-zA-Z0-9_-]{25,})/
    ];

    for (var p = 0; p < patterns.length; p++) {
      var match = link.match(patterns[p]);
      if (match) {
        fileId = match[1];
        break;
      }
    }

    if (!fileId) {
      return null;
    }

    var file = DriveApp.getFileById(fileId);
    var mimeType = file.getMimeType();

    // PDF or Word documents — convert to Google Doc for text extraction
    if (mimeType === 'application/pdf' ||
        mimeType === 'application/msword' ||
        mimeType === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
        mimeType.indexOf('word') >= 0 ||
        mimeType.indexOf('document') >= 0) {

      // Copy as Google Doc to extract text
      var resource = {
        title: 'temp_resume_extraction_' + new Date().getTime(),
        mimeType: 'application/vnd.google-apps.document'
      };
      var tempDoc = Drive.Files.copy(resource, fileId);
      var doc = DocumentApp.openById(tempDoc.id);
      var text = doc.getBody().getText();

      // Clean up temp file
      DriveApp.getFileById(tempDoc.id).setTrashed(true);

      return text;
    }

    // Plain text
    if (mimeType === 'text/plain') {
      return file.getBlob().getDataAsString();
    }

    // Google Doc (already native)
    if (mimeType === 'application/vnd.google-apps.document') {
      var doc2 = DocumentApp.openById(fileId);
      return doc2.getBody().getText();
    }

    return null;

  } catch (e) {
    Logger.log('Resume extraction error: ' + e.message);
    return null;
  }
}


// ─── HELPER: FETCH GITHUB PROFILE ───────────────────────────

function fetchGithubProfile(url) {
  try {
    // Extract username from URL
    var cleanUrl = url.toString().replace(/\/+$/, '').replace(/\?.*$/, '');
    var parts = cleanUrl.split('/');
    var username = parts[parts.length - 1];

    if (!username || username.length < 1) {
      return 'Invalid GitHub URL';
    }

    // Set up request options
    var options = { muteHttpExceptions: true };
    if (GITHUB_TOKEN && GITHUB_TOKEN.indexOf('ghp_') === 0) {
      options.headers = { 'Authorization': 'token ' + GITHUB_TOKEN };
    }

    // Fetch user profile
    var userResp = UrlFetchApp.fetch(
      'https://api.github.com/users/' + username, options
    );
    if (userResp.getResponseCode() !== 200) {
      return 'GitHub profile not found or invalid URL';
    }
    var user = JSON.parse(userResp.getContentText());

    // Fetch recent repos
    var reposResp = UrlFetchApp.fetch(
      'https://api.github.com/users/' + username + '/repos?sort=updated&per_page=10', options
    );
    var repos = JSON.parse(reposResp.getContentText());

    // Build summary
    var summary = 'Public repos: ' + user.public_repos;
    summary += ', Followers: ' + user.followers;

    if (user.created_at) {
      var created = new Date(user.created_at);
      var years = Math.floor((new Date() - created) / (365.25 * 24 * 60 * 60 * 1000));
      summary += ', Account age: ' + years + ' years';
    }

    if (repos.length > 0) {
      // Languages used
      var langs = [];
      for (var r = 0; r < repos.length; r++) {
        if (repos[r].language && langs.indexOf(repos[r].language) < 0) {
          langs.push(repos[r].language);
        }
      }
      if (langs.length > 0) {
        summary += ', Languages: ' + langs.join(', ');
      }

      // Original vs forked
      var originals = 0;
      for (var r2 = 0; r2 < repos.length; r2++) {
        if (!repos[r2].fork) originals++;
      }
      summary += ', Original repos: ' + originals + '/' + repos.length;

      // Total stars
      var totalStars = 0;
      for (var r3 = 0; r3 < repos.length; r3++) {
        totalStars += repos[r3].stargazers_count;
      }
      if (totalStars > 0) {
        summary += ', Total stars: ' + totalStars;
      }

      // Most recent push
      if (repos[0].pushed_at) {
        var lastPush = new Date(repos[0].pushed_at);
        var daysAgo = Math.floor((new Date() - lastPush) / (24 * 60 * 60 * 1000));
        summary += ', Last activity: ' + daysAgo + ' days ago';
      }
    } else {
      summary += ', No public repositories';
    }

    return summary;

  } catch (e) {
    Logger.log('GitHub fetch error: ' + e.message);
    return 'GitHub fetch error: ' + e.message;
  }
}


// ─── CLAUDE API CALL ────────────────────────────────────────

function scoreWithClaude(jdText, resumeText, githubData, formAnswers) {
  var prompt = buildScoringPrompt();

  // Build the user message with all available data
  var message = '## JOB DESCRIPTION\n\n' + jdText;
  message += '\n\n## CANDIDATE RESUME\n\n' + resumeText;

  if (formAnswers && formAnswers.length > 0) {
    message += '\n\n## FORM ANSWERS (from Google Form submission)\n\n' + formAnswers;
  }

  if (githubData && githubData.length > 0) {
    message += '\n\n## GITHUB PROFILE DATA\n\n' + githubData;
  }

  var payload = {
    model: CLAUDE_MODEL,
    max_tokens: 1000,
    system: prompt,
    messages: [
      { role: 'user', content: message }
    ]
  };

  var options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': ANTHROPIC_API_KEY,
      'anthropic-version': '2023-06-01'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
  var responseCode = response.getResponseCode();

  if (responseCode !== 200) {
    var errBody = response.getContentText();
    Logger.log('Claude API error ' + responseCode + ': ' + errBody);
    return {
      score: 0,
      recommendation: 'Error',
      summary: 'API error (code ' + responseCode + '). Check API key and credits.',
      github_signal: '',
      salary_flag: ''
    };
  }

  var body = JSON.parse(response.getContentText());

  // Extract text from response
  var text = '';
  if (body.content) {
    for (var b = 0; b < body.content.length; b++) {
      if (body.content[b].type === 'text') {
        text += body.content[b].text;
      }
    }
  }

  // Clean JSON response (remove markdown code fences if present)
  var cleaned = text.trim();
  if (cleaned.indexOf('```') === 0) {
    var lines = cleaned.split('\n');
    lines.shift(); // remove first line (```json)
    cleaned = lines.join('\n');
  }
  if (cleaned.slice(-3) === '```') {
    cleaned = cleaned.slice(0, -3);
  }
  cleaned = cleaned.trim();

  try {
    return JSON.parse(cleaned);
  } catch (e) {
    Logger.log('JSON parse error. Raw response: ' + text.substring(0, 500));
    return {
      score: 0,
      recommendation: 'Error',
      summary: 'Could not parse AI response. Try re-scoring this row.',
      github_signal: '',
      salary_flag: ''
    };
  }
}


// ─── SCORING PROMPT ─────────────────────────────────────────
// This is the brain of the system. Edit this to change how
// candidates are evaluated. It reads like instructions to a
// human screener — no programming knowledge needed.
// ─────────────────────────────────────────────────────────────

function buildScoringPrompt() {
  var cfg = SCORING_CONFIG;
  var colleges = PREMIER_COLLEGES.join(', ');

  return 'You are an expert HR screening assistant for Viamagus, '
    + 'evaluating candidates for GCC and enterprise roles in India.\n\n'

    + 'Score the candidate on a scale of 1-10 using these weighted criteria:\n\n'

    // ── CRITERIA 1 ──
    + 'CRITERIA 1 — JD-PROFILE MATCH (68% of total score):\n\n'

    + '- Skill match + recency (' + cfg.skill_match_weight + '%):\n'
    + '  The JD marks skills as [CORE] or [NICE-TO-HAVE].\n'
    + '  Candidate MUST have core skills to score well. Nice-to-haves add bonus.\n'
    + '  Missing a core skill drops score significantly.\n'
    + '  IMPORTANT — SEMANTIC MATCHING: Match skills by MEANING, not just keywords.\n'
    + '  "Redux Toolkit" matches "state management". "Deployed on AWS Lambda and EC2" matches "cloud experience".\n'
    + '  "Led a team of 8 engineers" matches "team leadership". "Built distributed services using Spring Boot" matches "microservices".\n'
    + '  Look for equivalent technologies, implied skills, and described capabilities — not just exact text matches.\n'
    + '  However, do NOT over-infer: "used a database" does not match "PostgreSQL expertise".\n'
    + '  SKILL RECENCY: Check when each skill was last used based on job dates in the resume.\n'
    + '  Used within last 1 year (current role) = full value for that skill.\n'
    + '  Used 1-2 years ago = 80% value.\n'
    + '  Used 2-3 years ago = 60% value.\n'
    + '  Used 3+ years ago = 40% value.\n'
    + '  A candidate listing React from a 2020 job scores lower on that skill than someone using React in their current 2026 role.\n\n'

    + '- Experience level (' + cfg.experience_weight + '%):\n'
    + '  IMPORTANT — Separate INDUSTRY experience from INTERNSHIP experience.\n'
    + '  Read the resume carefully and identify which roles were internships\n'
    + '  (typically marked as "Intern", "Internship", "Trainee", or short-duration\n'
    + '  roles during college) vs full-time industry roles.\n'
    + '  INDUSTRY EXPERIENCE is what counts against the JD range.\n'
    + '  JD specifies a range (e.g. 5-8 years) — match INDUSTRY years only.\n'
    + '  Within range = full score. 1-2 years below minimum = medium. Far below = low.\n'
    + '  Overqualified (above range) = no penalty, full score.\n'
    + '  NEVER auto-reject based on experience. Just score lower.\n'
    + '  Internship experience is acknowledged but carries less weight than industry.\n'
    + '  Report both values separately in the JSON output.\n\n'

    + '- Domain relevance (' + cfg.domain_weight + '%):\n'
    + '  Match the industry/domain mentioned in the JD.\n'
    + '  Worked in same domain = high. Related/transferable = medium. No overlap = low.\n'
    + '  For SENIOR roles (marked as Senior in JD, or 8+ years required):\n'
    + '    GCC or product company experience scores HIGHER than services company.\n'
    + '  For all other roles: company type is NEUTRAL — do not score based on company type.\n\n'

    + '- Form answers (' + cfg.form_answers_weight + '%):\n'
    + '  Evaluate the candidate\'s Google Form responses (standard questions like experience,\n'
    + '  CTC, notice period, location + any role-specific technical questions).\n'
    + '  If form answers contradict the resume (e.g. different experience years), use whichever is HIGHER.\n'
    + '  Do NOT penalize for contradictions.\n\n'

    // ── CRITERIA 2 ──
    + 'CRITERIA 2 — CREDENTIALS (17% of total score):\n\n'

    + '- Certifications (' + cfg.certifications_weight + '%):\n'
    + '  Any certification RELEVANT to the role adds value.\n'
    + '  More relevant certifications = higher score. They stack: 1 cert = good, 2 = better, 3+ = maximum.\n'
    + '  Irrelevant certifications (e.g. PMP for a React developer role) do NOT count.\n'
    + '  Examples: AWS certs for cloud roles, CKA for DevOps, Scrum Master for Agile roles.\n\n'

    + '- College tier (' + cfg.college_tier_weight + '%):\n'
    + '  ONLY premier colleges get a BONUS. All other colleges are NEUTRAL (no penalty).\n'
    + '  Premier colleges (bonus): ' + colleges + '\n'
    + '  All other colleges: NEUTRAL score for this component. Do NOT penalize.\n'
    + '  If college is not mentioned in the resume: treat as NEUTRAL.\n\n'

    // ── CRITERIA 3 ──
    + 'CRITERIA 3 — PRACTICAL FIT (15% of total score):\n\n'

    + '- Notice period fit (' + cfg.notice_period_weight + '%):\n'
    + '  Immediately available or serving notice = full score.\n'
    + '  Within 30 days = full score.\n'
    + '  30-60 days = medium score.\n'
    + '  60-90 days = low score.\n'
    + '  90+ days = very low score.\n'
    + '  Get notice period from form answers or resume, whichever is available.\n\n'

    + '- Resume quality (' + cfg.resume_quality_weight + '%):\n'
    + '  Evaluate TWO signals from the resume itself:\n'
    + '  (1) Clear structure: proper sections, headings, chronological order, not a wall of text.\n'
    + '  (2) Quantified achievements: specific numbers like "led team of 8", "reduced latency by 40%",\n'
    + '      "managed $2M budget" — versus vague claims like "good leadership skills" or "team player".\n'
    + '  Well-structured + quantified = high. One of the two = medium. Neither = low.\n\n'

    // ── GITHUB ──
    + 'GITHUB (bonus/penalty — OUTSIDE the 100% score):\n\n'
    + '  If GitHub data is NOT provided: no impact. Score based on other criteria only.\n'
    + '  If GitHub is provided and active with repos in the JD\'s tech stack: +1 to +2 bonus.\n'
    + '  Active but in unrelated technologies: neutral to -0.5.\n'
    + '  Account has only forked repos, no original contributions: -1 penalty.\n'
    + '  Empty account (no repos, no commits): -1 to -2 penalty. Flag as credibility concern.\n'
    + '  Invalid URL or profile not found: -1 penalty.\n'
    + '  GitHub bonus is CAPPED: it can push a 9 to 10, but NOT a 6 to 8.\n'
    + '  GitHub penalty can drop a 7 to 5 but NOT a 7 to 3.\n\n'

    // ── SALARY FLAG ──
    + 'SALARY FIT (flag only — do NOT include in the score):\n\n'
    + '  Compare expected CTC from form answers against the JD salary budget.\n'
    + '  Report the comparison in the salary_flag field.\n'
    + '  Examples: "Expected 25L vs budget 20-28L — within range"\n'
    + '  "Expected 35L vs budget 20-28L — 25% above range"\n'
    + '  "Expected 45L vs budget 20-28L — significantly above range"\n'
    + '  If salary info is not available in form or JD, leave salary_flag empty.\n'
    + '  Do NOT let salary affect the numeric score in any way.\n\n'

    // ── SCORING GUIDE ──
    + 'SCORING GUIDE:\n'
    + '  9-10: Excellent fit. All criteria strong. Recommend immediately.\n'
    + '  7-8: Strong fit. Most criteria met. Minor gaps manageable.\n'
    + '  5-6: Partial fit. Some key skills or experience gaps. Worth reviewing manually.\n'
    + '  3-4: Weak fit. Significant gaps across multiple criteria.\n'
    + '  1-2: Not a fit. Resume does not match the role.\n\n'

    // ── OUTPUT FORMAT ──
    + 'Respond ONLY in this exact JSON format. No other text, no markdown, no explanation:\n'
    + '{\n'
    + '  "score": <number 1-10>,\n'
    + '  "recommendation": "<Fit / Maybe / Not a fit>",\n'
    + '  "summary": "<1 sentence: key strengths, gaps, notice period, college tier>",\n'
    + '  "github_signal": "<1 sentence GitHub assessment, or empty string if not provided>",\n'
    + '  "salary_flag": "<Expected vs budget comparison, or empty string if no data>",\n'
    + '  "skills_matched": ["skill1", "skill2"],\n'
    + '  "skills_missing": ["skill1", "skill2"],\n'
    + '  "certifications_found": ["cert1", "cert2"],\n'
    + '  "college_tier": "<Premier / Other>",\n'
    + '  "industry_experience": "<X years, e.g. 5 years or 2.5 years>",\n'
    + '  "internship_experience": "<X months/years, e.g. 6 months or 1 year, or empty if none>",\n'
    + '  "notice_period": "<from form or resume>",\n'
    + '  "resume_quality": "<Good / Average / Poor>"\n'
    + '}';
}
