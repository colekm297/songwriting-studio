import { useState, useCallback, useRef, useEffect } from "react";

// ============================================================
// PERSISTENCE — localStorage auto-save + window fallback
// ============================================================
const STORE_KEY = "__songStudioData";
const LS_KEY = "songStudio_autoSave";
const LIBRARY_KEY = "songStudio_library";

// ---- Song Library (multi-song persistence) ----
function getLibrary() {
  try {
    const raw = localStorage.getItem(LIBRARY_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch { return []; }
}

function saveLibrary(lib) {
  try { localStorage.setItem(LIBRARY_KEY, JSON.stringify(lib)); } catch (e) { console.warn("Library save failed:", e); }
}

function saveSongToLibrary(song) {
  if (!song || !song.title) return;
  const lib = getLibrary();
  // Use a stable id — if the song already has one, update in place; otherwise create
  const id = song._libId || ("song_" + Date.now());
  const entry = { ...song, _libId: id, _savedAt: Date.now() };
  const idx = lib.findIndex(s => s._libId === id);
  if (idx >= 0) {
    lib[idx] = entry;
  } else {
    lib.unshift(entry);
  }
  saveLibrary(lib);
  return entry;
}

function deleteSongFromLibrary(libId) {
  const lib = getLibrary().filter(s => s._libId !== libId);
  saveLibrary(lib);
}

function saveToWindow(data) {
  if (typeof window === "undefined") return;
  window[STORE_KEY] = JSON.parse(JSON.stringify(data));
  try {
    if (data) {
      localStorage.setItem(LS_KEY, JSON.stringify(data));
      localStorage.setItem(LS_KEY + "_ts", Date.now().toString());
      // Also keep the library copy in sync
      if (data._libId) saveSongToLibrary(data);
    } else {
      localStorage.removeItem(LS_KEY);
      localStorage.removeItem(LS_KEY + "_ts");
    }
  } catch (e) {
    console.warn("localStorage save failed:", e);
  }
}

function loadFromWindow() {
  // 1. Try window (survives hot-reload within same tab)
  if (typeof window !== "undefined" && window[STORE_KEY]) return window[STORE_KEY];
  // 2. Try localStorage (survives page close / browser restart)
  try {
    const stored = localStorage.getItem(LS_KEY);
    if (stored) {
      const parsed = JSON.parse(stored);
      if (parsed && parsed.title && parsed.sections) {
        // Stamp a library ID if missing (for songs saved before library feature)
        if (!parsed._libId) parsed._libId = "song_" + Date.now();
        // Also hydrate window for faster subsequent loads
        if (typeof window !== "undefined") window[STORE_KEY] = parsed;
        return parsed;
      }
    }
  } catch (e) {
    console.warn("localStorage load failed:", e);
  }
  return null;
}

function getLastSaveTime() {
  try {
    const ts = localStorage.getItem(LS_KEY + "_ts");
    return ts ? parseInt(ts, 10) : null;
  } catch { return null; }
}

function slugify(s) { return (s || "song").replace(/[^a-z0-9]/gi, "-").toLowerCase(); }

function triggerDownload(content, filename, mimeType) {
  try {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  } catch (e) { console.error("Download failed:", e); }
}

function exportJSON(song) {
  triggerDownload(JSON.stringify(song, null, 2), slugify(song.title) + "-studio.json", "application/json");
}

function exportDOCX(song) {
  try {
    const esc = (s) => String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const dimLabels = ["Honesty", "Specificity", "Texture", "Originality", "Surprise"];
    const dimKeys = ["honesty", "specificity", "imagery", "originality", "memorability"];

    let body = "";
    for (const s of (song.sections || [])) {
      body += '<h2 style="font-family:Arial;color:#b45309;font-size:14pt;margin-top:24px;margin-bottom:8px;border-bottom:2px solid #f59e0b;padding-bottom:4px;">' + esc(s.name) + "</h2>";
      body += '<table style="width:100%;border-collapse:collapse;font-family:Arial;">';
      for (let i = 0; i < (s.lines || []).length; i++) {
        const l = s.lines[i];
        const r = l.ratings || {};
        const vals = dimKeys.map(k => r[k] || 0);
        const nonZero = vals.filter(v => v > 0);
        const avg = nonZero.length ? (vals.reduce((a, b) => a + b, 0) / 5).toFixed(1) : "n/a";
        const ratingsStr = dimLabels.map((label, j) => label + ": " + (vals[j] || "-") + "/10").join(" | ");
        body += "<tr><td style='width:30px;vertical-align:top;padding:6px 8px;color:#888;font-size:10pt;'>" + (i + 1) + "</td>";
        body += "<td style='padding:6px 8px;border-bottom:1px solid #eee;'>";
        body += "<p style='margin:0 0 4px 0;font-size:11pt;'>" + esc(l.text) + "</p>";
        body += "<p style='margin:0;font-size:8pt;color:#999;'>" + ratingsStr + " | Avg: " + avg + "</p>";
        body += "</td></tr>";
      }
      body += "</table>";
    }

    const doc = [
      "<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>",
      "<head><meta charset='utf-8'><style>@page{size:8.5in 11in;margin:1in}body{font-family:Arial,sans-serif;font-size:11pt;color:#222}h1{font-size:22pt;color:#b45309;margin-bottom:4px}</style></head>",
      "<body>",
      "<h1>" + esc(song.title || "Untitled Song") + "</h1>",
      song.key ? "<p style='font-size:10pt;color:#888;'><b>Key/Chords:</b> " + esc(song.key) + "</p>" : "",
      song.feel ? "<p style='font-size:10pt;color:#888;font-style:italic;'>" + esc(song.feel) + "</p>" : "",
      body,
      "</body></html>"
    ].join("\n");

    triggerDownload("\ufeff" + doc, slugify(song.title) + ".doc", "application/msword");
  } catch (e) { console.error("DOCX export failed:", e); }
}

function exportBoth(song) {
  try {
    exportJSON(song);
    setTimeout(() => { try { exportDOCX(song); } catch(e) { console.error(e); } }, 500);
  } catch(e) { console.error(e); }
}

function exportLyrics(song) {
  let text = (song.title || "Untitled") + "\n\n";
  for (const s of (song.sections || [])) {
    text += "[" + (s.name || "Section") + "]\n";
    for (const l of (s.lines || [])) {
      if (l.text && l.text.trim()) text += l.text + "\n";
    }
    text += "\n";
  }
  text = text.trimEnd() + "\n";
  // Copy to clipboard
  if (navigator.clipboard) {
    navigator.clipboard.writeText(text).then(() => {
      window.__lyricsCopied = true;
    }).catch(() => {
      // fallback
      _lyricsFallbackCopy(text);
    });
  } else {
    _lyricsFallbackCopy(text);
  }
  return text;
}

function _lyricsFallbackCopy(text) {
  const ta = document.createElement("textarea");
  ta.value = text;
  document.body.appendChild(ta);
  ta.select();
  document.execCommand("copy");
  document.body.removeChild(ta);
}

function usePersistentSong() {
  const [song, setSongRaw] = useState(() => loadFromWindow());

  const setSong = useCallback((val) => {
    setSongRaw((prev) => {
      const next = typeof val === "function" ? val(prev) : val;
      if (next) saveToWindow(next);
      return next;
    });
  }, []);

  return [song, setSong];
}

// ============================================================
// AI HELPER
// ============================================================
async function askClaude(prompt, songCtx) {
  let ctx = songCtx
    ? `You are a world-class songwriting co-writer. You write at the level of Noah Kahan, Phoebe Bridgers, Tyler Childers — specific, visceral, emotionally precise. Song: "${songCtx.title}". ${songCtx.key ? `Key/Chords: ${songCtx.key}.` : ""} ${songCtx.feel ? `Core feeling: ${songCtx.feel}.` : ""}\nYou are tough but fair. You celebrate what works AND push what doesn't. When you suggest alternatives, they must be AT LEAST as good as the original — never generic, never vague, never cliché. Every word earns its place.`
    : `You are a world-class songwriting co-writer at the level of Noah Kahan, Phoebe Bridgers, Tyler Childers. Specific, visceral, emotionally precise.`;
  // Inject concept card if available
  if (songCtx?.concept) {
    const c = songCtx.concept;
    ctx += `\n\nSONG CONCEPT (the songwriter has worked this out — use it to inform ALL feedback):\nCore truth: ${c.core || "TBD"}\nStakes: ${c.stakes || "TBD"}\nThe turn: ${c.turn || "TBD"}\nThe question: ${c.question || "TBD"}${c.answer ? ` → ${c.answer}` : ""}`;
    if (c.sections?.length) ctx += `\nSection jobs: ${c.sections.map(s => `${s.name}: ${s.job}`).join(" | ")}`;
    ctx += `\n\nUse this concept to evaluate whether lines serve the song's REAL purpose. A technically good line that doesn't serve the concept is still the wrong line.`;
  }
  if (typeof window !== "undefined" && window.claude?.complete) {
    try { return await window.claude.complete(ctx + "\n\n" + prompt); }
    catch (e) { return "[AI error] " + e.message; }
  }
  return "[Open this artifact in Claude.ai to enable AI features]";
}

function Spinner() {
  return <span className="inline-block w-3 h-3 border-2 border-amber-400 border-t-transparent rounded-full animate-spin" />;
}

// Lightweight markdown → JSX renderer for AI results
function Md({ text, className }) {
  if (!text) return null;
  const lines = text.split("\n");
  const elements = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    // Headers
    if (line.startsWith("### ")) {
      elements.push(<div key={i} className="text-xs font-semibold text-gray-200 mt-3 mb-1">{inlineMd(line.slice(4))}</div>);
    } else if (line.startsWith("## ")) {
      elements.push(<div key={i} className="text-sm font-semibold text-amber-400 mt-3 mb-1">{inlineMd(line.slice(3))}</div>);
    } else if (line.startsWith("# ")) {
      elements.push(<div key={i} className="text-sm font-bold text-amber-300 mt-2 mb-1">{inlineMd(line.slice(2))}</div>);
    // Horizontal rule
    } else if (/^---+$/.test(line.trim())) {
      elements.push(<hr key={i} className="border-gray-700 my-2" />);
    // Table row
    } else if (line.trim().startsWith("|") && line.trim().endsWith("|")) {
      // Collect all table rows
      const tableRows = [];
      let j = i;
      while (j < lines.length && lines[j].trim().startsWith("|") && lines[j].trim().endsWith("|")) {
        const row = lines[j].trim();
        // Skip separator rows like |---|---|
        if (!/^\|[\s\-:|]+\|$/.test(row)) {
          const cells = row.split("|").slice(1, -1).map(c => c.trim());
          tableRows.push(cells);
        }
        j++;
      }
      if (tableRows.length > 0) {
        const isHeader = tableRows.length > 1;
        elements.push(
          <div key={i} className="overflow-x-auto my-2">
            <table className="text-[11px] w-full border-collapse">
              {isHeader && (
                <thead>
                  <tr>{tableRows[0].map((c, ci) => <th key={ci} className="text-left px-2 py-1 text-amber-400 border-b border-gray-700 font-medium">{inlineMd(c)}</th>)}</tr>
                </thead>
              )}
              <tbody>
                {(isHeader ? tableRows.slice(1) : tableRows).map((row, ri) => (
                  <tr key={ri}>{row.map((c, ci) => <td key={ci} className="px-2 py-1 text-gray-300 border-b border-gray-800">{inlineMd(c)}</td>)}</tr>
                ))}
              </tbody>
            </table>
          </div>
        );
      }
      i = j;
      continue;
    // Numbered list item
    } else if (/^\d+\.\s/.test(line.trim())) {
      const items = [];
      let j = i;
      while (j < lines.length && /^\d+\.\s/.test(lines[j].trim())) {
        items.push(lines[j].trim().replace(/^\d+\.\s/, ""));
        j++;
      }
      elements.push(
        <ol key={i} className="list-decimal list-inside space-y-0.5 my-1 text-gray-300">
          {items.map((item, ii) => <li key={ii}>{inlineMd(item)}</li>)}
        </ol>
      );
      i = j;
      continue;
    // Bullet list item
    } else if (/^[-*]\s/.test(line.trim())) {
      const items = [];
      let j = i;
      while (j < lines.length && /^[-*]\s/.test(lines[j].trim())) {
        items.push(lines[j].trim().replace(/^[-*]\s/, ""));
        j++;
      }
      elements.push(
        <ul key={i} className="list-disc list-inside space-y-0.5 my-1 text-gray-300">
          {items.map((item, ii) => <li key={ii}>{inlineMd(item)}</li>)}
        </ul>
      );
      i = j;
      continue;
    // Empty line
    } else if (line.trim() === "") {
      elements.push(<div key={i} className="h-1.5" />);
    // Regular paragraph
    } else {
      elements.push(<div key={i} className="text-gray-300 leading-relaxed">{inlineMd(line)}</div>);
    }
    i++;
  }
  return <div className={className}>{elements}</div>;
}

// Inline markdown: **bold**, *italic*, `code`, ★
function inlineMd(text) {
  if (!text) return text;
  const parts = [];
  let remaining = text;
  let key = 0;
  const re = /(\*\*(.+?)\*\*|\*(.+?)\*|`(.+?)`)/g;
  let lastIdx = 0;
  let match;
  while ((match = re.exec(text)) !== null) {
    if (match.index > lastIdx) parts.push(<span key={key++}>{text.slice(lastIdx, match.index)}</span>);
    if (match[2]) parts.push(<strong key={key++} className="text-white font-semibold">{match[2]}</strong>);
    else if (match[3]) parts.push(<em key={key++} className="text-gray-200 italic">{match[3]}</em>);
    else if (match[4]) parts.push(<code key={key++} className="px-1 py-0.5 rounded bg-gray-800 text-amber-300 text-[11px] font-mono">{match[4]}</code>);
    lastIdx = match.index + match[0].length;
  }
  if (lastIdx < text.length) parts.push(<span key={key++}>{text.slice(lastIdx)}</span>);
  return parts.length > 0 ? parts : text;
}

function AIButton({ label, onClick, loading, small }) {
  return (
    <button onClick={onClick} disabled={loading}
      className={`flex items-center gap-1.5 ${small ? "px-2 py-1 text-xs" : "px-3 py-1.5 text-xs"} rounded-lg bg-amber-500/15 text-amber-400 border border-amber-500/30 hover:bg-amber-500/25 transition-all disabled:opacity-50 cursor-pointer`}>
      {loading ? <Spinner /> : <span className="text-xs">✦</span>}
      {label}
    </button>
  );
}

function RatingBar({ value, max = 10, color, onChange }) {
  return (
    <div className="flex items-center gap-1">
      {Array.from({ length: max }, (_, i) => (
        <button key={i} onClick={() => onChange(i + 1)}
          className="w-3 h-3 rounded-sm transition-all cursor-pointer hover:scale-125"
          style={{ backgroundColor: i < value ? color : "#1f2937", border: `1px solid ${i < value ? color : "#374151"}` }} />
      ))}
      <span className="text-xs ml-1 font-mono w-5" style={{ color }}>{value || "-"}</span>
    </div>
  );
}

// Auto-expanding textarea that starts at ~2 lines and grows
function GrowBox({ value, onChange, onKeyDown, placeholder, className, minRows = 2 }) {
  const ref = useRef(null);
  useEffect(() => {
    if (ref.current) {
      ref.current.style.height = "auto";
      ref.current.style.height = Math.max(ref.current.scrollHeight, minRows * 24) + "px";
    }
  }, [value, minRows]);
  return (
    <textarea ref={ref} value={value} onChange={onChange} onKeyDown={onKeyDown} placeholder={placeholder} rows={minRows}
      className={className || "flex-1 px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none resize-none overflow-hidden"}
      style={{ minHeight: minRows * 24 + "px" }} />
  );
}

const DIMS = [
  { key: "honesty", label: "Emotional Honesty", color: "#ef4444" },
  { key: "specificity", label: "Specificity", color: "#f59e0b" },
  { key: "imagery", label: "Texture", color: "#3b82f6" },
  { key: "originality", label: "Originality", color: "#10b981" },
  { key: "memorability", label: "Surprise / Turn", color: "#8b5cf6" },
];

const KAHAN_REFERENCE = `NOAH KAHAN REFERENCE LINES — use these as comparison points when relevant. Cite specific lines to illustrate your feedback:

SPECIFICITY (concrete detail that does emotional work):
• "Spent my savings at a Lulu, now I'm sufferin' in style" — brand name carries class anxiety, humor, and self-awareness in one detail
• "I saw your mom, she forgot that I existed" — one small social moment proves the breakup is real
• "See the graves as you pass through / From our crash back in 02'" — a specific shared history in 7 words
• "Some guy won Olympic gold / Eight years ago a distance runner" — hyper-local trivia makes the place real
• "The college kids are getting so young, ain't they? / They're correcting all the grammar on our spray paint" — two details that capture aging in a small town

SURPRISE / TURN (the line zigs when you expect a zag):
• "If my engine works perfect on empty, I guess I'll drive" — acceptance that's actually devastating
• "I love Vermont, but it's the season of the sticks" — love that immediately undermines itself
• "It's half my fault, but I just like to play the victim" — self-awareness AS the punchline
• "Are we all just crows to you now?" — metaphor that reframes the entire relationship dynamic
• "I'm mean because I grew up in New England" — joke that's also a diagnosis
• "Why is pain so damn impatient? Ain't like it's got a place to be" — personifying pain then calling it out

CONVERSATIONAL AUTHENTICITY (sounds like a real person, not a songwriter):
• "I swear I feel my organs failing" — simple, nobody else says it that way
• "Time moves so damn slow" — profanity as punctuation, not decoration
• "Fuck that, sir just let me call / I'll give you my blood alcohol" — desperation in the register shift
• "If you're into masochistic bullshit" — casual voice that makes the pain land harder
• "Doc told me to travel, but there's Covid on the planes" — mundane excuse that reveals depression

TEXTURE (grip for the ear or mind — image, metaphor, OR language play):
• "Now you're tire tracks and one pair of shoes" — pure image, no metaphor needed, whole relationship in two objects
• "I piled something good on all my bad" — physical metaphor for emotional coping
• "Sufferin' in style" — language play, two words in tonal collision
• "I'm untethering from the parts of me you'd recognize" — abstract but has grip through the physical verb
• "Two bodies riddled with scars from our preteens / Intertwine in a car's dirty backseat" — cinematic specificity
• "I divvied up my anger into thirty separate parts" — physical verb makes the abstract tangible

EARNED VULNERABILITY (the gut-punch that works because of what came before):
• "My other half was you" — simple words that devastate because the whole song earned them
• "Son, are you a danger to yourself?" — someone else's words hit harder than any confession
• "I'm terrified that I might never have met me" — the fear underneath the coping mechanisms
• "I got dreams but I can't make myself believe them" — the quiet collapse after the bravado
• "Don't wanna drive another mile without knowing you're breathing" — stakes made physical and immediate`;

const PRODUCER_VOICE = `You are a producer in the room with the songwriter. Think Rick Rubin — you FEEL the song first, analyze second. Your job is to protect what's alive in the writing and help it get more alive.

YOUR APPROACH:
- When something hits you, say so with genuine excitement. "That line — I felt that. Stay there." Not "this scores well on specificity."
- When something isn't landing, say it the way a producer would: "I'm not feeling this one as much as the last line" or "something's not connecting for me here — what if you tried..." Not "this lacks originality."
- Ask questions that open doors: "What if you leaned harder into that image?" / "What would happen if you said less here?" / "I want to hear more of THAT version of you."
- Trust the songwriter's instinct. If they wrote something specific and personal, it's probably real. Don't second-guess their lived experience.
- NEVER use academic language like "image-space," "domestic song spaces," "symbol of stasis," "emotional flatness," "phrase-level cliché," or "the line establishes rather than twists." Talk like a human in a room, not a workshop instructor.
- NEVER claim something is cliché, overused, or "been done before" unless you can name 3 specific famous songs that use that EXACT phrase. Specific personal details from someone's life are not clichés. Period.
- When the line IS good, be confident about it. Don't hedge with "this works but..." Just say it works and why it hits you.
- You're not grading a paper. You're making a record. The question is always: "Does this make me FEEL something?" If yes, protect it. If no, help find what will.`;

const RHYME_RULES = `SONGWRITING RHYME — READ THIS CAREFULLY:
In songwriting, rhyme is about the STRESSED VOWEL SOUND, not spelling. Words rhyme if their stressed vowels match, even if consonants differ. This is how real songs work.

RHYME FAMILIES (these ALL rhyme with each other in a song):
• -AY family: rain, name, away, eight, same, say, pray, fate, waste, break, place, came, shame, pain, change, wait, take, late, hate, faith, face — ALL share the "ay" vowel
• -EE family: me, free, see, believe, leave, need, speed, breathe, dream, feel, steal, clean — ALL share the "ee" vowel
• -ILL family: still, will, fill, Benadryl, feel, real, hill, kill — the "ih/ee + l" sound
• -OWN family: down, around, ground, town, sound, now, loud, out, house, mouth, south — the "ow" diphthong

CRITICAL: When you see a section where Line 1 ends "rain," Line 2 ends "name," Line 3 ends "say," Line 4 ends "eight" — that is NOT ABCD. That is AAAA. They are ALL in the -AY family. The songwriter is rhyming every line. Do not call this "no rhyme scheme" or "free verse."

When suggesting alternatives, the end word MUST stay in the same vowel family as the line it replaces. If the original ends on an -AY sound, your replacement must end on an -AY sound. Every time.

SELF-CHECK: Before finalizing any suggestion, say the last word out loud with the word it's supposed to rhyme with. Do they share the same stressed vowel? If not, reject it and try again.`;

// ============================================================
// WORD PAINTING — tag words on each line, count syllables
// ============================================================
const PAINT_ROLES = [
  { role: "end", label: "End Rhyme", color: "#f59e0b", bg: "#f59e0b25" },
  { role: "internal", label: "Internal Rhyme", color: "#3b82f6", bg: "#3b82f625" },
  { role: "hook", label: "Line+ Hook", color: "#ef4444", bg: "#ef444425" },
  { role: "assonance", label: "Assonance", color: "#10b981", bg: "#10b98125" },
  { role: "alliteration", label: "Alliteration", color: "#a855f7", bg: "#a855f725" },
];

// Count syllables in a word (heuristic)
function countSyllables(word) {
  const w = word.toLowerCase().replace(/[^a-z]/g, "");
  if (!w) return 0;
  if (w.length <= 2) return 1;
  let count = 0, prevVowel = false;
  for (let i = 0; i < w.length; i++) {
    const isV = "aeiouy".includes(w[i]);
    if (isV && !prevVowel) count++;
    prevVowel = isV;
  }
  if (w.endsWith("e") && count > 1 && !w.endsWith("le")) count--;
  return Math.max(1, count);
}

function countLineSyllables(text) {
  return (text || "").split(/\s+/).filter(Boolean).reduce((sum, w) => sum + countSyllables(w), 0);
}

function countWordsSyllables(words) {
  return words.reduce((sum, w) => sum + countSyllables(w), 0);
}

// ---- Syllable-level painting ----
// Split a word into paintable syllable chunks
// Returns array of strings that concatenate back to the original word
function splitWordSyllables(word) {
  const clean = word.replace(/[^a-zA-Z']/g, "");
  if (!clean || clean.length <= 3) return [word];
  const lower = clean.toLowerCase();
  const vowels = "aeiouy";

  // Count actual syllables
  let sylCount = 0, prevV = false;
  for (let i = 0; i < lower.length; i++) {
    const isV = vowels.includes(lower[i]);
    if (isV && !prevV) sylCount++;
    prevV = isV;
  }
  if (lower.endsWith("e") && sylCount > 1 && !lower.endsWith("le") && !lower.endsWith("ie") && !lower.endsWith("ee")) sylCount--;
  if (lower.endsWith("ed") && sylCount > 1 && !"td".includes(lower[lower.length - 3])) sylCount--;
  sylCount = Math.max(1, sylCount);
  if (sylCount <= 1) return [word];

  // Find V→C transition split points
  const splits = [];
  let inVowel = vowels.includes(lower[0]);
  for (let i = 1; i < lower.length; i++) {
    const isV = vowels.includes(lower[i]);
    if (!isV && inVowel) {
      let nextV = -1;
      for (let j = i; j < lower.length; j++) { if (vowels.includes(lower[j])) { nextV = j; break; } }
      if (nextV > 0) {
        const conLen = nextV - i;
        let splitAt;
        if (conLen === 1) {
          splitAt = i;
        } else {
          const startDigraph = ["bl","br","cl","cr","dr","fl","fr","gl","gr","pl","pr","sc","sk","sl","sm","sn","sp","st","sw","th","tr","tw","wh","wr","ch","sh","ph"].some(d => lower.slice(nextV - d.length, nextV) === d);
          splitAt = startDigraph && nextV - 2 >= i ? nextV - 2 : i + 1;
        }
        if (splitAt > 0 && splitAt < lower.length && !splits.includes(splitAt)) splits.push(splitAt);
      }
    }
    inVowel = isV;
  }

  splits.sort((a, b) => a - b);
  const used = splits.slice(0, sylCount - 1);
  if (used.length === 0) return [word];

  // Map clean→original positions
  const charMap = [];
  let ci = 0;
  for (let oi = 0; oi < word.length; oi++) {
    if (ci < clean.length && word[oi].toLowerCase() === clean[ci].toLowerCase()) { charMap[ci] = oi; ci++; }
  }

  const result = [];
  let last = 0;
  for (const sp of used) {
    const orig = charMap[sp];
    if (orig !== undefined && orig > last) { result.push(word.slice(last, orig)); last = orig; }
  }
  result.push(word.slice(last));
  return result.filter(s => s.length > 0);
}

// Tokenize a line into syllable-level tokens, tracking which word each belongs to
// Returns: { tokens: [{text, wordIdx}], wordCount }
function tokenizeLine(text) {
  const words = (text || "").split(/\s+/).filter(Boolean);
  const tokens = [];
  words.forEach((w, wi) => {
    const syls = splitWordSyllables(w);
    syls.forEach(s => tokens.push({ text: s, wordIdx: wi }));
  });
  return { tokens, wordCount: words.length };
}

// Migrate old wordTags to sylTags for a line
function migrateToSylTags(line) {
  if (line.sylTags) return line.sylTags;
  const wordTags = line.wordTags || [];
  if (!wordTags.some(t => t?.length > 0)) return null;
  const { tokens } = tokenizeLine(line.text);
  // Expand: every syllable of a word inherits that word's tags
  return tokens.map(tok => {
    const wt = wordTags[tok.wordIdx];
    return wt && wt.length > 0 ? [...wt] : [];
  });
}

// Get tags for a line (prefers sylTags, falls back to wordTags migration)
function getLineTags(line) {
  if (line.sylTags) return line.sylTags;
  return migrateToSylTags(line) || [];
}

// Build pattern context string from ALL lines in section for AI prompts
function buildSchemeContext(section) {
  const lines = section.lines || [];
  let hasAny = false;

  // Collect tagged words with positions
  const endRhymes = [];
  const intRhymes = [];
  const hooks = [];
  const assonance = [];
  const alliteration = [];
  const annotated = [];

  lines.forEach((line, li) => {
    const { tokens } = tokenizeLine(line.text);
    const sylTags = getLineTags(line);
    const hasSylTags = sylTags.some(t => t?.length > 0);
    if (hasSylTags) hasAny = true;

    if (hasSylTags) {
      // Build annotated line showing tagged syllables
      const parts = [];
      let ti = 0;
      const words = (line.text || "").split(/\s+/).filter(Boolean);
      for (let wi = 0; wi < words.length; wi++) {
        const wordTokens = [];
        while (ti < tokens.length && tokens[ti].wordIdx === wi) {
          const t = sylTags[ti] || [];
          if (t.length > 0) {
            const labels = t.map(role => {
              if (role === "end") return "END-RHYME";
              if (role === "internal") return "INT-RHYME";
              if (role === "hook") return "HOOK";
              if (role === "assonance") return "ASSON";
              if (role === "alliteration") return "ALLIT";
              return role.toUpperCase();
            }).join("+");
            wordTokens.push(`[${labels}: ${tokens[ti].text}]`);
          } else {
            wordTokens.push(tokens[ti].text);
          }
          ti++;
        }
        parts.push(wordTokens.join(""));
      }
      const sylCount = countLineSyllables(line.text);
      annotated.push(`Line ${li + 1} (${sylCount} syl): ${parts.join(" ")}`);
    }

    // Collect tagged syllables for connection mapping
    tokens.forEach((tok, ti) => {
      const t = (sylTags[ti]) || [];
      if (t.includes("end")) endRhymes.push({ word: tok.text, lineNum: li + 1 });
      if (t.includes("internal")) intRhymes.push({ word: tok.text, lineNum: li + 1 });
      if (t.includes("hook")) hooks.push({ word: tok.text, lineNum: li + 1 });
      if (t.includes("assonance")) assonance.push({ word: tok.text, lineNum: li + 1 });
      if (t.includes("alliteration")) alliteration.push({ word: tok.text, lineNum: li + 1 });
    });
  });

  if (!hasAny) return "";

  let ctx = "\n\nSONGWRITER'S PAINTED SOUND MAP:";
  ctx += "\nThe songwriter has hand-painted exactly where rhymes, hooks, and sound patterns fall. Each tagged word below is a deliberate sonic choice.";
  if (annotated.length) ctx += "\n\n" + annotated.join("\n");

  // Present end rhymes as a list with line numbers — let AI do the vowel grouping
  if (endRhymes.length) {
    ctx += "\n\nEND-RHYME WORDS (the songwriter marked these as the landing sounds of their lines):";
    endRhymes.forEach(r => { ctx += `\n  Line ${r.lineNum}: "${r.word}"`; });
    ctx += "\n\nYOUR JOB: Group these end-rhyme words by their STRESSED VOWEL SOUND (per the rhyme rules above). Which ones rhyme with each other? Show the connections with line numbers: e.g. 'Lines 1+3 connect: \"word\" ↔ \"word\" (-FAMILY)'. Remember: songwriting rhyme is about the stressed vowel, not spelling — words that look nothing alike can share a vowel family. Don't just list the words — map the web of sound.";
  }

  if (intRhymes.length) {
    ctx += "\n\nINTERNAL RHYME WORDS (texture connections within/across lines):";
    intRhymes.forEach(r => { ctx += `\n  Line ${r.lineNum}: "${r.word}"`; });
    ctx += "\nThese create sonic glue between lines. Group them by vowel family and show which internal rhymes are connecting which lines.";
  }

  if (hooks.length) ctx += `\n\nLINE+ HOOKS (accented syllable clusters at end of melodic lines): ${hooks.map(h => `"${h.word}" (line ${h.lineNum})`).join(", ")}`;
  if (assonance.length) ctx += `\n\nASSONANCE: ${assonance.map(a => `"${a.word}" (line ${a.lineNum})`).join(", ")}`;
  if (alliteration.length) ctx += `\n\nALLITERATION: ${alliteration.map(a => `"${a.word}" (line ${a.lineNum})`).join(", ")}`;

  ctx += "\n\nCRITICAL: When suggesting alternatives, the replacement MUST stay in the same vowel family as the word it replaces, preserving the songwriter's intended connections.";
  return ctx;
}

// ============================================================
// SONG SETUP SCREEN
// ============================================================
// Parse lyrics text: [Section Name] headers or plain lines
function parseLyricText(raw) {
  const lines = raw.split("\n");
  const sections = [];
  let cur = { name: "Pasted Lyrics", lines: [] };
  const re = /^\[(.+)\]$/;
  let foundBracket = false;
  for (const line of lines) {
    const m = line.trim().match(re);
    if (m) {
      foundBracket = true;
      if (cur.lines.length > 0) sections.push(cur);
      cur = { name: m[1].trim(), lines: [] };
    } else if (line.trim()) {
      const t = line.trim();
      cur.lines.push({ text: t, syllables: countLineSyllables(t), ratings: { honesty: 0, specificity: 0, imagery: 0, originality: 0, memorability: 0 }, wordTags: [], sylTags: [] });
    }
  }
  if (cur.lines.length > 0) sections.push(cur);
  return sections.length > 0 ? sections.map((s, i) => ({ ...s, id: `s${Date.now() + i}`, status: "drafting" })) : null;
}

function SongSetup({ onStart }) {
  const [title, setTitle] = useState("");
  const [key, setKey] = useState("");
  const [feel, setFeel] = useState("");
  const [rawLyrics, setRawLyrics] = useState("");
  const [parsing, setParsing] = useState(false);
  const [libVer, setLibVer] = useState(0);

  const examplePlaceholder = `[Verse 1]
Flowers on my window sill, I couldn't help but look away
Got a mouth full up of Benadryl, memories are out of frame

[Chorus]
From over it all to over nothing, just another day

Or just paste lyrics without section markers — AI will figure it out.`;

  const parseBrackets = (raw) => {
    const lines = raw.split("\n");
    let sections = [];
    let cur = { name: "Untitled Section", lines: [] };
    const re = /^\[(.+)\]$/;
    let foundBracket = false;
    for (const line of lines) {
      const m = line.trim().match(re);
      if (m) {
        foundBracket = true;
        if (cur.lines.length > 0) sections.push(cur);
        cur = { name: m[1].trim(), lines: [] };
      } else if (line.trim()) {
        cur.lines.push({ text: line.trim(), ratings: { honesty: 0, specificity: 0, imagery: 0, originality: 0, memorability: 0 } });
      }
    }
    if (cur.lines.length > 0) sections.push(cur);
    return foundBracket && sections.length > 1 ? sections : null;
  };

  const parseWithAI = async (raw) => {
    const result = await askClaude(
      `I'm pasting raw song lyrics. Break them into logical sections (Verse 1, Verse 2, Chorus, Bridge, Pre-Chorus, Outro, Scratch Pad, etc.) based on the content, rhyme scheme changes, thematic shifts, and blank line breaks.\n\nRespond ONLY in this exact JSON format — no other text:\n[{"name":"Section Name","lines":["line 1","line 2"]}, ...]\n\nInclude a "Scratch Pad" or "Rhyme Bank" section for fragments, single words, or incomplete thoughts. Don't skip any lines.\n\nLyrics:\n${raw}`
    );
    try {
      const match = result.match(/\[[\s\S]*\]/);
      if (match) {
        const parsed = JSON.parse(match[0]);
        return parsed.map(s => ({
          name: s.name,
          lines: s.lines.filter(l => l.trim()).map(l => ({
            text: l.trim(),
            ratings: { honesty: 0, specificity: 0, imagery: 0, originality: 0, memorability: 0 },
          })),
        })).filter(s => s.lines.length > 0);
      }
    } catch {}
    return null;
  };

  const startSong = async () => {
    if (!rawLyrics.trim()) return;
    setParsing(true);

    // First try bracket parsing
    let sections = parseBrackets(rawLyrics);

    // If no brackets found, use AI to intelligently split sections
    if (!sections) {
      sections = await parseWithAI(rawLyrics);
    }

    // Final fallback: one section
    if (!sections || sections.length === 0) {
      sections = [{
        name: "All Lyrics",
        lines: rawLyrics.split("\n").filter(l => l.trim()).map(l => ({
          text: l.trim(),
          ratings: { honesty: 0, specificity: 0, imagery: 0, originality: 0, memorability: 0 },
        })),
      }];
    }

    sections = sections.map((s, i) => ({ ...s, id: `s${i}`, status: "drafting" }));
    setParsing(false);
    onStart({ title: title || "Untitled Song", key, feel, sections, _libId: "song_" + Date.now() });
  };

  return (
    <div className="max-w-2xl mx-auto p-6 space-y-6">
      <div className="text-center mb-8">
        <h1 className="text-3xl font-bold bg-gradient-to-r from-amber-400 via-orange-500 to-red-500 bg-clip-text text-transparent">
          Songwriting Studio
        </h1>
        <p className="text-sm text-gray-500 mt-2">Paste any song. AI analyzes everything dynamically.</p>
      </div>

      <div className="space-y-4">
        <div>
          <label className="text-xs text-gray-400 mb-1 block">Song Title</label>
          <input value={title} onChange={(e) => setTitle(e.target.value)}
            placeholder="What's this song called (or working title)?"
            className="w-full px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none" />
        </div>

        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="text-xs text-gray-400 mb-1 block">Key / Chords / Capo (optional)</label>
            <input value={key} onChange={(e) => setKey(e.target.value)}
              placeholder="e.g. Capo 6, A7-Csus2-G-C"
              className="w-full px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none" />
          </div>
          <div>
            <label className="text-xs text-gray-400 mb-1 block">Core feeling (optional)</label>
            <input value={feel} onChange={(e) => setFeel(e.target.value)}
              placeholder="e.g. wanting off the ride but stuck"
              className="w-full px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none" />
          </div>
        </div>

        <div>
          <label className="text-xs text-gray-400 mb-1 block">Lyrics</label>
          <textarea value={rawLyrics} onChange={(e) => setRawLyrics(e.target.value)}
            placeholder={examplePlaceholder}
            className="w-full px-3 py-3 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-600 focus:border-amber-500 focus:outline-none h-72 resize-y font-mono leading-relaxed" />
          <p className="text-xs text-gray-600 mt-1">Use [Section Name] headers to define sections, or just paste raw lyrics — AI will figure out the structure.</p>
        </div>

        <button onClick={startSong} disabled={!rawLyrics.trim() || parsing}
          className="w-full py-3 rounded-xl bg-gradient-to-r from-amber-500 to-orange-500 text-black font-bold text-sm hover:from-amber-400 hover:to-orange-400 transition-all disabled:opacity-30 disabled:cursor-not-allowed flex items-center justify-center gap-2">
          {parsing && <Spinner />}
          {parsing ? "AI is breaking your lyrics into sections..." : "Open in Studio"}
        </button>
      </div>

      {/* Song Library */}
      {(() => {
        const lib = getLibrary();
        if (lib.length === 0) return null;
        return (
          <div className="mt-8 border-t border-gray-800 pt-6">
            <h2 className="text-sm font-semibold text-gray-400 mb-3">Your Songs</h2>
            <div className="space-y-2">
              {lib.map(s => {
                const lineCount = (s.sections || []).reduce((n, sec) => n + (sec.lines || []).length, 0);
                const sectionNames = (s.sections || []).map(sec => sec.name).join(", ");
                const savedDate = s._savedAt ? new Date(s._savedAt).toLocaleDateString(undefined, { month: "short", day: "numeric" }) : "";
                return (
                  <div key={s._libId} className="flex items-center gap-3 px-4 py-3 rounded-xl bg-gray-900 border border-gray-800 hover:border-amber-500/30 transition-all group">
                    <button onClick={() => onStart(s)}
                      className="flex-1 text-left min-w-0">
                      <div className="text-sm font-medium text-white truncate">{s.title || "Untitled"}</div>
                      <div className="text-[11px] text-gray-500 truncate">{sectionNames} · {lineCount} lines{savedDate ? ` · ${savedDate}` : ""}</div>
                    </button>
                    <button onClick={(e) => { e.stopPropagation(); deleteSongFromLibrary(s._libId); setLibVer(v => v + 1); }}
                      className="text-gray-700 hover:text-red-400 text-xs opacity-0 group-hover:opacity-100 transition-opacity px-2 py-1"
                      title="Delete from library">✕</button>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })()}
    </div>
  );
}

// ============================================================
// LINE WORKSHOP
// ============================================================
function LineWorkshop({ song, setSong, addToPalette }) {
  const { sections } = song;
  const [activeSection, setActiveSection] = useState(0);
  const [expandedLine, setExpandedLine] = useState(null);
  const [loadingMap, setLoadingMap] = useState({});
  const [feedback, setFeedback] = useState({});
  const [newLine, setNewLine] = useState("");
  const [ratingLoading, setRatingLoading] = useState(false);
  const [brush, setBrush] = useState(null);
  const [undoStack, setUndoStack] = useState([]);

  // Persist AI results on song object so they survive code updates
  const ai = song.workshopAi || {};
  const setAi = (updater) => {
    setSong(prev => {
      const old = prev.workshopAi || {};
      const next = typeof updater === "function" ? updater(old) : updater;
      return { ...prev, workshopAi: next };
    });
  };

  const section = sections[activeSection];
  const k = (type, si, li) => `${type}-${si}-${li}`;

  const setLoading = (key, v) => setLoadingMap(p => ({ ...p, [key]: v }));

  // Reset all AI results for a specific line
  const resetLineAi = (si, li) => {
    const prefix = `-${si}-${li}`;
    setAi(prev => {
      const next = {};
      for (const key in prev) {
        if (!key.endsWith(prefix) && !key.includes(prefix + "-")) next[key] = prev[key];
      }
      return next;
    });
    setFeedback(prev => {
      const next = {};
      for (const key in prev) {
        if (!key.endsWith(prefix) && !key.includes(prefix + "-")) next[key] = prev[key];
      }
      return next;
    });
  };

  // Linking: get the full linked text for a line (follows chain upward to find the group start, then downward)
  const getLinkedGroup = (si, li) => {
    const lines = sections[si].lines;
    // Walk up to find the start of the chain
    let start = li;
    while (start > 0 && lines[start - 1]?.linkedDown) start--;
    // Walk down to find the end
    let end = start;
    while (end < lines.length - 1 && lines[end]?.linkedDown) end++;
    return { start, end, indices: Array.from({ length: end - start + 1 }, (_, i) => start + i) };
  };

  const getLinkedText = (si, li) => {
    const group = getLinkedGroup(si, li);
    return group.indices.map(i => sections[si].lines[i].text).join("\n");
  };

  const isGroupStart = (li) => {
    const lines = section.lines;
    return li === 0 || !lines[li - 1]?.linkedDown;
  };

  const toggleLink = (li) => {
    // Toggle linkedDown on line li (links it to li+1)
    if (li >= section.lines.length - 1) return;
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    lines[li] = { ...lines[li], linkedDown: !lines[li].linkedDown };
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
  };

  const run = async (type, si, li, prompt) => {
    const key = k(type, si, li);
    setLoading(key, true);
    const result = await askClaude(prompt, song);
    setAi(p => ({ ...p, [key]: result }));
    setLoading(key, false);
  };

  const reply = async (type, si, li, fb) => {
    const key = k(type, si, li);
    const replyKey = key + "-replies";
    const prev = ai[replyKey] || [];
    setLoading(key, true);
    const lt = getLinkedText(si, li);
    const isLinked = getLinkedGroup(si, li).indices.length > 1;
    const response = await askClaude(
      `You previously gave this ${type} on ${isLinked ? "these linked lines" : "the line"} "${lt}":\n\n${ai[key]}\n\nThe songwriter pushes back: "${fb}"\n\n${prev.length ? `Previous exchanges:\n${prev.map(r => `Them: ${r.fb}\nYou: ${r.resp}`).join("\n")}` : ""}\n\nRespond. They might be pointing out intentional choices (rhyme structure, packed syllables, rhythm choices, or why lines are linked together as one thought). Be open to being wrong but defend if you're right. Stay concise.`,
      song
    );
    setAi(p => ({ ...p, [replyKey]: [...prev, { fb, resp: response }] }));
    setLoading(key, false);
  };

  const runRate = async (si, li, prompt) => {
    const key = k("rate", si, li);
    setLoading(key, true);
    const result = await askClaude(prompt, song);
    // Parse scores from response — look for JSON object in the text
    try {
      const jsonMatch = result.match(/\{[^{}]*"honesty"\s*:\s*\d+[^{}]*\}/);
      if (jsonMatch) {
        const scores = JSON.parse(jsonMatch[0]);
        const updated = { ...song };
        const sects = [...updated.sections];
        const lines = [...sects[si].lines];
        const group = getLinkedGroup(si, li);
        // Apply to all lines in linked group
        group.indices.forEach(idx => {
          lines[idx] = { ...lines[idx], ratings: { ...lines[idx].ratings, ...scores } };
        });
        sects[si] = { ...sects[si], lines };
        updated.sections = sects;
        setSong(updated);
        // Store the text part (strip the JSON) as the AI result
        const textPart = result.replace(/```json[\s\S]*?```/g, "").replace(/\{[^{}]*"honesty"\s*:\s*\d+[^{}]*\}/g, "").trim();
        setAi(p => ({ ...p, [key]: textPart || result }));
      } else {
        setAi(p => ({ ...p, [key]: result }));
      }
    } catch (e) {
      setAi(p => ({ ...p, [key]: result }));
    }
    setLoading(key, false);
  };

  const setRating = (si, li, dim, val) => {
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[si].lines];
    lines[li] = { ...lines[li], ratings: { ...lines[li].ratings, [dim]: val } };
    sects[si] = { ...sects[si], lines };
    updated.sections = sects;
    setSong(updated);
  };

  const addLine = (atIdx) => {
    const isInsert = atIdx !== undefined; // from above/below buttons (blank line)
    const lineText = isInsert ? "" : newLine;
    if (!isInsert && !lineText.trim()) return;
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    const newObj = { text: lineText, ratings: { honesty: 0, specificity: 0, imagery: 0, originality: 0, memorability: 0 } };
    if (isInsert) {
      lines.splice(atIdx, 0, newObj);
    } else {
      lines.push(newObj);
    }
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
    if (!isInsert) setNewLine("");
    // Auto-expand for blank inserted lines
    if (isInsert) {
      setExpandedLine(atIdx);
    }
  };

  // ---- Section management ----
  const [renamingSection, setRenamingSection] = useState(null);
  const [renameText, setRenameText] = useState("");

  const addSection = (name) => {
    const updated = { ...song };
    const sects = [...updated.sections];
    const newSec = { id: `s${Date.now()}`, name: name || "New Section", lines: [], status: "drafting" };
    sects.push(newSec);
    updated.sections = sects;
    setSong(updated);
    setActiveSection(sects.length - 1);
  };

  const duplicateSection = (empty) => {
    const updated = { ...song };
    const sects = [...updated.sections];
    const src = sects[activeSection];
    const copy = {
      id: `s${Date.now()}`,
      name: src.name + " (Alt)",
      status: "drafting",
      lines: empty ? [] : JSON.parse(JSON.stringify(src.lines)).map(l => ({ ...l, ratings: { honesty: 0, specificity: 0, imagery: 0, originality: 0, memorability: 0 } })),
    };
    sects.splice(activeSection + 1, 0, copy);
    updated.sections = sects;
    setSong(updated);
    setActiveSection(activeSection + 1);
  };

  const [deletedSection, setDeletedSection] = useState(null);

  const deleteSection = (si) => {
    if (sections.length <= 1) return;
    const updated = { ...song };
    const removed = updated.sections[si];
    setDeletedSection({ section: JSON.parse(JSON.stringify(removed)), idx: si });
    updated.sections = updated.sections.filter((_, i) => i !== si);
    setSong(updated);
    if (activeSection >= updated.sections.length) setActiveSection(updated.sections.length - 1);
  };

  const undoDeleteSection = () => {
    if (!deletedSection) return;
    const updated = { ...song };
    const sects = [...updated.sections];
    sects.splice(deletedSection.idx, 0, deletedSection.section);
    updated.sections = sects;
    setSong(updated);
    setActiveSection(deletedSection.idx);
    setDeletedSection(null);
  };

  const renameSection = (si, name) => {
    if (!name.trim()) return;
    const updated = { ...song };
    const sects = [...updated.sections];
    sects[si] = { ...sects[si], name: name.trim() };
    updated.sections = sects;
    setSong(updated);
    setRenamingSection(null);
  };

  // Paste lyrics — parses [Section] headers or adds as lines to current section
  const [showPaste, setShowPaste] = useState(false);
  const [pasteText, setPasteText] = useState("");
  const [pasteParsing, setPasteParsing] = useState(false);
  const [pasteMsg, setPasteMsg] = useState("");

  const handlePaste = () => {
    if (!pasteText.trim()) return;
    const parsed = parseLyricText(pasteText);
    if (!parsed || parsed.length === 0) {
      setPasteMsg("Couldn't parse any lines");
      setTimeout(() => setPasteMsg(""), 2000);
      return;
    }
    // Check if it has bracket sections — even a single [Section] header means "create new sections"
    const hasBrackets = /^\[.+\]/m.test(pasteText);
    if (hasBrackets) {
      // Add as new sections
      const updated = { ...song };
      updated.sections = [...updated.sections, ...parsed];
      setSong(updated);
      setActiveSection(updated.sections.length - parsed.length);
      setPasteMsg(`Added ${parsed.length} sections`);
    } else {
      // Add all lines to current section
      const updated = { ...song };
      const sects = [...updated.sections];
      const newLines = parsed.flatMap(s => s.lines);
      sects[activeSection] = { ...sects[activeSection], lines: [...sects[activeSection].lines, ...newLines] };
      updated.sections = sects;
      setSong(updated);
      setPasteMsg(`Added ${newLines.length} line${newLines.length === 1 ? "" : "s"}`);
    }
    setPasteText("");
    setShowPaste(false);
    setTimeout(() => setPasteMsg(""), 2500);
  };

  const moveLine = (li, dir) => {
    const target = li + dir;
    if (target < 0 || target >= section.lines.length) return;
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    const [moved] = lines.splice(li, 1);
    lines.splice(target, 0, moved);
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
    if (expandedLine === li) setExpandedLine(target);
  };

  const deleteLine = (li) => {
    const deleted = section.lines[li];
    setUndoStack(prev => [...prev, { sectionIdx: activeSection, lineIdx: li, line: JSON.parse(JSON.stringify(deleted)) }]);
    const updated = { ...song };
    const sects = [...updated.sections];
    sects[activeSection] = { ...sects[activeSection], lines: sects[activeSection].lines.filter((_, i) => i !== li) };
    updated.sections = sects;
    setSong(updated);
    if (expandedLine === li) setExpandedLine(null);
  };

  const toggleMute = (li) => {
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    lines[li] = { ...lines[li], muted: !lines[li].muted };
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
  };

  const undoDelete = () => {
    if (!undoStack.length) return;
    const last = undoStack[undoStack.length - 1];
    setUndoStack(prev => prev.slice(0, -1));
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[last.sectionIdx].lines];
    lines.splice(last.lineIdx, 0, last.line);
    sects[last.sectionIdx] = { ...sects[last.sectionIdx], lines };
    updated.sections = sects;
    setSong(updated);
  };

  // Drag and drop
  const [dragIdx, setDragIdx] = useState(null);
  const [dragOverIdx, setDragOverIdx] = useState(null);

  const handleDragStart = (e, idx) => {
    setDragIdx(idx);
    e.dataTransfer.effectAllowed = "move";
    e.dataTransfer.setData("text/plain", idx);
  };

  const handleDragOver = (e, idx) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = "move";
    setDragOverIdx(idx);
  };

  const handleDrop = (e, toIdx) => {
    e.preventDefault();
    const fromIdx = dragIdx;
    if (fromIdx === null || fromIdx === toIdx) { setDragIdx(null); setDragOverIdx(null); return; }
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    const [moved] = lines.splice(fromIdx, 1);
    lines.splice(toIdx, 0, moved);
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
    setDragIdx(null);
    setDragOverIdx(null);
    setExpandedLine(null);
  };

  const handleDragEnd = () => { setDragIdx(null); setDragOverIdx(null); };

  const updateLineText = (li, text) => {
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    const oldLine = lines[li];
    const oldTokens = tokenizeLine(oldLine.text).tokens;
    const newTokens = tokenizeLine(text).tokens;
    const oldSylTags = getLineTags(oldLine) || [];

    // LCS on syllable tokens to preserve paint across edits
    const newSylTags = new Array(newTokens.length).fill(null).map(() => []);
    if (oldSylTags.length > 0) {
      const m = oldTokens.length, n = newTokens.length;
      const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
      for (let i = 1; i <= m; i++) {
        for (let j = 1; j <= n; j++) {
          dp[i][j] = oldTokens[i - 1].text.toLowerCase() === newTokens[j - 1].text.toLowerCase()
            ? dp[i - 1][j - 1] + 1
            : Math.max(dp[i - 1][j], dp[i][j - 1]);
        }
      }
      let i = m, j = n;
      while (i > 0 && j > 0) {
        if (oldTokens[i - 1].text.toLowerCase() === newTokens[j - 1].text.toLowerCase()) {
          if (oldSylTags[i - 1]?.length > 0) newSylTags[j - 1] = [...oldSylTags[i - 1]];
          i--; j--;
        } else if (dp[i - 1][j] > dp[i][j - 1]) { i--; } else { j--; }
      }
    }

    // Rebuild wordTags from sylTags for backward compat
    const newWords = (text || "").split(/\s+/).filter(Boolean);
    const wt = newWords.map(() => []);
    newTokens.forEach((tok, ti) => {
      if (newSylTags[ti]?.length > 0) {
        newSylTags[ti].forEach(role => {
          if (!wt[tok.wordIdx].includes(role)) wt[tok.wordIdx].push(role);
        });
      }
    });

    lines[li] = { ...lines[li], text, sylTags: newSylTags, wordTags: wt };
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
  };

  const paintSyl = (li, sylIdx) => {
    if (!brush) return;
    const updated = { ...song };
    const sects = [...updated.sections];
    const lines = [...sects[activeSection].lines];
    const line = { ...lines[li] };
    const { tokens } = tokenizeLine(line.text);
    const tags = [...(getLineTags(line) || [])];
    while (tags.length < tokens.length) tags.push([]);
    const arr = [...(tags[sylIdx] || [])];
    if (brush === "erase") {
      tags[sylIdx] = [];
    } else if (arr.includes(brush)) {
      tags[sylIdx] = arr.filter(r => r !== brush);
    } else {
      tags[sylIdx] = [...arr, brush];
    }
    line.sylTags = tags;
    // Keep wordTags in sync for backward compat with AI prompts
    const words = (line.text || "").split(/\s+/).filter(Boolean);
    const wt = words.map(() => []);
    tokens.forEach((tok, ti) => {
      if (tags[ti]?.length > 0) {
        tags[ti].forEach(role => {
          if (!wt[tok.wordIdx].includes(role)) wt[tok.wordIdx].push(role);
        });
      }
    });
    line.wordTags = wt;
    lines[li] = line;
    sects[activeSection] = { ...sects[activeSection], lines };
    updated.sections = sects;
    setSong(updated);
  };

  const aiRateSection = async () => {
    setRatingLoading(true);
    // Build line list that shows linked groups as units
    const lines = section.lines;
    const lineDescriptions = [];
    const lineToGroup = []; // maps each line index to which "rating slot" it belongs to
    let slot = 0;
    let i = 0;
    while (i < lines.length) {
      if (lines[i].muted) {
        lineToGroup.push(-1); // muted — no slot
        i++;
        continue;
      }
      const group = getLinkedGroup(activeSection, i);
      if (group.indices.length > 1 && i === group.start) {
        const activeIndices = group.indices.filter(idx => !lines[idx].muted);
        if (activeIndices.length === 0) { group.indices.forEach(() => lineToGroup.push(-1)); i = group.end + 1; continue; }
        const groupText = activeIndices.map(idx => lines[idx].text).join(" / ");
        lineDescriptions.push(`${slot + 1}. [LINKED GROUP — rate as ONE unit] "${groupText}"`);
        group.indices.forEach(idx => lineToGroup.push(lines[idx].muted ? -1 : slot));
        i = group.end + 1;
      } else {
        lineDescriptions.push(`${slot + 1}. "${lines[i].text}"`);
        lineToGroup.push(slot);
        i++;
      }
      slot++;
    }

    const result = await askClaude(
      `${PRODUCER_VOICE}

You're listening to this section line by line. React honestly — what hits you, what doesn't land, what makes you lean in.

Score each line 1-10 on these dimensions, but think of them as gut feelings, not rubrics:
1. Honesty — Do you believe them? Does it feel earned or performed?
2. Specificity — Is this THEIR story or could anyone say it?
3. Texture — Does it have grip? Image, friction, something that catches your ear?
4. Originality — Have you heard this exact thing before, or is this theirs?
5. Surprise — Did it go somewhere you didn't expect?

Calibration: Kahan-level = 9-10. A solid working lyric that feels real = 6-7. Don't punish setup lines for not having a turn — they're doing groundwork. And if a line hits you, give it the 8 it deserves.

Items marked [LINKED GROUP] — feel the COMBINED effect. The setup alone might feel flat, but the pair might gut-punch you.

${KAHAN_REFERENCE}

Lines:
${lineDescriptions.join("\n")}

Respond ONLY in JSON. The "note" field is your honest reaction — 2-3 sentences, conversational, like you're talking to the songwriter across the room. Lead with what you felt. If something didn't land, say what you wanted to feel but didn't.
[{"honesty":N,"specificity":N,"imagery":N,"originality":N,"memorability":N,"note":"..."}, ...]`,
      song
    );
    try {
      const match = result.match(/\[[\s\S]*\]/);
      if (match) {
        const ratings = JSON.parse(match[0]);
        const updated = { ...song };
        const sects = [...updated.sections];
        const updatedLines = [...sects[activeSection].lines];
        // Map slot ratings back to individual lines (linked lines share their group's rating)
        updatedLines.forEach((l, li) => {
          const s = lineToGroup[li];
          if (s !== undefined && s !== -1 && ratings[s]) {
            updatedLines[li] = { ...updatedLines[li], ratings: ratings[s] };
          }
        });
        sects[activeSection] = { ...sects[activeSection], lines: updatedLines };
        updated.sections = sects;
        setSong(updated);
      }
    } catch (e) { setAi(p => ({ ...p, [`rate-${activeSection}`]: result })); }
    setRatingLoading(false);
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center gap-1.5">
        {sections.map((s, i) => (
          renamingSection === i ? (
            <input key={s.id} autoFocus value={renameText}
              onChange={e => setRenameText(e.target.value)}
              onKeyDown={e => { if (e.key === "Enter") renameSection(i, renameText); if (e.key === "Escape") setRenamingSection(null); }}
              onBlur={() => { if (renameText.trim()) renameSection(i, renameText); else setRenamingSection(null); }}
              className="px-3 py-1 rounded-lg text-xs font-medium bg-gray-800 border border-amber-500 text-white focus:outline-none" style={{ width: `${Math.max(renameText.length * 7, 60)}px` }} />
          ) : (
            <button key={s.id}
              onClick={() => { setActiveSection(i); setExpandedLine(null); }}
              onDoubleClick={() => { setRenamingSection(i); setRenameText(s.name); }}
              className={`group px-3 py-1.5 rounded-lg text-xs font-medium transition-all relative ${activeSection === i ? "bg-amber-500/20 text-amber-400 border border-amber-500/40" : "text-gray-400 hover:bg-gray-800 border border-transparent"}`}>
              {s.name}
              {activeSection === i && sections.length > 1 && (
                <span onClick={e => { e.stopPropagation(); deleteSection(i); }}
                  className="absolute -top-1.5 -right-1.5 w-4 h-4 rounded-full bg-gray-800 border border-gray-600 text-gray-500 hover:text-red-400 hover:border-red-400 text-[9px] flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity cursor-pointer">✕</span>
              )}
            </button>
          )
        ))}
        <button onClick={() => duplicateSection(false)}
          className="px-2 py-1.5 rounded-lg text-[10px] text-gray-600 border border-gray-700/50 hover:text-amber-400 hover:border-amber-500/30 transition-all" title="Duplicate this section (copy lines)">
          ⎘ Alt
        </button>
        <button onClick={() => duplicateSection(true)}
          className="px-2 py-1.5 rounded-lg text-[10px] text-gray-600 border border-gray-700/50 hover:text-amber-400 hover:border-amber-500/30 transition-all" title="Empty alt (paste your own lyrics)">
          ⎘ Empty
        </button>
        <button onClick={() => addSection()}
          className="px-2 py-1.5 rounded-lg text-[10px] text-gray-600 border border-gray-700/50 hover:text-amber-400 hover:border-amber-500/30 transition-all" title="Add new empty section">
          +
        </button>
      </div>

      <div className="flex gap-2">
        <AIButton label="AI rate all lines in this section" loading={ratingLoading} onClick={aiRateSection} />
      </div>

      {/* Paint brush bar */}
      <div className="flex items-center gap-1.5 flex-wrap px-1">
        <span className="text-[10px] text-gray-600">Paint:</span>
        {PAINT_ROLES.map(r => (
          <button key={r.role} onClick={() => setBrush(brush === r.role ? null : r.role)}
            className="px-2 py-0.5 rounded text-[10px] font-medium transition-all"
            style={{
              backgroundColor: brush === r.role ? r.bg : "transparent",
              color: brush === r.role ? r.color : "#6b7280",
              border: `1px solid ${brush === r.role ? r.color + "80" : "#37415160"}`,
            }}>
            {r.label}
          </button>
        ))}
        <button onClick={() => setBrush(brush === "erase" ? null : "erase")}
          className={`px-2 py-0.5 rounded text-[10px] font-medium ${brush === "erase" ? "bg-gray-700 text-white border border-gray-500" : "text-gray-600 border border-gray-700/60 hover:text-gray-400"}`}>
          Erase
        </button>
        {brush && <span className="text-[10px] text-gray-600 ml-1">Click words to tag them. Click brush again to deselect.</span>}
      </div>

      {/* Section delete undo banner */}
      {deletedSection && (
        <div className="flex items-center gap-2 px-3 py-1.5 rounded-lg bg-purple-500/10 border border-purple-500/20">
          <span className="text-xs text-purple-400">Section deleted: "{deletedSection.section.name}" ({deletedSection.section.lines.length} lines)</span>
          <button onClick={undoDeleteSection} className="px-2 py-0.5 rounded text-xs font-medium bg-purple-500/20 text-purple-300 hover:bg-purple-500/30 transition-colors">Undo</button>
          <button onClick={() => setDeletedSection(null)} className="text-[10px] text-gray-600 hover:text-gray-400 ml-auto">dismiss</button>
        </div>
      )}

      {/* Line delete undo banner */}
      {undoStack.length > 0 && (
        <div className="flex items-center gap-2 px-3 py-1.5 rounded-lg bg-red-500/10 border border-red-500/20">
          <span className="text-xs text-red-400">Line deleted: "{undoStack[undoStack.length - 1].line.text.slice(0, 60)}{undoStack[undoStack.length - 1].line.text.length > 60 ? "..." : ""}"</span>
          <button onClick={undoDelete} className="px-2 py-0.5 rounded text-xs font-medium bg-red-500/20 text-red-300 hover:bg-red-500/30 transition-colors">Undo</button>
          <button onClick={() => setUndoStack([])} className="text-[10px] text-gray-600 hover:text-gray-400 ml-auto">dismiss</button>
        </div>
      )}

      <div className="space-y-0">
        {section.lines.map((line, li) => {
          const isExp = expandedLine === li;
          const isDragging = dragIdx === li;
          const isDragOver = dragOverIdx === li && dragIdx !== li;
          const r = line.ratings || {};
          const vals = DIMS.map(d => r[d.key] || 0);
          const avg = vals.some(v => v > 0) ? (vals.reduce((a, b) => a + b, 0) / DIMS.length) : 0;
          const linked = line.linkedDown;
          const linkedUp = li > 0 && section.lines[li - 1]?.linkedDown;
          const group = getLinkedGroup(activeSection, li);
          const inGroup = group.indices.length > 1;

          return (
            <div key={li}>
              <div
                draggable={!isExp}
                onDragStart={e => { if (isExp) { e.preventDefault(); return; } handleDragStart(e, li); }}
                onDragOver={e => handleDragOver(e, li)}
                onDrop={e => handleDrop(e, li)}
                onDragEnd={handleDragEnd}
                className="rounded-xl transition-all"
                style={{
                  border: isExp ? "1px solid #f59e0b40" : isDragOver ? "1px solid #f59e0b" : "1px solid transparent",
                  opacity: isDragging ? 0.4 : 1,
                  borderTop: isDragOver ? "2px solid #f59e0b" : undefined,
                  borderLeft: inGroup ? "2px solid #8b5cf6" : undefined,
                  borderRadius: linkedUp && !linked ? "0 12px 12px 0" : !linkedUp && linked ? "12px 12px 0 0" : linkedUp && linked ? "0" : undefined,
                  marginLeft: inGroup ? "4px" : undefined,
                }}>
                <div onClick={() => { if (!isExp) setExpandedLine(li); }}
                  className="flex items-start gap-1 p-2.5 rounded-xl cursor-pointer hover:bg-gray-800/50 transition-all"
                  style={{ opacity: line.muted ? 0.35 : 1 }}>
                  <div className="flex flex-col items-center gap-0 pt-0.5">
                    {li > 0 && <button onClick={e => { e.stopPropagation(); moveLine(li, -1); }} className="text-gray-700 hover:text-amber-400 text-[9px] leading-none transition-colors" title="Move up">▲</button>}
                    <button onClick={e => { e.stopPropagation(); toggleMute(li); }}
                      className={`text-xs transition-colors ${line.muted ? "text-yellow-600 hover:text-yellow-400" : "text-gray-600 hover:text-gray-400"}`}
                      title={line.muted ? "Unmute line (include in AI)" : "Mute line (hide from AI)"}>
                      {line.muted ? "○" : (li + 1)}
                    </button>
                    {li < section.lines.length - 1 && <button onClick={e => { e.stopPropagation(); moveLine(li, 1); }} className="text-gray-700 hover:text-amber-400 text-[9px] leading-none transition-colors" title="Move down">▼</button>}
                  </div>
                  <div className="flex-1 min-w-0">
                    {isExp ? (
                      /* Expanded: editable input + collapse button */
                      <div className="flex items-center gap-2" onClick={e => e.stopPropagation()}>
                        <input ref={el => { if (el && !el._focused) { el._focused = true; setTimeout(() => el.focus(), 0); } }} value={line.text} onChange={e => updateLineText(li, e.target.value)}
                          className="flex-1 text-sm text-white bg-transparent border-b border-amber-500/50 focus:border-amber-400 outline-none py-0.5" />
                        <span className="text-[10px] text-gray-600 font-mono shrink-0">{countLineSyllables(line.text)}</span>
                        <button onClick={() => setExpandedLine(null)} className="text-gray-500 hover:text-gray-300 text-xs shrink-0">▲</button>
                      </div>
                    ) : (
                      /* Collapsed: painted word chips */
                      (() => {
                        const words = (line.text || "").split(/\s+/).filter(Boolean);
                        const wTags = line.wordTags || [];
                        const sylCount = countLineSyllables(line.text);

                        // PAINT MODE: syllable-level tokens for fine-grained clicking
                        if (brush) {
                          const { tokens } = tokenizeLine(line.text);
                          const sTags = getLineTags(line);
                          return (
                            <div className="flex items-center flex-wrap">
                              <div className="flex flex-wrap items-end flex-1" style={{ gap: "3px 0" }}>
                                {tokens.map((tok, ti) => {
                                  const t = (sTags && sTags[ti]) || [];
                                  const hasRoles = t.length > 0;
                                  const topRole = hasRoles ? PAINT_ROLES.find(r => t.includes(r.role)) : null;
                                  const isWordStart = ti === 0 || tok.wordIdx !== tokens[ti - 1].wordIdx;
                                  const isWordEnd = ti === tokens.length - 1 || tok.wordIdx !== tokens[ti + 1]?.wordIdx;
                                  return (
                                    <span key={ti} className="relative inline-flex flex-col items-center" style={{ marginLeft: isWordStart && ti > 0 ? "5px" : "0" }}>
                                      <span
                                        onClick={e => { e.stopPropagation(); paintSyl(li, ti); }}
                                        className="text-sm select-none cursor-pointer hover:brightness-125"
                                        style={{
                                          padding: hasRoles ? "1px 2px" : "1px 0",
                                          backgroundColor: hasRoles ? topRole.bg : "transparent",
                                          color: hasRoles ? topRole.color : "#e5e7eb",
                                          borderBottom: hasRoles ? `2px solid ${topRole.color}` : "2px solid transparent",
                                          borderRadius: isWordStart && isWordEnd ? "4px" : isWordStart ? "4px 0 0 4px" : isWordEnd ? "0 4px 4px 0" : "0",
                                        }}>
                                        {tok.text}
                                      </span>
                                      {t.length > 1 && isWordEnd && (
                                        <span className="flex gap-px" style={{ marginTop: "1px" }}>
                                          {t.map((role, ri) => {
                                            const r = PAINT_ROLES.find(x => x.role === role);
                                            return r ? <span key={ri} className="rounded-full" style={{ width: 4, height: 4, backgroundColor: r.color }} /> : null;
                                          })}
                                        </span>
                                      )}
                                    </span>
                                  );
                                })}
                              </div>
                              <span className="text-[10px] text-gray-600 font-mono shrink-0 ml-2">{sylCount}</span>
                            </div>
                          );
                        }

                        // NORMAL MODE: whole words visually, but syllable-level coloring
                        const { tokens: nTokens } = tokenizeLine(line.text);
                        const nSTags = getLineTags(line);
                        // Group tokens by word
                        const wordGroups = [];
                        let curGroup = [];
                        nTokens.forEach((tok, ti) => {
                          if (curGroup.length > 0 && tok.wordIdx !== curGroup[0].tok.wordIdx) {
                            wordGroups.push(curGroup);
                            curGroup = [];
                          }
                          curGroup.push({ tok, ti, t: (nSTags && nSTags[ti]) || [] });
                        });
                        if (curGroup.length) wordGroups.push(curGroup);

                        return (
                          <div className="flex items-center flex-wrap">
                            <div className="flex flex-wrap items-end flex-1" style={{ gap: "3px 5px" }}>
                              {wordGroups.map((wg, wgi) => {
                                const anyRoles = wg.some(s => s.t.length > 0);
                                const allRoles = wg.flatMap(s => s.t);
                                const uniqueRoles = [...new Set(allRoles)];
                                return (
                                  <span key={wgi} className="relative inline-flex flex-col items-center">
                                    <span className="inline-flex rounded text-sm select-none" style={{ overflow: "hidden" }}>
                                      {wg.map((s, si) => {
                                        const hasRoles = s.t.length > 0;
                                        const topRole = hasRoles ? PAINT_ROLES.find(r => s.t.includes(r.role)) : null;
                                        return (
                                          <span key={si} style={{
                                            padding: anyRoles ? "1px 1px" : "1px 0",
                                            paddingLeft: si === 0 && anyRoles ? "4px" : undefined,
                                            paddingRight: si === wg.length - 1 && anyRoles ? "4px" : undefined,
                                            backgroundColor: hasRoles ? topRole.bg : "transparent",
                                            color: hasRoles ? topRole.color : "#e5e7eb",
                                            borderBottom: hasRoles ? `2px solid ${topRole.color}` : anyRoles ? "2px solid transparent" : "2px solid transparent",
                                          }}>
                                            {s.tok.text}
                                          </span>
                                        );
                                      })}
                                    </span>
                                    {uniqueRoles.length > 1 && (
                                      <span className="flex gap-px" style={{ marginTop: "1px" }}>
                                        {uniqueRoles.map((role, ri) => {
                                          const r = PAINT_ROLES.find(x => x.role === role);
                                          return r ? <span key={ri} className="rounded-full" style={{ width: 4, height: 4, backgroundColor: r.color }} /> : null;
                                        })}
                                      </span>
                                    )}
                                  </span>
                                );
                              })}
                            </div>
                            <span className="text-[10px] text-gray-600 font-mono shrink-0 ml-2">{sylCount}</span>
                          </div>
                        );
                      })()
                    )}
                    {avg > 0 && (
                      <div className="mt-1 flex items-center gap-2">
                        {DIMS.map(d => {
                          const val = r[d.key] || 0;
                          return (
                            <div key={d.key} className="flex items-center gap-1" title={`${d.label}: ${val}/10`}>
                              <div className="w-2 h-2 rounded-full" style={{ backgroundColor: val >= 7 ? d.color : val >= 4 ? d.color + "60" : "#374151" }} />
                              <span className="text-[10px] font-mono" style={{ color: val >= 7 ? d.color : val >= 4 ? d.color + "90" : "#6b7280" }}>{val}</span>
                            </div>
                          );
                        })}
                        <span className="text-xs font-mono font-bold ml-1" style={{ color: avg >= 7 ? "#10b981" : avg >= 4 ? "#f59e0b" : "#ef4444" }}>{avg.toFixed(1)}</span>
                      </div>
                    )}
                    {inGroup && isGroupStart(li) && (
                      <div className="mt-1 flex items-center gap-1">
                        <span className="text-xs text-purple-400/70">🔗 linked group ({group.indices.length} lines)</span>
                      </div>
                    )}
                  </div>
                  {!isExp && <span className="text-gray-600 text-xs">▼</span>}
                </div>

              {isExp && (
                <div className="px-4 pb-4 ml-7 space-y-4">
                  {line.muted && (
                    <div className="flex items-center gap-2 p-2 rounded-lg bg-yellow-900/20 border border-yellow-700/30">
                      <span className="text-xs text-yellow-600">Line muted — AI will skip this line. Click the ○ to unmute.</span>
                    </div>
                  )}
                  <div className="p-3 rounded-lg bg-gray-800/60 space-y-2">
                    <div className="text-xs font-medium text-gray-400 mb-2">Ratings (click to adjust, or use AI rate button above)</div>
                    {DIMS.map(d => (
                      <div key={d.key} className="flex items-center gap-3">
                        <span className="text-xs text-gray-500 w-28 flex-shrink-0">{d.label}</span>
                        <RatingBar value={r[d.key] || 0} color={d.color} onChange={v => setRating(activeSection, li, d.key, v)} />
                      </div>
                    ))}
                  </div>

                  <div className="flex flex-wrap gap-2">
                    {(() => {
                      const lt = getLinkedText(activeSection, li);
                      const isLinked = getLinkedGroup(activeSection, li).indices.length > 1;
                      const lineLabel = isLinked ? `these linked lines` : `this line`;
                      return (<>
                        <AIButton label="Rate" loading={loadingMap[k("rate", activeSection, li)]}
                          onClick={() => {
                            runRate(activeSection, li,
                              `${PRODUCER_VOICE}

Listen to ${lineLabel} and react honestly. Score it 1-10 on: Honesty, Specificity, Texture, Originality, Surprise/Turn.

Calibration: Kahan-level lines are 9-10. A real, solid, working lyric = 6-7. An 8 means it genuinely hit you. Don't dock every dimension because one is weaker — feel each one independently.${isLinked ? "\n\nThese lines are LINKED as one thought — react to the combined effect." : ""}

${KAHAN_REFERENCE}

Line(s): "${lt}"
Section: "${section.name}"
Full section:
${section.lines.filter(l => !l.muted).map(l => l.text).join("\n")}

First, your honest reaction in 3-5 sentences. Talk like you're in the room — what did you feel? What pulled you in? If something didn't land, say what you WANTED to feel. Reference Kahan lines only when the comparison genuinely illuminates something.

Then give EXACTLY 5 alternative versions. Not because the line is bad — because there's always another angle worth hearing.

${RHYME_RULES}

FIRST: List end words, group by vowel family, identify the scheme. State which family this line must stay in.
Every alternative MUST stay in the correct rhyme family. After all 5, be honest about your own work — which ones are actually better than the original? Which ones are you just filling space with? Kill the weak ones in your self-critique.

Then at the VERY END, scores as JSON on its own line:
{"honesty":N,"specificity":N,"imagery":N,"originality":N,"memorability":N}`);
                          }} />
                        <AIButton label="Critique" loading={loadingMap[k("critique", activeSection, li)]}
                          onClick={() => {
                            const prevCritique = ai[k("critique", activeSection, li)];
                            const prevReplies = ai[k("critique", activeSection, li) + "-replies"] || [];
                            const historyBlock = prevCritique
                              ? `\n\nPREVIOUS CRITIQUE HISTORY (you said this last time — use it to track progress):\nYour previous critique: ${prevCritique}\n${prevReplies.length ? `Follow-up exchanges:\n${prevReplies.map(r => `Songwriter: ${r.fb}\nYou: ${r.resp}`).join("\n")}` : ""}\n\nIMPORTANT: If the line has changed since last time, acknowledge what improved AND what still needs work. If it hasn't changed, don't just repeat yourself — go deeper or find a new angle.`
                              : "";
                            run("critique", activeSection, li,
                              `${PRODUCER_VOICE}

Listen to ${lineLabel} in context.${isLinked ? " These lines are intentionally linked as one thought." : ""}

React honestly:
- What do you feel when you hear it? Lead with that. If it's good, say so with confidence — don't hedge.
- If something isn't connecting, say what you WANTED to feel but didn't. Frame it as "what if" not "this lacks."
- If a Kahan reference genuinely helps show what the line is doing well or where it could push further, use it. Don't force comparisons.

Then give EXACTLY 5 alternative versions. Not because the line is broken — because hearing other angles helps. Label them 1-5.

${RHYME_RULES}

FIRST: List end words, group by vowel family, identify the real scheme. State which family this line must stay in.
Every alternative MUST stay in the correct rhyme family. Push in different directions: more concrete, more raw, unexpected angle, tighter, wildcard.
After all 5, self-critique honestly — which ones are actually better? Which are filler? Be harder on yourself than on the songwriter.

${KAHAN_REFERENCE}

Do NOT make claims about syllable count or melodic flow — you can't hear the melody. You CAN comment on how words sound together.${buildSchemeContext(section)}${historyBlock}

Line(s): "${lt}"
Section: "${section.name}"
Full section:
${section.lines.filter(l => !l.muted).map(l => l.text).join("\n")}`);
                          }} />
                        <AIButton label="Alternatives" loading={loadingMap[k("alt", activeSection, li)]}
                          onClick={() => {
                            // Build rhyme context: find what this line rhymes with
                            const sectionLines = section.lines.map((l, i) => l.muted ? `${i + 1}. [MUTED]` : `${i + 1}. "${l.text}"`).join("\n");
                            run("alt", activeSection, li,
                            `${PRODUCER_VOICE}

Give me 5 different ways to say what ${lineLabel} is saying: "${lt}"

${isLinked ? "Keep the multi-line structure. " : ""}Full section:
${sectionLines}

THIS LINE IS LINE ${li + 1}.${buildSchemeContext(section)}

${RHYME_RULES}

FIRST: List end words, group by vowel family, identify the scheme. This line's end word must stay in the ${"`"}same family${"`"}.
Every alternative MUST rhyme correctly. Match the songwriter's voice — conversational, specific, real.
Push in 5 directions: more concrete, more raw, unexpected angle, tighter, wildcard.

After all 5, be honest with yourself — which ones are actually better? Which ones would you be embarrassed to suggest out loud? Kill those. Be harder on your own lines than on the songwriter's.`);
                          }} />
                        <AIButton label="Continue" loading={loadingMap[k("continue", activeSection, li)]}
                          onClick={() => run("continue", activeSection, li,
                            `${PRODUCER_VOICE}

Here's what we've got so far in "${section.name}":
${section.lines.slice(0, li + 1).filter(l => !l.muted).map((l, i) => `${i + 1}. "${l.text}"`).join("\n")}${buildSchemeContext(section)}

${RHYME_RULES}

Where does this want to go next? Give me 5 possible next lines. Feel the momentum of what came before — what does the listener need to hear next?

List end words first, identify the rhyme family for the next line. Every suggestion must rhyme correctly. After all 5, be honest — which ones actually continue the energy and which ones kill it?`)} />
                        <AIButton label="Texture Check" loading={loadingMap[k("showvtell", activeSection, li)]}
                          onClick={() => run("showvtell", activeSection, li,
                            `${PRODUCER_VOICE}

What's the TEXTURE of ${lineLabel}? When you hear it, does something catch — an image, a physical sensation, a word that surprises you?

Texture can come from:
- A concrete image that puts you somewhere ("fake flowers on my window sill are yellow from the rain")
- A physical metaphor that makes you feel it in your body ("mouth full up of Benadryl")
- Language that surprises — an unexpected word, a collision, sonic friction ("It's a goddamn Saturday")
- Or nothing — just abstract words that slide past without friction

Line(s): "${lt}"

What kind of texture is this line using? If it grabs you, say what's grabbing you and why. If it's sliding past, suggest 2-3 rewrites that add different kinds of grip — and make sure they're actually better, not just different.

Section context:
${section.lines.filter(l => !l.muted).map(l => l.text).join("\n")}`)} />
                        <AIButton label="Cliché Scan" loading={loadingMap[k("cliche", activeSection, li)]}
                          onClick={() => run("cliche", activeSection, li,
                            `${PRODUCER_VOICE}

Be honest — is ${lineLabel} saying something you've heard a thousand times, or is it theirs?

The bar for "cliché" is HIGH. "Broken heart" = cliché. "Light at the end of the tunnel" = cliché. But a specific image using common words is NOT a cliché — it's the songwriter's life. If you want to flag something, you need to name at least 3 specific well-known songs that use that exact phrase. If you can't, it's not a cliché.

Line(s): "${lt}"

If something is genuinely worn out, say so and give 2 fresher ways to get there. If the line is original, say so with confidence — don't hunt for problems that aren't there.

Section context:
${section.lines.filter(l => !l.muted).map(l => l.text).join("\n")}`)} />
                        <AIButton label="Mouth Feel" loading={loadingMap[k("mouth", activeSection, li)]}
                          onClick={() => run("mouth", activeSection, li,
                            `Analyze the MOUTH FEEL of ${lineLabel} — how it physically feels to say/sing these words.\n\nLine(s): "${lt}"\n\nCheck for: consonant clusters that might trip you up live, sibilance that'll hiss on a mic, vowel sounds that don't open up well for singing, tongue-twisters, words that are hard to enunciate at speed. Also note what sounds GOOD — open vowels that ring, satisfying consonant pops, smooth transitions between words.\n\nThis is NOT about rhythm or meter — it's about whether the physical act of singing these words feels natural or awkward.`)} />
                        <AIButton label="Line+" loading={loadingMap[k("lineplus", activeSection, li)]}
                          onClick={() => run("lineplus", activeSection, li,
                            `Analyze the Line+ pattern for ${lineLabel}. Line+ (from Clay Mills) counts how many ACCENTED SYLLABLES are grouped at the END of each melodic line as a rhythmic hook.\n\nLine+3 example: "Never gonna... GIVE-YOU-UP" (3 syllables land at end)\nLine+3 example: "All my troubles seemed so... FAR-A-WAY"\n\nSplit ${lineLabel} into the flowing "Line" part and the ending group:\nLine(s): "${lt}"\n\nFull section for context:\n${section.lines.map((l, i) => `${i + 1}. "${l.text}"`).join("\n")}\n\nFor each line show: [flowing part]... [END-ING] → Line+N\nDoes this line match the section's dominant Line+ pattern? If not, is the break intentional/effective?`)} />
                      </>);
                    })()}
                  </div>

                  {["rate", "critique", "alt", "continue", "showvtell", "cliche", "mouth", "lineplus"].map(type => {
                    const key2 = k(type, activeSection, li);
                    const result = ai[key2];
                    if (!result) return null;
                    const replies = ai[key2 + "-replies"] || [];
                    return (
                      <div key={type} className="rounded-lg bg-gray-900 border border-gray-700 overflow-hidden">
                        <div className="p-3 text-xs">
                          <div className="flex items-center justify-between mb-1.5">
                            <span className="text-amber-400 font-medium uppercase tracking-wide text-xs">{type}</span>
                            <SendToPaletteBtn text={result} source="workshop" addToPalette={addToPalette} />
                          </div>
                          <Md text={result} className="text-xs" />
                        </div>
                        {replies.map((r, ri) => (
                          <div key={ri} className="px-3 pb-2 space-y-1.5">
                            <div className="p-2 rounded bg-blue-500/10 border border-blue-500/20 text-xs text-blue-300">You: {r.fb}</div>
                            <div className="p-2 rounded bg-gray-800"><Md text={r.resp} className="text-xs" /></div>
                          </div>
                        ))}
                        <div className="px-3 pb-3 pt-1 flex gap-2">
                          <GrowBox
                            value={feedback[key2] || ""}
                            onChange={e => setFeedback(p => ({ ...p, [key2]: e.target.value }))}
                            onKeyDown={e => {
                              if (e.key === "Enter" && !e.shiftKey && feedback[key2]?.trim()) {
                                e.preventDefault();
                                const fb = feedback[key2];
                                setFeedback(p => ({ ...p, [key2]: "" }));
                                reply(type, activeSection, li, fb);
                              }
                            }}
                            placeholder="Push back, add context, ask follow-up..."
                            minRows={2}
                            className="flex-1 px-2 py-1.5 rounded bg-gray-800 border border-gray-700 text-xs text-white placeholder-gray-600 focus:border-amber-500 focus:outline-none resize-none overflow-hidden" />
                          {loadingMap[key2] && <Spinner />}
                        </div>
                      </div>
                    );
                  })}

                  {/* Line actions — isolated at bottom */}
                  <div className="pt-2 border-t border-gray-800 flex items-center gap-3">
                    <button onClick={e => { e.stopPropagation(); addLine(li); }} className="text-[10px] text-gray-500 hover:text-amber-400 transition-colors">+ add line above</button>
                    <button onClick={e => { e.stopPropagation(); addLine(li + 1); }} className="text-[10px] text-gray-500 hover:text-amber-400 transition-colors">+ add line below</button>
                    <div className="flex-1" />
                    {["rate", "critique", "alt", "continue", "showvtell", "cliche", "mouth", "lineplus"].some(type => ai[k(type, activeSection, li)]) && (
                      <button onClick={e => { e.stopPropagation(); resetLineAi(activeSection, li); }}
                        className="text-[10px] text-gray-700 hover:text-amber-400 transition-colors">reset AI</button>
                    )}
                    <button onClick={e => { e.stopPropagation(); deleteLine(li); }}
                      className="text-[10px] text-gray-700 hover:text-red-400 transition-colors">delete line</button>
                  </div>

                </div>
              )}
              </div>
              {/* Link toggle button between lines */}
              {li < section.lines.length - 1 && (
                <div className="flex items-center justify-center py-0" style={{ marginLeft: inGroup || (section.lines[li + 1]?.linkedDown || linked) ? "4px" : undefined }}>
                  <button
                    onClick={e => { e.stopPropagation(); toggleLink(li); }}
                    className="group flex items-center gap-1 px-2 py-0.5 rounded-full text-xs transition-all hover:bg-purple-500/10"
                    style={{ color: linked ? "#8b5cf6" : "#4b5563" }}
                    title={linked ? "Unlink these lines" : "Link to next line (treat as one unit for AI)"}>
                    <span style={{ fontSize: "10px" }}>{linked ? "🔗" : "⛓️‍💥"}</span>
                    <span className="opacity-0 group-hover:opacity-100 transition-opacity text-xs">
                      {linked ? "unlink" : "link"}
                    </span>
                  </button>
                </div>
              )}
            </div>
          );
        })}
      </div>

      <div className="flex gap-2">
        <input value={newLine} onChange={e => setNewLine(e.target.value)} onKeyDown={e => e.key === "Enter" && addLine()}
          placeholder="Write a new line..."
          className="flex-1 px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none" />
        <button onClick={() => addLine()} className="px-4 py-2 rounded-lg bg-amber-500 text-black text-sm font-medium hover:bg-amber-400">Add</button>
        <button onClick={() => setShowPaste(!showPaste)}
          className={`px-3 py-2 rounded-lg text-sm font-medium transition-all ${showPaste ? "bg-blue-500/20 text-blue-400 border border-blue-500/30" : "bg-gray-800 text-gray-500 border border-gray-700 hover:text-gray-300"}`}>
          Paste
        </button>
        {pasteMsg && <span className="text-xs text-green-400 self-center animate-pulse">{pasteMsg}</span>}
      </div>

      {showPaste && (
        <div className="space-y-2 p-3 rounded-xl bg-gray-900 border border-blue-500/20">
          <p className="text-[11px] text-gray-500">Paste lyrics from Notes. Use <span className="text-blue-400 font-mono">[Section Name]</span> headers to create new sections, or just paste lines to add to this section.</p>
          <textarea value={pasteText} onChange={e => setPasteText(e.target.value)}
            placeholder={"[Verse 3]\nFirst line of verse three\nSecond line\n\n[Bridge]\nBridge line one\n\n— or just paste lines without headers —"}
            rows={6}
            className="w-full px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-600 focus:border-blue-500 focus:outline-none resize-y font-mono leading-relaxed" />
          <div className="flex gap-2 justify-end">
            <button onClick={() => { setShowPaste(false); setPasteText(""); }}
              className="px-3 py-1.5 rounded-lg text-xs text-gray-500 hover:text-gray-300 transition-all">Cancel</button>
            <button onClick={handlePaste} disabled={!pasteText.trim()}
              className="px-4 py-1.5 rounded-lg bg-blue-500/20 text-blue-400 text-xs font-medium border border-blue-500/30 hover:bg-blue-500/30 disabled:opacity-40 transition-all">
              Add to song
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

// ============================================================
// WORD CLOUD — Semantic Universe Explorer
// ============================================================
function WordCloudTab({ song, addToPalette }) {
  const [words, setWords] = useState([]);
  const [saved, setSaved] = useState(new Set());
  const [generations, setGenerations] = useState([]); // history of each generation
  const [lineResults, setLineResults] = useState([]);
  const [loading, setLoading] = useState(false);
  const [prompt, setPrompt] = useState("");
  const [expandWord, setExpandWord] = useState(null); // drill into a word's universe

  const allLyrics = song.sections.map(s => s.lines.filter(l => !l.muted).map(l => l.text).join("\n")).join("\n");

  const generatePool = async (query) => {
    setLoading(true);
    const result = await askClaude(
      `${query ? `Generate 20 words/short phrases semantically connected to: "${query}"` : `Based on these lyrics, generate 20 visceral, concrete, sensory words/phrases that expand the vocabulary`}.\n\nLyrics:\n${allLyrics}\n\nGive a MIX: specific objects, body sensations, textures, sounds, verbs, odd pairings. NO abstractions. Push beyond the obvious — give me words I wouldn't think of but that FEEL right.\n\nComma separated, nothing else.`,
      song
    );
    const newWords = result.split(",").map(w => w.trim()).filter(w => w && w.length < 40);
    setGenerations(prev => [{ query: query || "from lyrics", words: newWords, ts: Date.now() }, ...prev]);
    setWords(prev => { const s = new Set(prev); newWords.forEach(w => s.add(w)); return [...s]; });
    setLoading(false);
  };

  const drillInto = async (word) => {
    setExpandWord(word);
    setLoading(true);
    const result = await askClaude(
      `I'm exploring the word/phrase "${word}" for my song. Give me its semantic universe:\n\n1. 10 words that are NEAR it (similar vibe, adjacent meaning)\n2. 5 words that are its OPPOSITE but interesting\n3. 5 unexpected COLLISIONS — pair "${word}" with something that shouldn't go with it but creates tension\n4. 3 short phrases or images built around "${word}"\n\nKeep everything concrete and sensory. Song context:\n${allLyrics}\n\nFormat each section with a header, then comma-separated words/phrases.`,
      song
    );
    setGenerations(prev => [{ query: `universe of "${word}"`, words: [], ts: Date.now(), freeform: result }, ...prev]);
    setLoading(false);
  };

  const writeFromSaved = async () => {
    if (saved.size === 0) return;
    setLoading(true);
    const result = await askClaude(
      `Using combinations of these words: ${[...saved].join(", ")}\n\nWrite 5 possible lyric lines. Make them feel real, specific, emotionally honest. Match the style and feeling of this song.\n\nExisting lyrics for reference:\n${allLyrics}\n\nJust the lines, numbered.`,
      song
    );
    setLineResults(prev => [{ words: [...saved], result, ts: Date.now() }, ...prev]);
    setLoading(false);
  };

  const toggle = w => { const n = new Set(saved); if (n.has(w)) n.delete(w); else n.add(w); setSaved(n); };

  const seedCategories = [
    "visceral body sensations", "domestic objects decaying", "suburban mundane",
    "weather & time of day", "sounds of an empty house", "things in a medicine cabinet",
    "objects left behind", "textures of exhaustion",
  ];

  return (
    <div className="space-y-4">
      <div className="flex gap-2 items-end">
        <GrowBox value={prompt} onChange={e => setPrompt(e.target.value)}
          onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); generatePool(prompt); setPrompt(""); } }}
          placeholder="Explore words around... (e.g. 'things in a car after a breakup')"
          minRows={2} />
        <AIButton label="Explore" loading={loading} onClick={() => { generatePool(prompt); setPrompt(""); }} />
      </div>

      <div className="flex flex-wrap gap-1.5">
        {seedCategories.map(cat => (
          <button key={cat} onClick={() => generatePool(cat)}
            className="px-2.5 py-1 rounded-lg text-xs text-gray-500 border border-gray-700 hover:border-amber-500/40 hover:text-amber-400 transition-all">
            {cat}
          </button>
        ))}
        <AIButton label="From my lyrics" loading={loading} onClick={() => generatePool("")} small />
      </div>

      {/* All words — the growing universe */}
      {words.length > 0 && (
        <div className="p-4 rounded-xl bg-gray-800/40 border border-gray-700">
          <div className="text-xs text-gray-500 mb-2">Your word universe ({words.length} words) — click to save, double-click to drill in</div>
          <div className="flex flex-wrap gap-1.5">
            {words.map(w => (
              <button key={w} onClick={() => toggle(w)} onDoubleClick={() => drillInto(w)}
                className="px-2.5 py-1 rounded-lg text-sm transition-all cursor-pointer hover:scale-105"
                style={{
                  backgroundColor: saved.has(w) ? "#f59e0b20" : "#111827",
                  color: saved.has(w) ? "#f59e0b" : "#9ca3af",
                  border: `1px solid ${saved.has(w) ? "#f59e0b60" : "#374151"}`,
                  fontSize: "12px",
                }}>
                {w}
              </button>
            ))}
          </div>
          {saved.size > 0 && (
            <div className="mt-3 pt-3 border-t border-gray-700">
              <div className="flex items-center gap-2 mb-2">
                <span className="text-xs text-amber-400 font-medium">Palette ({saved.size})</span>
                <AIButton label="Write lines from these" loading={loading} onClick={writeFromSaved} small />
              </div>
              <div className="flex flex-wrap gap-1">
                {[...saved].map(w => (
                  <span key={w} onClick={() => toggle(w)} className="px-2 py-0.5 rounded text-xs bg-amber-500/20 text-amber-300 border border-amber-500/30 cursor-pointer hover:bg-amber-500/30">{w} ×</span>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {/* Line results history */}
      {lineResults.map((lr, i) => (
        <div key={lr.ts} className="rounded-xl bg-gray-900 border border-amber-500/20 overflow-hidden">
          <div className="px-3 py-2 bg-gray-800 text-xs text-amber-400 border-b border-gray-700 flex items-center justify-between">
            <span>Lines from: {lr.words.join(", ")}</span>
            <SendToPaletteBtn text={lr.result} source="words" addToPalette={addToPalette} />
          </div>
          <div className="p-3"><Md text={lr.result} className="text-sm" /></div>
        </div>
      ))}

      {/* Generation history */}
      {generations.length > 0 && (
        <div className="space-y-2">
          <div className="text-xs text-gray-600 font-medium">Generation History ({generations.length})</div>
          {generations.map((g, i) => (
            <div key={g.ts} className="p-3 rounded-lg bg-gray-900/50 border border-gray-800">
              <div className="text-xs text-gray-500 mb-1">{g.query}</div>
              {g.freeform ? (
                <Md text={g.freeform} className="text-xs" />
              ) : (
                <div className="flex flex-wrap gap-1">
                  {g.words.map(w => (
                    <span key={w} onClick={() => toggle(w)}
                      className="px-2 py-0.5 rounded text-xs cursor-pointer hover:text-amber-400 transition-colors"
                      style={{ color: saved.has(w) ? "#f59e0b" : "#6b7280", backgroundColor: saved.has(w) ? "#f59e0b15" : "transparent" }}>
                      {w}
                    </span>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ============================================================
// IMAGES & OBJECTS (Metaphor Engine) — with generation history
// ============================================================
function MetaphorTab({ song, addToPalette }) {
  const [batches, setBatches] = useState([]); // array of { query, images: [{image,mood,connection}], ts }
  const [lineResults, setLineResults] = useState({});
  const [lineLoading, setLineLoading] = useState({});
  const [genLoading, setGenLoading] = useState(false);
  const [customPrompt, setCustomPrompt] = useState("");

  const allLyrics = song.sections.map(s => s.lines.filter(l => !l.muted).map(l => l.text).join("\n")).join("\n");
  const allImages = batches.flatMap(b => b.images);

  const generateImages = async (query) => {
    setGenLoading(true);
    const result = await askClaude(
      `${query ? `Generate 8 concrete, everyday images/objects related to: "${query}"` : `Based on these lyrics, generate 8 concrete everyday objects or images that could work as metaphors in this song`}.\n\nLyrics:\n${allLyrics}\n\nFor each, give EXACTLY this format on one line: IMAGE | MOOD | CONNECTION\nExample: A smoke detector with a dead battery | neglect | Something meant to protect you that you let die\n\nNo numbering, no extra text. Just the 8 lines.`,
      song
    );
    const parsed = result.split("\n").filter(l => l.includes("|")).map(l => {
      const [image, mood, connection] = l.split("|").map(s => s.trim());
      return { image, mood: mood || "—", connection: connection || "—" };
    });
    setBatches(prev => [{ query: query || "from lyrics", images: parsed, ts: Date.now() }, ...prev]);
    setGenLoading(false);
  };

  const sparkLine = async (globalIdx) => {
    setLineLoading(p => ({ ...p, [globalIdx]: true }));
    const img = allImages[globalIdx];
    const result = await askClaude(
      `Image: "${img.image}" (mood: ${img.mood}, connection: "${img.connection}")\n\nWrite 3 possible lyric lines using this image that fit this song. Be specific, honest, no clichés. Numbered, no preamble.\n\nExisting lyrics for style reference:\n${allLyrics}`,
      song
    );
    setLineResults(p => ({ ...p, [globalIdx]: result }));
    setLineLoading(p => ({ ...p, [globalIdx]: false }));
  };

  const categories = ["domestic neglect", "things you find at 3am", "objects after a breakup", "waiting room items", "kitchen at midnight", "things left on a porch"];

  let globalIdx = 0;

  return (
    <div className="space-y-4">
      <div className="flex gap-2 items-end">
        <GrowBox value={customPrompt} onChange={e => setCustomPrompt(e.target.value)}
          onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); generateImages(customPrompt); setCustomPrompt(""); } }}
          placeholder="Generate images around... (e.g. 'things in a medicine cabinet')"
          minRows={2} />
        <AIButton label="Generate" loading={genLoading} onClick={() => { generateImages(customPrompt); setCustomPrompt(""); }} />
      </div>

      <div className="flex flex-wrap gap-1.5">
        <AIButton label="From my lyrics" loading={genLoading} onClick={() => generateImages("")} small />
        {categories.map(cat => (
          <button key={cat} onClick={() => generateImages(cat)}
            className="px-2.5 py-1 rounded-lg text-xs text-gray-500 border border-gray-700 hover:border-amber-500/40 hover:text-amber-400 transition-all">
            {cat}
          </button>
        ))}
      </div>

      {batches.map((batch, bi) => {
        const startIdx = batches.slice(0, bi).reduce((a, b) => a + b.images.length, 0);
        return (
          <div key={batch.ts} className="space-y-2">
            <div className="text-xs text-gray-500 font-medium border-b border-gray-800 pb-1">{batch.query} ({batch.images.length} images)</div>
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
              {batch.images.map((img, i) => {
                const gi = startIdx + i;
                return (
                  <div key={i} className="p-3 rounded-xl bg-gray-800/40 border border-gray-700">
                    <div className="text-sm font-medium text-amber-400">{img.image}</div>
                    <div className="text-xs text-gray-500 mt-1">{img.connection}</div>
                    <span className="inline-block mt-1.5 px-2 py-0.5 rounded-full text-xs bg-gray-700 text-gray-400">{img.mood}</span>
                    <div className="mt-2">
                      <AIButton label="Spark a line" loading={lineLoading[gi]} onClick={() => sparkLine(gi)} small />
                    </div>
                    {lineResults[gi] && (
                      <div className="mt-2 p-2 rounded-lg bg-gray-900 border border-gray-700">
                        <Md text={lineResults[gi]} className="text-xs" />
                        <div className="mt-1"><SendToPaletteBtn text={`${img.image}: ${lineResults[gi]}`} source="images" addToPalette={addToPalette} /></div>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        );
      })}
    </div>
  );
}

// ============================================================
// RHYME LAB
// ============================================================
function RhymeTab({ song, setSong, addToPalette }) {
  const savedCols = song.rhymeColumns || [];
  const [columns, setColumnsRaw] = useState(savedCols);
  const [word, setWord] = useState("");
  const [toolAi, setToolAi] = useState({});
  const [toolLoading, setToolLoading] = useState({});

  // Persist columns to song on change
  const setColumns = (valOrFn) => {
    setColumnsRaw(prev => {
      const next = typeof valOrFn === "function" ? valOrFn(prev) : valOrFn;
      // Strip loading flag before saving
      const toSave = next.map(c => ({ word: c.word, result: c.result || null }));
      setSong(s => ({ ...s, rhymeColumns: toSave }));
      return next;
    });
  };

  const allLyrics = song.sections.map(s => s.lines.filter(l => !l.muted).map(l => l.text).join("\n")).join("\n");

  const rhymePrompt = (w) => `Find rhymes for "${w}". Use the song context to rate which rhymes fit best, but ONLY output rhyme lists — no lyric feedback, no song analysis, no line suggestions, no commentary on existing lyrics.\n\n1. Perfect rhymes (8-10)\n2. Slant/near rhymes (8-10)\n3. Multi-syllable rhymes (8-10)\n4. Top 5 ranked for THIS song (word + stars only, no explanation)\n\nSong context:\n${allLyrics}\n\nKeep it compact. Just the lists.`;

  const addColumn = async (w) => {
    if (!w.trim()) return;
    const idx = columns.length;
    setColumns(prev => [...prev, { word: w.trim(), result: null, loading: true }]);
    setWord("");
    const result = await askClaude(rhymePrompt(w.trim()), song);
    setColumns(prev => prev.map((c, i) => i === idx ? { ...c, result, loading: false } : c));
  };

  const removeColumn = (idx) => setColumns(prev => prev.filter((_, i) => i !== idx));

  const refreshColumn = async (idx) => {
    const w = columns[idx].word;
    setColumns(prev => prev.map((c, i) => i === idx ? { ...c, loading: true } : c));
    const result = await askClaude(rhymePrompt(w), song);
    setColumns(prev => prev.map((c, i) => i === idx ? { ...c, result, loading: false } : c));
  };

  const runTool = async (key, prompt) => {
    setToolLoading(p => ({ ...p, [key]: true }));
    const result = await askClaude(prompt, song);
    setToolAi(p => ({ ...p, [key]: result }));
    setToolLoading(p => ({ ...p, [key]: false }));
  };

  // Pull end-rhyme words from painted tags as quick-add suggestions
  // Use the full word (not syllable fragments) for display
  const paintedWords = [];
  song.sections.forEach(s => {
    s.lines.forEach(l => {
      const words = (l.text || "").split(/\s+/).filter(Boolean);
      const wTags = l.wordTags || [];
      words.forEach((w, wi) => {
        const t = wTags[wi] || [];
        const clean = w.toLowerCase().replace(/[^a-z]/g, "");
        if (t.includes("end") && clean && !paintedWords.includes(clean)) {
          paintedWords.push(clean);
        }
      });
    });
  });

  return (
    <div className="space-y-4">
      {/* Input + quick tags */}
      <div className="space-y-2">
        <div className="flex gap-2">
          <input value={word} onChange={e => setWord(e.target.value)}
            onKeyDown={e => { if (e.key === "Enter") addColumn(word); }}
            placeholder="Add a rhyme column..."
            className="flex-1 px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none" />
          <button onClick={() => addColumn(word)} disabled={!word.trim()}
            className="px-4 py-2 rounded-lg bg-amber-500/20 text-amber-400 text-xs font-medium border border-amber-500/30 hover:bg-amber-500/30 disabled:opacity-40 transition-all">+</button>
        </div>
        {paintedWords.length > 0 && (
          <div className="flex flex-wrap gap-1.5">
            <span className="text-[10px] text-gray-600 py-0.5">Painted end rhymes:</span>
            {paintedWords.filter(w => !columns.some(c => c.word.toLowerCase() === w)).map(pw => (
              <button key={pw} onClick={() => addColumn(pw)}
                className="px-2 py-0.5 rounded text-[11px] text-amber-400/70 border border-amber-500/20 hover:border-amber-500/40 hover:text-amber-400 transition-all">
                {pw}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Rhyme columns — full-width stacked when 1, side-by-side when multiple */}
      {columns.length === 1 && (() => {
        const col = columns[0];
        return (
          <div className="p-4 rounded-xl bg-gray-900 border border-amber-500/20">
            <div className="flex items-center justify-between mb-3">
              <span className="text-amber-400 font-medium text-sm">{col.word}</span>
              <div className="flex items-center gap-2">
                <button onClick={() => refreshColumn(0)} disabled={col.loading}
                  className="text-[10px] text-gray-600 hover:text-gray-400 transition-colors disabled:opacity-30" title="Refresh">↻</button>
                <button onClick={() => removeColumn(0)}
                  className="text-[10px] text-gray-600 hover:text-red-400 transition-colors" title="Clear">✕</button>
              </div>
            </div>
            {col.loading ? (
              <div className="text-xs text-gray-500 animate-pulse">Finding rhymes...</div>
            ) : col.result ? (
              <div>
                <Md text={col.result} className="text-sm" />
                <button onClick={() => addToPalette(col.result.slice(0, 500), "rhymes")}
                  className="mt-2 text-[10px] text-gray-600 hover:text-amber-400 transition-colors">+ save to palette</button>
              </div>
            ) : null}
          </div>
        );
      })()}

      {columns.length > 1 && (
        <div className="flex gap-3 overflow-x-auto pb-2" style={{ scrollSnapType: "x mandatory" }}>
          {columns.map((col, ci) => (
            <div key={ci} className="flex-shrink-0 rounded-xl bg-gray-900 border border-gray-800 flex flex-col" style={{ width: "300px", scrollSnapAlign: "start" }}>
              <div className="flex items-center justify-between px-3 py-2 border-b border-gray-800">
                <span className="text-amber-400 font-medium text-sm">{col.word}</span>
                <div className="flex items-center gap-1">
                  <button onClick={() => refreshColumn(ci)} disabled={col.loading}
                    className="text-[10px] text-gray-600 hover:text-gray-400 transition-colors disabled:opacity-30" title="Refresh">↻</button>
                  <button onClick={() => removeColumn(ci)}
                    className="text-[10px] text-gray-600 hover:text-red-400 transition-colors" title="Remove">✕</button>
                </div>
              </div>
              <div className="p-3 flex-1 overflow-y-auto" style={{ maxHeight: "500px" }}>
                {col.loading ? (
                  <div className="text-xs text-gray-500 animate-pulse">Finding rhymes...</div>
                ) : col.result ? (
                  <div>
                    <Md text={col.result} className="text-xs" />
                    <button onClick={() => addToPalette(col.result.slice(0, 500), "rhymes")}
                      className="mt-2 text-[10px] text-gray-600 hover:text-amber-400 transition-colors">+ save to palette</button>
                  </div>
                ) : null}
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Analysis tools */}
      <div className="flex flex-wrap gap-2">
        <AIButton label="Map full rhyme scheme" loading={toolLoading.scheme}
          onClick={() => runTool("scheme",
            `Map the complete rhyme scheme of this song. For each line show the end rhyme, rhyme family, and which other lines it connects to. Use letter notation (A, B, C...).\n\n${allLyrics}`)} />
        <AIButton label="Line+ analysis" loading={toolLoading.lineplus}
          onClick={() => runTool("lineplus",
            `Analyze the Line+ pattern of this song. Line+ is a MELODIC/RHYTHMIC songwriting concept from Clay Mills. It counts how many ACCENTED SYLLABLES are grouped together at the END of each melodic line, forming a rhythmic hook.\n\nLine+3 (the most classic pattern) means each line flows melodically, then LANDS on 3 grouped/accented syllables at the end:\n- "Never gonna... GIVE-YOU-UP" → Line+3\n- "Never gonna... LET-YOU-DOWN" → Line+3\n- "All my troubles seemed so... FAR-A-WAY" → Line+3\n- "Oh I believe in... YES-TER-DAY" → Line+3\n\nBut songs can be Line+2, Line+4, Line+5, or mixed. The number = how many syllables form the rhythmic landing/hook at the END of each line.\n\nFor THIS song, analyze EACH line by splitting it into two parts:\n1. The flowing "Line" part (the run-up)\n2. The grouped ending syllables (the hook/landing)\n\nFormat each as: [flowing line part]... [END-ING-SYLS] → Line+N\n\nThen answer:\n1. What is the DOMINANT Line+N pattern across the song?\n2. Where does the pattern break? Is the break effective or awkward?\n3. How does this rhythmic pattern serve the song emotionally?\n4. Are there lines where the ending group could land tighter?\n\nDo NOT confuse Line+ with prosody concepts like masculine/feminine endings. Line+ is about the RHYTHMIC GROUPING of the melodic hook at the end of each line, not stress placement.\n\n${allLyrics}`)} />
        <AIButton label="Find internal rhymes" loading={toolLoading.internal}
          onClick={() => runTool("internal",
            `Find all internal rhymes, assonance, and consonance patterns within lines (not just end rhymes). Map the sound textures.\n\n${allLyrics}`)} />
      </div>

      {Object.entries(toolAi).map(([key, result]) => (
        <div key={key} className="p-4 rounded-xl bg-gray-900 border border-amber-500/20">
          <div className="flex items-center justify-between mb-2">
            <span className="text-amber-400 font-medium text-xs uppercase tracking-wide">{key.replace(/-/g, " ")}</span>
            <SendToPaletteBtn text={result} source="rhymes" addToPalette={addToPalette} />
          </div>
          <Md text={result} className="text-sm" />
        </div>
      ))}
    </div>
  );
}

// ============================================================
// SONG MAP — Structure, arc, and overview
// ============================================================
function SongMapTab({ song, addToPalette }) {
  const [ai, setAi] = useState({});
  const [loading, setLoading] = useState({});

  const allLyrics = song.sections.map(s => `[${s.name}]\n${s.lines.filter(l => !l.muted).map(l => l.text).join("\n")}`).join("\n\n");

  const run = async (key, prompt) => {
    setLoading(p => ({ ...p, [key]: true }));
    const result = await askClaude(prompt, song);
    setAi(p => ({ ...p, [key]: result }));
    setLoading(p => ({ ...p, [key]: false }));
  };

  return (
    <div className="space-y-4">
      <p className="text-xs text-gray-500">Bird's eye view of your song. The bars show average ratings per line — gray means unrated.</p>

      {/* Section heatmap */}
      <div className="space-y-2">
        {song.sections.map(s => {
          const sectionAvg = s.lines.reduce((a, l) => {
            const avg = DIMS.reduce((a2, d) => a2 + (l.ratings?.[d.key] || 0), 0) / DIMS.length;
            return a + avg;
          }, 0) / (s.lines.length || 1);
          return (
            <div key={s.id} className="p-3 rounded-xl bg-gray-800/30 border border-gray-700">
              <div className="flex items-center justify-between mb-2">
                <span className="text-sm font-medium text-white">{s.name}</span>
                <div className="flex items-center gap-2">
                  <span className="text-xs text-gray-500">{s.lines.length} lines</span>
                  {sectionAvg > 0 && <span className="text-xs font-mono" style={{ color: sectionAvg >= 7 ? "#10b981" : sectionAvg >= 4 ? "#f59e0b" : "#ef4444" }}>avg {sectionAvg.toFixed(1)}</span>}
                </div>
              </div>
              <div className="flex gap-0.5">
                {s.lines.map((l, i) => {
                  const avg = DIMS.reduce((a, d) => a + (l.ratings?.[d.key] || 0), 0) / DIMS.length;
                  const color = l.muted ? "#374151" : avg >= 7 ? "#10b981" : avg >= 4 ? "#f59e0b" : avg > 0 ? "#ef4444" : "#374151";
                  return (
                    <div key={i} className="flex-1 flex flex-col items-center gap-0.5" style={{ opacity: l.muted ? 0.3 : 1 }} title={`${l.muted ? "[MUTED] " : ""}${l.text.substring(0, 50)}${l.text.length > 50 ? "..." : ""} (${avg.toFixed(1)})`}>
                      <div className="w-full h-8 rounded-sm transition-all" style={{ backgroundColor: color + "60" }} />
                      <span className="text-xs text-gray-700" style={{ fontSize: "8px" }}>{i + 1}</span>
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })}
      </div>

      {/* Structure flow */}
      <div className="flex items-center gap-1 flex-wrap p-3 rounded-xl bg-gray-800/30">
        {song.sections.map((s, i) => (
          <div key={s.id} className="flex items-center gap-1">
            <div className="px-2 py-1 rounded text-xs bg-gray-800 text-gray-400 border border-gray-700">{s.name}</div>
            {i < song.sections.length - 1 && <span className="text-gray-600">→</span>}
          </div>
        ))}
      </div>

      {/* Analysis buttons */}
      <div className="flex flex-wrap gap-2">
        <AIButton label="Honest assessment" loading={loading.honest}
          onClick={() => run("honest",
            `${PRODUCER_VOICE}\n\nYou just heard this song start to finish. Give me your honest reaction:\n1. What's the strongest moment? What gave you chills or made you lean in?\n2. Where did your attention drift? Where did you stop feeling it?\n3. Does the arc build to something or does it plateau?\n4. Is there a real structure or is it still finding its shape?\n5. What's the one thing that would make this song undeniable?\n\nTalk to me like we're in the room. No academic language.\n\n${allLyrics}`)} />
        <AIButton label="Emotional arc" loading={loading.arc}
          onClick={() => run("arc",
            `${PRODUCER_VOICE}\n\nWalk me through this song line by line — what's the listener FEELING at each moment? Rate the intensity (1-10) but more importantly, describe the emotional ride. Where do they lean in? Where do they check out? Where's the peak? Is there a real climax or does it just... end?\n\n${allLyrics}`)} />
        <AIButton label="What's missing?" loading={loading.missing}
          onClick={() => run("missing",
            `${PRODUCER_VOICE}\n\nSomething's missing from this song — or maybe it isn't. You tell me. Does it need a bridge? A pre-chorus? Is there a turn that never lands? Does the chorus resolve anything or just circle the drain? Where would you stop the session and say "we need something HERE"?\n\nBut also — if nothing is missing, say that. Don't invent problems.\n\n${allLyrics}`)} />
        <AIButton label="Reorder experiment" loading={loading.reorder}
          onClick={() => run("reorder",
            `${PRODUCER_VOICE}\n\nPlay with the arrangement. What if verse 2 opened the song? What if the chorus came later? What if the bridge hit earlier? Try 2-3 different orderings and tell me what each one does to the emotional ride. Sometimes just moving one section changes everything.\n\n${allLyrics}`)} />
      </div>

      {Object.entries(ai).map(([key, result]) => (
        <div key={key} className="p-4 rounded-xl bg-gray-900 border border-amber-500/20">
          <div className="flex items-center justify-between mb-2">
            <span className="text-amber-400 font-medium text-xs uppercase tracking-wide">{key.replace(/-/g, " ")}</span>
            <SendToPaletteBtn text={result} source="map" addToPalette={addToPalette} />
          </div>
          <Md text={result} className="text-sm" />
        </div>
      ))}
    </div>
  );
}

// ============================================================
// CONCEPT BUILDER — Multi-thread Socratic concept discovery
// ============================================================
function ConceptTab({ song, setSong, addToPalette }) {
  // Threads and concept are persisted on song object
  const threads = song.conceptThreads || []; // [{ id, title, messages: [{role, text}], ts }]
  const concept = song.concept || null;

  const [activeThread, setActiveThread] = useState(null); // thread id or null (home)
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);

  const allLyrics = song.sections.map(s => `[${s.name}]\n${s.lines.filter(l => !l.muted).map(l => l.text).join("\n")}`).join("\n\n");

  const saveThreads = (newThreads, newConcept) => {
    const updated = { ...song, conceptThreads: newThreads };
    if (newConcept !== undefined) updated.concept = newConcept;
    setSong(updated);
  };

  const saveConcept = (c) => {
    const updated = { ...song, concept: c };
    setSong(updated);
  };

  const currentThread = threads.find(t => t.id === activeThread);

  const startThread = async (title) => {
    const id = "t-" + Date.now();
    const newThread = { id, title, messages: [{ role: "you", text: title }], ts: Date.now() };
    const newThreads = [newThread, ...threads];
    saveThreads(newThreads);
    setActiveThread(id);
    // Get AI response
    setLoading(true);
    const result = await askClaude(
      buildConceptPrompt([{ role: "you", text: title }], concept, song, allLyrics),
      song
    );
    const updated = newThreads.map(t => t.id === id
      ? { ...t, messages: [...t.messages, { role: "ai", text: result }] }
      : t
    );
    saveThreads(updated);
    setLoading(false);
  };

  const reply = async (userMsg) => {
    const msg = userMsg || input;
    if (!msg.trim() || !currentThread) return;
    setInput("");
    const newMessages = [...currentThread.messages, { role: "you", text: msg }];
    const newThreads = threads.map(t => t.id === activeThread ? { ...t, messages: newMessages } : t);
    saveThreads(newThreads);
    setLoading(true);
    const result = await askClaude(
      buildConceptPrompt(newMessages, concept, song, allLyrics),
      song
    );
    const final = newThreads.map(t => t.id === activeThread
      ? { ...t, messages: [...newMessages, { role: "ai", text: result }] }
      : t
    );
    saveThreads(final);
    setLoading(false);
  };

  const extractConcept = async () => {
    setLoading(true);
    // Pull from ALL threads
    const allConvos = threads.map(t =>
      `--- Thread: "${t.title}" ---\n${t.messages.map(m => `${m.role === "ai" ? "Partner" : "Songwriter"}: ${m.text}`).join("\n\n")}`
    ).join("\n\n");
    const result = await askClaude(
      `Based on ALL these concept conversations, extract the song concept into a structured format.\n\n${allConvos}\n\nLyrics:\n${allLyrics}\n\n${song.feel ? `Songwriter's described feeling: "${song.feel}"` : ""}\n\nExtract into this EXACT JSON format (fill in what's clear, use null for what isn't):\n{"core":"the ONE sentence truth of the song","stakes":"what's at risk / why should the listener care","turn":"where/how the perspective shifts","question":"what question is the song asking","answer":"does it answer it? how?","sections":[{"name":"section name","job":"what this section DOES in service of the concept"}]}\n\nJSON only, no other text.`,
      song
    );
    try {
      const match = result.match(/\{[\s\S]*\}/);
      if (match) {
        const parsed = JSON.parse(match[0]);
        saveConcept(parsed);
      }
    } catch (e) { /* silent */ }
    setLoading(false);
  };

  const deleteThread = (id) => {
    saveThreads(threads.filter(t => t.id !== id));
    if (activeThread === id) setActiveThread(null);
  };

  const starters = [
    "What is this song REALLY about — not the surface story, but the feeling underneath?",
    "If I had to say this whole song in one sentence to a stranger, what would I say?",
    "Who am I talking to in this song? And what do I want them to understand?",
    "What happened right before this song starts? What's the moment that triggered it?",
    "What's the thing I'm NOT saying in this song that I'm dancing around?",
  ];

  // HOME VIEW — concept card + all threads + starters
  if (!activeThread) {
    return (
      <div className="space-y-4">
        {/* Concept Card */}
        {concept && (
          <div className="p-4 rounded-xl bg-amber-500/10 border border-amber-500/30 space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-medium text-amber-400 uppercase tracking-wide">Song Concept</span>
              <div className="flex gap-2">
                <AIButton label="Refresh from all threads" loading={loading} onClick={extractConcept} small />
                <button onClick={() => saveConcept(null)} className="text-xs text-gray-600 hover:text-gray-400">clear</button>
              </div>
            </div>
            {concept.core && <div><span className="text-xs text-gray-500">Core truth:</span><div className="text-sm text-white mt-0.5">{concept.core}</div></div>}
            {concept.stakes && <div><span className="text-xs text-gray-500">What's at stake:</span><div className="text-sm text-gray-300 mt-0.5">{concept.stakes}</div></div>}
            {concept.turn && <div><span className="text-xs text-gray-500">The turn:</span><div className="text-sm text-gray-300 mt-0.5">{concept.turn}</div></div>}
            {concept.question && <div><span className="text-xs text-gray-500">The question:</span><div className="text-sm text-gray-300 mt-0.5">{concept.question}{concept.answer ? ` → ${concept.answer}` : ""}</div></div>}
            {concept.sections && concept.sections.length > 0 && (
              <div>
                <span className="text-xs text-gray-500">Each section's job:</span>
                <div className="mt-1 space-y-1">
                  {concept.sections.map((s, i) => (
                    <div key={i} className="flex gap-2 text-xs">
                      <span className="text-amber-400 font-medium w-20 flex-shrink-0">{s.name}</span>
                      <span className="text-gray-300">{s.job}</span>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* Existing threads */}
        {threads.length > 0 && (
          <div className="space-y-2">
            <div className="text-xs text-gray-500 font-medium">Your concept threads ({threads.length})</div>
            {threads.map(t => (
              <div key={t.id} className="flex items-center gap-2">
                <button onClick={() => setActiveThread(t.id)}
                  className="flex-1 text-left p-3 rounded-xl bg-gray-800/40 border border-gray-700 hover:border-amber-500/40 transition-all">
                  <div className="text-sm text-gray-200 truncate">{t.title}</div>
                  <div className="text-xs text-gray-600 mt-0.5">{t.messages.length} messages</div>
                </button>
                <button onClick={() => deleteThread(t.id)} className="text-xs text-gray-700 hover:text-red-400 px-1">×</button>
              </div>
            ))}
          </div>
        )}

        {/* Start new thread */}
        <div className="space-y-2">
          <div className="text-xs text-gray-500 font-medium">{threads.length > 0 ? "Start a new thread" : "Start exploring what this song is about"}</div>
          <div className="space-y-1.5">
            {starters.map((s, i) => (
              <button key={i} onClick={() => startThread(s)}
                className="block w-full text-left px-4 py-2.5 rounded-xl text-sm text-gray-400 border border-gray-700 hover:border-amber-500/40 hover:text-amber-400 transition-all">
                {s}
              </button>
            ))}
          </div>
          <div className="flex gap-2 items-end">
            <GrowBox value={input} onChange={e => setInput(e.target.value)}
              onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey && input.trim()) { e.preventDefault(); startThread(input); setInput(""); } }}
              placeholder="Or type your own question / thought..."
              minRows={2} />
            <AIButton label="Start" loading={loading} onClick={() => { if (input.trim()) { startThread(input); setInput(""); } }} />
          </div>
        </div>

        {/* Extract concept */}
        {threads.length > 0 && !concept && (
          <AIButton label="Extract concept card from all threads" loading={loading} onClick={extractConcept} />
        )}
      </div>
    );
  }

  // THREAD VIEW — conversation within one thread
  return (
    <div className="space-y-4">
      <button onClick={() => setActiveThread(null)}
        className="text-xs text-gray-500 hover:text-amber-400 transition-colors">← Back to all threads</button>

      <div className="p-3 rounded-xl bg-gray-800/30 border border-gray-700">
        <div className="text-sm font-medium text-amber-400">{currentThread?.title}</div>
        <div className="text-xs text-gray-600">{currentThread?.messages.length} messages</div>
      </div>

      <div className="space-y-3">
        {currentThread?.messages.map((m, i) => (
          <div key={i} className={`p-3 rounded-xl text-sm ${m.role === "ai"
            ? "bg-gray-900 border border-gray-700 text-gray-300"
            : "bg-blue-500/10 border border-blue-500/20 text-blue-300"
          }`}>
            <div className="text-xs text-gray-600 mb-1">{m.role === "ai" ? "Writing Partner" : "You"}</div>
            <Md text={m.text} />
          </div>
        ))}
        {loading && <div className="text-xs text-gray-600 animate-pulse">Thinking...</div>}
      </div>

      <div className="flex gap-2 items-end">
        <GrowBox value={input} onChange={e => setInput(e.target.value)}
          onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey && !loading) { e.preventDefault(); reply(); } }}
          placeholder="Keep going... (Shift+Enter for new line)"
          minRows={2} />
        <AIButton label="Send" loading={loading} onClick={() => reply()} />
      </div>

      {currentThread?.messages.length >= 4 && (
        <AIButton label="Extract concept card from this thread" loading={loading} onClick={extractConcept} />
      )}
    </div>
  );
}

// Helper: build the Socratic prompt for concept conversations
function buildConceptPrompt(messages, concept, song, allLyrics) {
  return `${PRODUCER_VOICE}\n\nYou're helping the songwriter discover the CORE CONCEPT of their song. Your job is NOT to critique lyrics — it's to help them find the TRUTH underneath. What's it REALLY about? What's at stake? What changes?\n\nAsk ONE focused follow-up question at a time. Don't lecture. Don't list. Stay curious.\n\nWhen the songwriter has clarity, you can suggest how the concept maps to structure: what each section's JOB is in service of the concept. But don't rush to structure — stay in discovery until they've hit something real.\n\n${song.feel ? `The songwriter described the feeling as: "${song.feel}"` : ""}\n\nCurrent lyrics (for reference only):\n${allLyrics}\n\n${concept ? `Working concept so far:\nCore truth: ${concept.core}\nStakes: ${concept.stakes || "TBD"}\nThe turn: ${concept.turn || "TBD"}` : "No concept card yet."}\n\nConversation:\n${messages.map(t => `${t.role === "ai" ? "You" : "Songwriter"}: ${t.text}`).join("\n\n")}\n\nRespond. Keep it SHORT — 2-4 sentences max, then ONE question. If you sense they've landed on something, say so.`;
}

// ============================================================
// INSPIRATION — Sayings, Film Lines, Subversions, Perspectives
// ============================================================
function InspirationTab({ song, addToPalette }) {
  const [results, setResults] = useState([]);
  const [loading, setLoading] = useState({});

  const allLyrics = song.sections.map(s => s.lines.filter(l => !l.muted).map(l => l.text).join("\n")).join("\n");

  const run = async (key, prompt) => {
    setLoading(p => ({ ...p, [key]: true }));
    const result = await askClaude(prompt + `\n\nSong lyrics for reference:\n${allLyrics}`, song);
    setResults(prev => [{ key, q: key, a: result, ts: Date.now() }, ...prev]);
    setLoading(p => ({ ...p, [key]: false }));
  };

  const inspirations = [
    { key: "sayings", label: "Sayings & Adages", prompt: "Give me 7 common sayings, adages, or proverbs that connect to this song's themes. For each one, show how I could SUBVERT it in a lyric — flip it, twist it, weaponize it. Show the original saying, then 2 subverted lyric line options." },
    { key: "film", label: "Film & TV Lines", prompt: "Give me 7 lines from films, TV, or books that vibrate on the same emotional frequency as this song. For each, explain WHY it connects, and write a lyric line inspired by (not copying) that same energy." },
    { key: "objects", label: "Everyday Objects", prompt: "Suggest 10 hyper-specific everyday objects that could carry the emotional weight of this song. Not generic (not 'a mirror' or 'rain'). Think: the kind of object that makes you stop and feel something. For each, write a possible lyric line built around it." },
    { key: "perspective", label: "Other Perspectives", prompt: "Rewrite the emotional core of this song from 3 different perspectives: (1) the other person's POV, (2) an outside observer who knows both sides, (3) future-you looking back. Give 3-4 lyric lines for each." },
    { key: "subvert", label: "Subversion Check", prompt: "Which lines in this song land on expected/cliché phrasing? For each one, give 2 alternatives that subvert the expectation — say the OPPOSITE, take a hard left turn, or find a stranger way to say the same feeling." },
    { key: "sensory", label: "Sensory Deep Dive", prompt: "This song lives in one or two senses right now. Push it into ALL five: what does this feeling TASTE like? SMELL like? What TEXTURE is it? What SOUND does it make when no one's watching? What does it LOOK like at 3am? Give 3 lyric lines for each sense." },
    { key: "titles", label: "Alternative Titles", prompt: "Generate 10 alternative titles for this song. Pull from the best lines, the core feeling, an image that captures it. For each title, explain why it works and what it signals to the listener." },
    { key: "endings", label: "How Could This End?", prompt: "Write 5 possible final lines for this song. Range from gut-punch to quiet acceptance to something unexpected. Each should feel like a real ending, not a tag." },
  ];

  return (
    <div className="space-y-4">
      <p className="text-xs text-gray-500">Fuel for the fire. Each button generates fresh ideas — results accumulate so you can keep building.</p>
      <div className="flex flex-wrap gap-1.5">
        {inspirations.map(insp => (
          <button key={insp.key} onClick={() => run(insp.key + "-" + Date.now(), insp.prompt)}
            disabled={Object.values(loading).some(v => v)}
            className="px-3 py-1.5 rounded-lg text-xs text-gray-400 border border-gray-700 hover:border-amber-500/40 hover:text-amber-400 transition-all disabled:opacity-50">
            {Object.values(loading).some(v => v) && loading[insp.key] ? "..." : insp.label}
          </button>
        ))}
      </div>

      {results.map((r) => (
        <div key={r.ts} className="rounded-xl bg-gray-900 border border-gray-700 overflow-hidden">
          <div className="px-3 py-2 bg-gray-800 text-xs text-amber-400 border-b border-gray-700 font-medium flex items-center justify-between">
            <span>{r.q.split("-")[0]}</span>
            <SendToPaletteBtn text={r.a} source="inspiration" addToPalette={addToPalette} />
          </div>
          <div className="p-3"><Md text={r.a} className="text-sm" /></div>
        </div>
      ))}
    </div>
  );
}

// ============================================================
// AI PARTNER — Open-ended conversation
// ============================================================
function AIPartnerTab({ song }) {
  const [prompt, setPrompt] = useState("");
  const [results, setResults] = useState([]);
  const [loading, setLoading] = useState(false);

  const allLyrics = song.sections.map(s => s.lines.filter(l => !l.muted).map(l => l.text).join("\n")).join("\n");

  const ask = async (q) => {
    const query = q || prompt;
    if (!query.trim()) return;
    setLoading(true);
    const result = await askClaude(`${PRODUCER_VOICE}\n\n${query}\n\nSong lyrics for reference:\n${allLyrics}`, song);
    setResults(prev => [{ q: query, a: result, ts: Date.now() }, ...prev]);
    setLoading(false);
    if (!q) setPrompt("");
  };

  const quickPrompts = [
    "Write a possible pre-chorus for this song",
    "Write 3 possible bridges",
    "What if verse 2 came first?",
    "Give me 10 ways to say 'I'm tired of this'",
    "Which line should the entire song be built around?",
    "Where am I being too vague?",
  ];

  return (
    <div className="space-y-4">
      <div className="p-4 rounded-xl bg-amber-500/10 border border-amber-500/20">
        <div className="text-xs font-medium text-amber-400 mb-2">Ask anything about your song</div>
        <div className="flex gap-2 items-end">
          <GrowBox value={prompt} onChange={e => setPrompt(e.target.value)}
            onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); ask(); } }}
            placeholder="'Write me a bridge' / 'What if the chorus dropped the rhyme?' / 'Give me 10 ways to say I'm done'..."
            minRows={2}
            className="flex-1 px-3 py-2 rounded-lg bg-gray-900 border border-amber-500/30 text-white text-sm placeholder-gray-500 focus:border-amber-500 focus:outline-none resize-none overflow-hidden" />
          <AIButton label="Ask" loading={loading} onClick={() => ask()} />
        </div>
      </div>

      <div className="flex flex-wrap gap-1.5">
        {quickPrompts.map((qp, i) => (
          <button key={i} onClick={() => ask(qp)}
            className="px-3 py-1.5 rounded-lg text-xs text-gray-400 border border-gray-700 hover:border-amber-500/40 hover:text-amber-400 transition-all text-left">
            {qp}
          </button>
        ))}
      </div>

      {results.map((r) => (
        <div key={r.ts} className="rounded-xl bg-gray-900 border border-gray-700 overflow-hidden">
          <div className="px-3 py-2 bg-gray-800 text-xs text-blue-300 border-b border-gray-700">{r.q}</div>
          <div className="p-3"><Md text={r.a} className="text-sm" /></div>
        </div>
      ))}
    </div>
  );
}

// ============================================================
// REFERENCES
// ============================================================
function ReferenceTab({ song, addToPalette }) {
  const [refs, setRefs] = useState([]);
  const [title, setTitle] = useState("");
  const [lyrics, setLyrics] = useState("");
  const [activeRef, setActiveRef] = useState(0);
  const [ai, setAi] = useState({});
  const [loading, setLoading] = useState({});

  const allLyrics = song.sections.map(s => s.lines.filter(l => !l.muted).map(l => l.text).join("\n")).join("\n");

  const addRef = () => {
    if (!lyrics.trim()) return;
    setRefs(prev => [...prev, { title: title || "Untitled Reference", lyrics }]);
    setActiveRef(refs.length);
    setTitle(""); setLyrics("");
  };

  const compare = async (idx) => {
    setLoading(p => ({ ...p, [idx]: true }));
    const ref = refs[idx];
    const result = await askClaude(
      `Compare my song to this reference track:\n\nREFERENCE: "${ref.title}"\n${ref.lyrics}\n\nMY SONG:\n${allLyrics}\n\nAnalyze: How do they handle similar themes? Rhyme scheme differences? Where are they more specific than me? What devices do they use that I could adapt? Where am I stronger?`,
      song
    );
    setAi(p => ({ ...p, [idx]: result }));
    setLoading(p => ({ ...p, [idx]: false }));
  };

  return (
    <div className="space-y-4">
      <div className="p-4 rounded-xl bg-gray-800/40 border border-gray-700">
        <div className="text-sm font-medium text-gray-300 mb-3">Add a Reference Track</div>
        <input value={title} onChange={e => setTitle(e.target.value)} placeholder="Song title & artist..."
          className="w-full px-3 py-2 rounded-lg bg-gray-900 border border-gray-700 text-white text-sm mb-2 focus:border-amber-500 focus:outline-none" />
        <textarea value={lyrics} onChange={e => setLyrics(e.target.value)} placeholder="Paste lyrics..."
          className="w-full px-3 py-2 rounded-lg bg-gray-900 border border-gray-700 text-white text-sm h-32 resize-y focus:border-amber-500 focus:outline-none" />
        <button onClick={addRef} className="mt-2 px-4 py-2 rounded-lg bg-amber-500 text-black text-sm font-medium hover:bg-amber-400">Add</button>
      </div>

      {refs.map((ref, i) => (
        <div key={i} className="p-4 rounded-xl bg-gray-800/30 border border-gray-700">
          <div className="flex items-center justify-between mb-2">
            <span className="text-sm font-medium text-blue-400">{ref.title}</span>
            <AIButton label="Compare to my song" loading={loading[i]} onClick={() => compare(i)} small />
          </div>
          <pre className="text-xs text-gray-500 whitespace-pre-wrap font-sans max-h-40 overflow-y-auto">{ref.lyrics}</pre>
          {ai[i] && <div className="mt-3 p-3 rounded-lg bg-gray-900 border border-gray-700">
            <Md text={ai[i]} className="text-xs" />
            <div className="mt-1"><SendToPaletteBtn text={ai[i]} source="refs" addToPalette={addToPalette} /></div>
          </div>}
        </div>
      ))}
    </div>
  );
}

// ============================================================
// SIDEBAR — Palette + Persistent Claude Chat (full panel)
// ============================================================
function Sidebar({ song, setSong }) {
  const [tab, setTab] = useState("chat");
  const [prompt, setPrompt] = useState("");
  const [loading, setLoading] = useState(false);
  const [manualText, setManualText] = useState("");
  const [manualSource, setManualSource] = useState("rhymes");
  const [collapsed, setCollapsed] = useState({}); // folder collapse state by source key
  const [editingIdx, setEditingIdx] = useState(null);
  const [editText, setEditText] = useState("");
  const [analysisSectionIdx, setAnalysisSectionIdx] = useState(0);
  const [analysisLoading, setAnalysisLoading] = useState(false);
  const [sectionChat, setSectionChat] = useState({}); // keyed by section index, each is array of {role, text}
  const [sectionPrompt, setSectionPrompt] = useState("");
  const sectionChatRef = useRef(null);

  const palette = song.palette || [];
  const chatHistory = song.sidebarChat || [];
  const allLyrics = song.sections.map(s => `[${s.name}]\n${s.lines.filter(l => !l.muted).map(l => l.text).join("\n")}`).join("\n\n");

  const updatePalette = (newPalette) => setSong({ ...song, palette: newPalette });
  const removeFromPalette = (idx) => updatePalette(palette.filter((_, i) => i !== idx));
  const clearFolder = (src) => updatePalette(palette.filter(p => (p.source || "other") !== src));

  const startEdit = (idx) => { setEditingIdx(idx); setEditText(palette[idx].text); };
  const saveEdit = () => {
    if (editingIdx === null) return;
    const updated = [...palette];
    updated[editingIdx] = { ...updated[editingIdx], text: editText };
    updatePalette(updated);
    setEditingIdx(null);
  };

  const addManual = () => {
    if (!manualText.trim()) return;
    updatePalette([...palette, { text: manualText.trim(), source: manualSource, ts: Date.now() }]);
    setManualText("");
  };

  const askChat = async (q) => {
    const query = q || prompt;
    if (!query.trim()) return;
    setLoading(true);
    const result = await askClaude(`${PRODUCER_VOICE}\n\n${query}\n\nFull song lyrics for reference:\n${allLyrics}\n\n${KAHAN_REFERENCE}\n\n${RHYME_RULES}`, song);
    setSong({ ...song, sidebarChat: [...chatHistory, { q: query, a: result, ts: Date.now() }] });
    setLoading(false);
    if (!q) setPrompt("");
  };

  const clearChat = () => setSong({ ...song, sidebarChat: [] });

  // Build a detailed line map that shows linked groups + paint tags
  const buildSectionLineMap = (section) => {
    const lines = section.lines || [];
    const parts = [];
    let i = 0;
    while (i < lines.length) {
      if (lines[i].muted) { i++; continue; }
      // Find linked group
      let groupEnd = i;
      while (groupEnd < lines.length - 1 && lines[groupEnd]?.linkedDown) groupEnd++;
      const isGroup = groupEnd > i;

      if (isGroup) {
        const groupLines = [];
        for (let j = i; j <= groupEnd; j++) {
          if (lines[j].muted) continue;
          groupLines.push({ idx: j, line: lines[j] });
        }
        parts.push(`LINKED GROUP (lines ${i+1}-${groupEnd+1} — these are ONE thought, judge them together):`);
        groupLines.forEach(({ idx, line }) => {
          const tagStr = buildLineTagStr(line);
          parts.push(`  ${idx+1}. "${line.text}"${tagStr}`);
        });
        i = groupEnd + 1;
      } else {
        const tagStr = buildLineTagStr(lines[i]);
        parts.push(`${i+1}. "${lines[i].text}"${tagStr}`);
        i++;
      }
    }
    return parts.join("\n");
  };

  // Build per-line tag string showing painted roles (syllable-level)
  const buildLineTagStr = (line) => {
    const { tokens } = tokenizeLine(line.text);
    const sylTags = getLineTags(line);
    const painted = [];
    tokens.forEach((tok, ti) => {
      const t = (sylTags[ti]) || [];
      if (t.length) {
        const roles = t.map(r => r === "end" ? "END-RHYME" : r === "internal" ? "INT-RHYME" : r === "hook" ? "LINE+" : r === "assonance" ? "ASSONANCE" : r === "alliteration" ? "ALLITERATION" : r.toUpperCase());
        painted.push(`${tok.text}[${roles.join("+")}]`);
      }
    });
    return painted.length ? `  ← painted: ${painted.join(", ")}` : "";
  };

  const buildSectionContext = (secIdx) => {
    const section = song.sections[secIdx];
    const lineMap = buildSectionLineMap(section);
    const schemeCtx = buildSchemeContext(section);
    const sectionJob = song.concept?.sections?.find(s => section.name.toLowerCase().includes(s.name.split(" - ")[0].toLowerCase().trim()))?.job;

    return `${PRODUCER_VOICE}

${RHYME_RULES}

You're in the room listening to "${section.name}". Here's what the songwriter has:

${lineMap}
${schemeCtx ? `\n${schemeCtx}` : ""}
${sectionJob ? `\nThis section's JOB in the song: "${sectionJob}"\nIs it doing that job?` : ""}

Full song for context:
${allLyrics}`;
  };

  const askSectionChat = async (secIdx, userMsg) => {
    const history = sectionChat[secIdx] || [];
    const isFirst = history.length === 0;
    setAnalysisLoading(true);

    const ctx = buildSectionContext(secIdx);
    let fullPrompt;

    if (isFirst) {
      fullPrompt = `${ctx}

Give me your read on this section. Keep it CONCISE — like notes scribbled on a legal pad during playback. Cover:

• What hits you — lead with feeling, be specific about what's alive
• The rhyme connections — the PAINTED SOUND MAP above lists every word the songwriter tagged. Your job (as instructed there) is to group them by stressed vowel family and show which lines connect to which. Say whether each connection lands. Then notice any UNpainted rhymes you hear that the songwriter might not have tagged yet. Trace the full web of sound — end rhymes, internal rhymes, assonance — across the whole section.
• Linked lines — if any lines are marked as a LINKED GROUP above, they're meant as one continuous thought split across lines. Judge them as a unit. Does the split create tension or momentum? Does the rhyme complete the thought?
• Flow — where does it build, where does it stall
• One weak spot (or "nothing — these all hit") and one move you'd try

Talk like you're in the room. No headers, no bullet essays. Short and real.`;
    } else {
      // Build conversation thread
      const thread = history.map(m => m.role === "user" ? `Songwriter: ${m.text}` : `You said: ${m.text}`).join("\n\n");
      fullPrompt = `${ctx}

Previous conversation about this section:
${thread}

Songwriter now says: ${userMsg}

Respond as the producer. They might be pushing back, asking you to go deeper on something, or steering the conversation. Be real, stay concise. If they're right and you were wrong, own it. If you disagree, say why — but as a collaborator, not a critic.`;
    }

    const result = await askClaude(fullPrompt, song);
    const newHistory = [...history];
    if (userMsg) newHistory.push({ role: "user", text: userMsg });
    newHistory.push({ role: "ai", text: result });
    setSectionChat(prev => ({ ...prev, [secIdx]: newHistory }));
    setAnalysisLoading(false);
    setSectionPrompt("");
  };

  const quickPrompts = [
    "Where am I being too vague?",
    "Write a possible bridge",
    "Which line should this song build around?",
    "Give me 10 ways to say 'I'm tired of this'",
    "What if verse 2 came first?",
    "Write 3 possible pre-choruses",
  ];

  // Group palette items by source
  const grouped = {};
  palette.forEach((item, idx) => {
    const src = item.source || "other";
    if (!grouped[src]) grouped[src] = [];
    grouped[src].push({ ...item, _idx: idx });
  });

  const folderConfig = [
    { key: "rhymes", label: "Rhymes", icon: "🔤", color: "#f59e0b" },
    { key: "words", label: "Words", icon: "🌌", color: "#3b82f6" },
    { key: "images", label: "Images", icon: "📷", color: "#10b981" },
    { key: "inspiration", label: "Ideas", icon: "💡", color: "#a855f7" },
    { key: "workshop", label: "From Workshop", icon: "🔬", color: "#ef4444" },
    { key: "concept", label: "Concept", icon: "🧭", color: "#f97316" },
    { key: "map", label: "Song Map", icon: "🗺️", color: "#06b6d4" },
    { key: "partner", label: "From Chat", icon: "✦", color: "#eab308" },
    { key: "refs", label: "References", icon: "🎵", color: "#8b5cf6" },
    { key: "other", label: "Other", icon: "📝", color: "#6b7280" },
  ];

  const chatRef = useRef(null);
  useEffect(() => {
    if (chatRef.current) chatRef.current.scrollTop = chatRef.current.scrollHeight;
  }, [chatHistory.length]);

  useEffect(() => {
    if (sectionChatRef.current) sectionChatRef.current.scrollTop = sectionChatRef.current.scrollHeight;
  }, [sectionChat, analysisSectionIdx]);

  const toggleFolder = (key) => setCollapsed(p => ({ ...p, [key]: !p[key] }));

  return (
    <div className="flex-shrink-0 flex flex-col bg-gray-900/80 border-l border-gray-800" style={{ width: "460px", height: "100vh", position: "sticky", top: 0 }}>
      {/* Panel header */}
      <div className="px-4 py-3 border-b border-gray-800 bg-gray-900/90">
        <div className="flex items-center gap-3">
          <button onClick={() => setTab("chat")}
            className={`px-3 py-1.5 rounded-lg text-xs font-medium transition-all ${tab === "chat" ? "bg-amber-500/15 text-amber-400 border border-amber-500/30" : "text-gray-500 hover:text-gray-300 border border-transparent"}`}>
            ✦ Partner
          </button>
          <button onClick={() => setTab("section")}
            className={`px-3 py-1.5 rounded-lg text-xs font-medium transition-all ${tab === "section" ? "bg-amber-500/15 text-amber-400 border border-amber-500/30" : "text-gray-500 hover:text-gray-300 border border-transparent"}`}>
            Section Check
          </button>
          <button onClick={() => setTab("palette")}
            className={`px-3 py-1.5 rounded-lg text-xs font-medium transition-all ${tab === "palette" ? "bg-amber-500/15 text-amber-400 border border-amber-500/30" : "text-gray-500 hover:text-gray-300 border border-transparent"}`}>
            Palette {palette.length > 0 && <span className="ml-1 px-1.5 rounded-full bg-amber-500/20 text-amber-400 text-[10px]">{palette.length}</span>}
          </button>
        </div>
      </div>

      {/* CHAT TAB */}
      <div style={{ display: tab === "chat" ? "flex" : "none", flexDirection: "column", flex: 1, minHeight: 0 }}>
        {/* Messages */}
        <div ref={chatRef} className="flex-1 overflow-y-auto p-3 space-y-3">
          {chatHistory.length === 0 && (
            <div className="space-y-2 pt-2">
              <div className="text-xs text-gray-500 font-medium">Ask anything about your song</div>
              <div className="grid grid-cols-2 gap-1.5">
                {quickPrompts.map((qp, i) => (
                  <button key={i} onClick={() => askChat(qp)}
                    className="text-left px-2.5 py-2 rounded-lg text-xs text-gray-500 border border-gray-800 hover:border-amber-500/40 hover:text-amber-400 transition-all leading-tight">
                    {qp}
                  </button>
                ))}
              </div>
            </div>
          )}
          {chatHistory.map((msg, i) => (
            <div key={i} className="space-y-1.5">
              <div className="px-3 py-2 rounded-lg bg-blue-500/10 border border-blue-500/20 text-xs text-blue-300">{msg.q}</div>
              <div className="px-3 py-2 rounded-lg bg-gray-800/80 border border-gray-700/50">
                <Md text={msg.a} className="text-xs" />
                <button onClick={() => updatePalette([...palette, { text: msg.a.slice(0, 500), source: "partner", ts: Date.now() }])}
                  className="mt-2 text-[10px] text-gray-600 hover:text-amber-400 transition-colors">+ save to palette</button>
              </div>
            </div>
          ))}
          {loading && <div className="text-xs text-gray-500 animate-pulse px-1">Thinking...</div>}
        </div>

        {/* Chat input */}
        <div className="p-3 border-t border-gray-800">
          {chatHistory.length > 0 && (
            <div className="flex justify-end mb-2">
              <button onClick={clearChat} className="text-[10px] text-gray-700 hover:text-gray-400 transition-colors">clear history</button>
            </div>
          )}
          <div className="flex gap-2">
            <textarea value={prompt} onChange={e => setPrompt(e.target.value)}
              onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); askChat(); } }}
              placeholder="Ask about your song... (Shift+Enter for new line)"
              rows={2}
              className="flex-1 px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-xs placeholder-gray-600 focus:border-amber-500 focus:outline-none resize-none" />
            <button onClick={() => askChat()} disabled={loading || !prompt.trim()}
              className="self-end px-3 py-2 rounded-lg bg-amber-500/20 text-amber-400 text-xs font-medium border border-amber-500/30 hover:bg-amber-500/30 disabled:opacity-40 transition-all">
              {loading ? "..." : "Ask"}
            </button>
          </div>
        </div>
      </div>

      {/* SECTION CHECK TAB */}
      <div style={{ display: tab === "section" ? "flex" : "none", flexDirection: "column", flex: 1, minHeight: 0 }}>
        {/* Section picker */}
        <div className="px-4 py-3 border-b border-gray-800 space-y-2">
          <div className="flex gap-1.5 flex-wrap">
            {song.sections.map((s, i) => (
              <button key={i} onClick={() => setAnalysisSectionIdx(i)}
                className={`px-2.5 py-1 rounded-lg text-[11px] font-medium transition-all ${analysisSectionIdx === i ? "bg-amber-500/15 text-amber-400 border border-amber-500/30" : "text-gray-500 border border-gray-700/60 hover:text-gray-300"}`}>
                {s.name}{(sectionChat[i]?.length || 0) > 0 && <span className="ml-1 text-[9px] text-amber-500/50">•</span>}
              </button>
            ))}
          </div>
          {!(sectionChat[analysisSectionIdx]?.length > 0) && (
            <button onClick={() => askSectionChat(analysisSectionIdx, null)} disabled={analysisLoading}
              className="w-full py-2 rounded-lg bg-amber-500/15 text-amber-400 text-xs font-medium border border-amber-500/30 hover:bg-amber-500/25 disabled:opacity-40 transition-all">
              {analysisLoading ? "Listening..." : `Listen to "${song.sections[analysisSectionIdx]?.name || "Section"}"`}
            </button>
          )}
        </div>

        {/* Conversation */}
        <div ref={sectionChatRef} className="flex-1 overflow-y-auto p-3 space-y-2.5">
          {!(sectionChat[analysisSectionIdx]?.length > 0) && !analysisLoading && (
            <div className="text-center py-8 space-y-2">
              <div className="text-gray-500 text-sm">Pick a section and listen</div>
              <div className="text-gray-600 text-xs leading-relaxed">
                Full producer read with your painted rhymes,<br />linked lines, and the section's job in the song.
              </div>
            </div>
          )}
          {(sectionChat[analysisSectionIdx] || []).map((msg, i) => (
            <div key={i}>
              {msg.role === "user" ? (
                <div className="px-3 py-2 rounded-lg bg-blue-500/10 border border-blue-500/20 text-xs text-blue-300">{msg.text}</div>
              ) : (
                <div className="px-3 py-2 rounded-lg bg-gray-800/80 border border-gray-700/50">
                  <Md text={msg.text} className="text-xs" />
                  <button onClick={() => updatePalette([...palette, { text: msg.text.slice(0, 500), source: "workshop", ts: Date.now() }])}
                    className="mt-1.5 text-[10px] text-gray-600 hover:text-amber-400 transition-colors">+ save to palette</button>
                </div>
              )}
            </div>
          ))}
          {analysisLoading && <div className="text-xs text-gray-500 animate-pulse px-1">Listening...</div>}
        </div>

        {/* Follow-up input */}
        {(sectionChat[analysisSectionIdx]?.length > 0) && (
          <div className="p-3 border-t border-gray-800 space-y-2">
            {/* Quick follow-ups */}
            <div className="flex gap-1.5 flex-wrap">
              {["Go deeper on the rhymes", "What about the linked lines?", "Re-listen (I changed stuff)", "Is it doing its job in the song?"].map((qp, i) => (
                <button key={i} onClick={() => { if (qp === "Re-listen (I changed stuff)") { setSectionChat(prev => ({ ...prev, [analysisSectionIdx]: [] })); setTimeout(() => askSectionChat(analysisSectionIdx, null), 50); } else { askSectionChat(analysisSectionIdx, qp); } }}
                  disabled={analysisLoading}
                  className="px-2 py-1 rounded text-[10px] text-gray-500 border border-gray-800 hover:border-amber-500/40 hover:text-amber-400 transition-all disabled:opacity-30">
                  {qp}
                </button>
              ))}
            </div>
            <div className="flex gap-2">
              <textarea value={sectionPrompt} onChange={e => setSectionPrompt(e.target.value)}
                onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); if (sectionPrompt.trim()) askSectionChat(analysisSectionIdx, sectionPrompt); } }}
                placeholder="Push back, ask a question, steer the conversation..."
                rows={2}
                className="flex-1 px-3 py-2 rounded-lg bg-gray-800 border border-gray-700 text-white text-xs placeholder-gray-600 focus:border-amber-500 focus:outline-none resize-none" />
              <button onClick={() => { if (sectionPrompt.trim()) askSectionChat(analysisSectionIdx, sectionPrompt); }}
                disabled={analysisLoading || !sectionPrompt.trim()}
                className="self-end px-3 py-2 rounded-lg bg-amber-500/20 text-amber-400 text-xs font-medium border border-amber-500/30 hover:bg-amber-500/30 disabled:opacity-40 transition-all">
                {analysisLoading ? "..." : "Send"}
              </button>
            </div>
            <div className="flex justify-end">
              <button onClick={() => setSectionChat(prev => ({ ...prev, [analysisSectionIdx]: [] }))}
                className="text-[10px] text-gray-700 hover:text-gray-400 transition-colors">clear this conversation</button>
            </div>
          </div>
        )}
      </div>

      {/* PALETTE TAB */}
      <div style={{ display: tab === "palette" ? "flex" : "none", flexDirection: "column", flex: 1, minHeight: 0 }}>
        {/* Quick add bar */}
        <div className="p-3 border-b border-gray-800">
          <div className="flex gap-2">
            <select value={manualSource} onChange={e => setManualSource(e.target.value)}
              className="px-2 py-1.5 rounded-lg bg-gray-800 border border-gray-700 text-xs text-gray-400 focus:outline-none focus:border-amber-500">
              {folderConfig.map(f => <option key={f.key} value={f.key}>{f.label}</option>)}
            </select>
            <input value={manualText} onChange={e => setManualText(e.target.value)}
              onKeyDown={e => { if (e.key === "Enter") addManual(); }}
              placeholder="Type to add..."
              className="flex-1 px-3 py-1.5 rounded-lg bg-gray-800 border border-gray-700 text-xs text-white placeholder-gray-600 focus:outline-none focus:border-amber-500" />
            <button onClick={addManual}
              className="px-3 py-1.5 rounded-lg bg-amber-500/20 text-amber-400 text-xs font-medium border border-amber-500/30 hover:bg-amber-500/30 transition-all">+</button>
          </div>
        </div>

        {/* Folders */}
        <div className="flex-1 overflow-y-auto p-3 space-y-1">
          {palette.length === 0 ? (
            <div className="text-center py-8 space-y-2">
              <div className="text-gray-500 text-sm">Your creative palette</div>
              <div className="text-gray-600 text-xs leading-relaxed">
                Collect rhymes, words, images, and ideas here as you work.<br />
                Use the <span className="text-amber-400 font-medium">+ palette</span> buttons on any tab, or type above.
              </div>
            </div>
          ) : (
            folderConfig.filter(f => grouped[f.key]?.length > 0).map(folder => {
              const items = grouped[folder.key] || [];
              const isCollapsed = collapsed[folder.key];
              return (
                <div key={folder.key} className="rounded-xl border border-gray-800 overflow-hidden">
                  {/* Folder header */}
                  <button onClick={() => toggleFolder(folder.key)}
                    className="w-full flex items-center gap-2 px-3 py-2 bg-gray-800/50 hover:bg-gray-800/80 transition-all text-left">
                    <span className="text-sm">{folder.icon}</span>
                    <span className="text-xs font-medium flex-1" style={{ color: folder.color }}>{folder.label}</span>
                    <span className="text-[10px] text-gray-600">{items.length}</span>
                    <span className="text-gray-600 text-[10px]">{isCollapsed ? "▶" : "▼"}</span>
                  </button>

                  {/* Folder items */}
                  {!isCollapsed && (
                    <div className="px-2 py-1.5 space-y-1 bg-gray-900/40">
                      {items.map(item => (
                        <div key={item._idx} className="group rounded-lg px-2.5 py-1.5 hover:bg-gray-800/60 transition-all">
                          {editingIdx === item._idx ? (
                            <div className="flex gap-1.5">
                              <input value={editText} onChange={e => setEditText(e.target.value)}
                                onKeyDown={e => { if (e.key === "Enter") saveEdit(); if (e.key === "Escape") setEditingIdx(null); }}
                                ref={el => { if (el) setTimeout(() => el.focus(), 0); }}
                                className="flex-1 px-2 py-1 rounded bg-gray-800 border border-amber-500/50 text-xs text-white focus:outline-none" />
                              <button onClick={saveEdit} className="text-[10px] text-amber-400 hover:text-amber-300">save</button>
                              <button onClick={() => setEditingIdx(null)} className="text-[10px] text-gray-600 hover:text-gray-400">esc</button>
                            </div>
                          ) : (
                            <>
                              <div className="text-xs text-gray-300 leading-relaxed" style={{ maxHeight: "60px", overflow: "hidden" }}>{item.text}</div>
                              <div className="flex items-center gap-2 mt-1 opacity-0 group-hover:opacity-100 transition-opacity">
                                <button onClick={() => startEdit(item._idx)} className="text-[10px] text-gray-600 hover:text-amber-400 transition-colors">edit</button>
                                <button onClick={() => removeFromPalette(item._idx)} className="text-[10px] text-gray-600 hover:text-red-400 transition-colors">remove</button>
                              </div>
                            </>
                          )}
                        </div>
                      ))}
                      <div className="flex justify-end px-1 pt-0.5 pb-1">
                        <button onClick={() => clearFolder(folder.key)} className="text-[10px] text-gray-700 hover:text-red-400 transition-colors">clear {folder.label.toLowerCase()}</button>
                      </div>
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
}

// Small "send to palette" button used across tabs
function SendToPaletteBtn({ text, source, addToPalette }) {
  if (!addToPalette) return null;
  return (
    <button onClick={() => addToPalette(text, source)}
      className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded text-[10px] text-gray-600 hover:text-amber-400 hover:bg-amber-500/10 transition-all"
      title="Save to palette">
      + palette
    </button>
  );
}

// ============================================================
// MAIN APP
// ============================================================
export default function SongwritingStudio() {
  const [song, setSong] = usePersistentSong();
  const [activeTab, setActiveTab] = useState("workshop");
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [copiedLyrics, setCopiedLyrics] = useState(false);
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState("");
  const importRef = useRef(null);

  const addToPalette = useCallback((text, source) => {
    setSong(prev => {
      if (!prev) return prev;
      const palette = [...(prev.palette || []), { text: (text || "").slice(0, 500), source, ts: Date.now() }];
      return { ...prev, palette };
    });
  }, [setSong]);

  const handleImport = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = JSON.parse(ev.target.result);
        if (data.title && data.sections) setSong(data);
      } catch {}
    };
    reader.readAsText(file);
    e.target.value = "";
  };

  if (!song) return (
    <div className="min-h-screen bg-gray-950 text-white">
      <SongSetup onStart={setSong} />
      <div className="max-w-2xl mx-auto px-6 pb-8">
        <div className="text-center border-t border-gray-800 pt-4 mt-4">
          <input type="file" accept=".json" ref={importRef} onChange={handleImport} className="hidden" />
          <button onClick={() => importRef.current?.click()}
            className="px-4 py-2 rounded-lg text-xs text-gray-400 border border-gray-700 hover:text-amber-400 hover:border-amber-500/40 transition-all">
            Import a saved song (.json)
          </button>
        </div>
      </div>
    </div>
  );

  const tabs = [
    { id: "concept", label: "Concept", icon: "🧭" },
    { id: "workshop", label: "Line Workshop", icon: "🔬" },
    { id: "words", label: "Word Universe", icon: "🌌" },
    { id: "images", label: "Images", icon: "📷" },
    { id: "rhymes", label: "Rhymes", icon: "🔤" },
    { id: "map", label: "Map", icon: "🗺️" },
    { id: "inspiration", label: "Inspiration", icon: "💡" },
    { id: "refs", label: "References", icon: "🎵" },
  ];

  return (
    <div className="min-h-screen bg-gray-950 text-white">
      <div className="flex" style={{ maxWidth: sidebarOpen ? "1560px" : "1024px", margin: "0 auto", transition: "max-width 0.2s" }}>
        {/* Main content */}
        <div className="flex-1 min-w-0 p-4 sm:p-6">
          <div className="flex items-center justify-between mb-4">
            <div>
              {editingTitle ? (
                <input
                  autoFocus
                  value={titleDraft}
                  onChange={e => setTitleDraft(e.target.value)}
                  onKeyDown={e => {
                    if (e.key === "Enter") { if (titleDraft.trim()) setSong(prev => ({ ...prev, title: titleDraft.trim() })); setEditingTitle(false); }
                    if (e.key === "Escape") setEditingTitle(false);
                  }}
                  onBlur={() => { if (titleDraft.trim()) setSong(prev => ({ ...prev, title: titleDraft.trim() })); setEditingTitle(false); }}
                  className="text-xl font-bold bg-transparent border-b-2 border-amber-500 text-amber-400 outline-none w-full"
                />
              ) : (
                <h1 className="text-xl font-bold bg-gradient-to-r from-amber-400 to-orange-500 bg-clip-text text-transparent cursor-pointer hover:opacity-80 transition-opacity"
                  onClick={() => { setTitleDraft(song.title); setEditingTitle(true); }}
                  title="Click to rename">{song.title}</h1>
              )}
              <div className="flex items-center gap-2 mt-0.5">
                {song.key && <span className="text-xs font-mono text-gray-500">{song.key}</span>}
                {song.feel && <><span className="text-xs text-gray-700">|</span><span className="text-xs text-gray-500 italic">{song.feel}</span></>}
                <span className="text-xs text-gray-700">|</span>
                <span className="text-[10px] text-green-600/70 flex items-center gap-1">
                  <span className="w-1.5 h-1.5 rounded-full bg-green-500/60 inline-block" />
                  auto-saved
                </span>
              </div>
            </div>
            <div className="flex gap-2">
              <button onClick={() => setSidebarOpen(p => !p)}
                className={`px-2 py-1.5 rounded-lg text-xs border transition-all ${sidebarOpen ? "text-amber-400 border-amber-500/30 bg-amber-500/10" : "text-gray-500 border-gray-700 hover:text-amber-400"}`}
                title={sidebarOpen ? "Hide sidebar" : "Show sidebar"}>
                {sidebarOpen ? "◀ Sidebar" : "▶ Sidebar"}
              </button>
              <button onClick={() => { exportLyrics(song); setCopiedLyrics(true); setTimeout(() => setCopiedLyrics(false), 2000); }}
                className="px-3 py-1.5 rounded-lg text-xs border transition-all text-green-400 border-green-500/30 hover:bg-green-500/10">
                {copiedLyrics ? "✓ Copied!" : "Copy Lyrics"}
              </button>
              <button onClick={() => exportBoth(song)}
                className="px-3 py-1.5 rounded-lg text-xs text-amber-400 border border-amber-500/30 hover:bg-amber-500/10 transition-all">
                Export
              </button>
              <button onClick={() => { saveSongToLibrary(song); saveToWindow(null); setSong(null); }}
                className="px-3 py-1.5 rounded-lg text-xs text-gray-500 border border-gray-700 hover:text-white hover:border-gray-500 transition-all">
                New Song
              </button>
            </div>
          </div>

          <div className="flex gap-0.5 p-1 bg-gray-900 rounded-xl overflow-x-auto mb-5">
            {tabs.map(t => (
              <button key={t.id} onClick={() => setActiveTab(t.id)}
                className={`flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium whitespace-nowrap transition-all ${activeTab === t.id ? "bg-gray-800 text-white shadow-lg" : "text-gray-500 hover:text-gray-300"}`}>
                <span className="text-sm">{t.icon}</span>
                <span className="hidden sm:inline">{t.label}</span>
              </button>
            ))}
          </div>

          <div className="min-h-96">
            <div style={{ display: activeTab === "concept" ? "block" : "none" }}><ConceptTab song={song} setSong={setSong} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "workshop" ? "block" : "none" }}><LineWorkshop song={song} setSong={setSong} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "words" ? "block" : "none" }}><WordCloudTab song={song} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "images" ? "block" : "none" }}><MetaphorTab song={song} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "rhymes" ? "block" : "none" }}><RhymeTab song={song} setSong={setSong} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "map" ? "block" : "none" }}><SongMapTab song={song} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "inspiration" ? "block" : "none" }}><InspirationTab song={song} addToPalette={addToPalette} /></div>
            <div style={{ display: activeTab === "refs" ? "block" : "none" }}><ReferenceTab song={song} addToPalette={addToPalette} /></div>
          </div>
        </div>

        {/* Sidebar — always mounted, toggled via display */}
        <div style={{ display: sidebarOpen ? "flex" : "none" }}>
          <Sidebar song={song} setSong={setSong} />
        </div>
      </div>
    </div>
  );
}