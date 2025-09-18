/* eslint-disable @typescript-eslint/explicit-function-return-type, @typescript-eslint/no-explicit-any, guard-for-in */

import {
  BaseSuggestionProvider,
  ISuggestion,
} from "@pnp/modern-search-extensibility";
import { SPHttpClient } from "@microsoft/sp-http";

// ------------------ USC SCOPE (your lists/libraries) ------------------
const SOURCES = [
  // FAQs
  {
    name: "FAQs",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/FAQs",
    urlField: "Link", // opens this when present
    textFields: ["Question", "Answer"], // used for NLP scoring
  },
  // Training (custom list with links to videos)
  {
    name: "Training",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Training",
    urlField: "ClipLink",
    textFields: ["Description", "Topics"],
  },
  // Cognos Training Videos (playlist-like list; no single default URL)
  {
    name: "Cognos Training Videos",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Cognos%20Training%20Videos",
    urlField: null, // fall back to Path if no dedicated link field
    textFields: [], // add if you later create a Description column
  },
  // Featured Resources (list with per-item links)
  {
    name: "Featured Resources",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Playlist%20Test",
    urlField: null, // if you have a link column, set it here
    textFields: [],
  },
  // Glossary Terms
  {
    name: "Glossary Terms",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Glossary%20Terms",
    urlField: "Link", // if no Link, set null to open item
    textFields: ["Definition"],
  },
  // Reports / Dashboards (Power Automate list)
  {
    name: "Reports",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Reports_Power_Automate",
    urlField: null, // if you add a ReportLink column, set it here
    textFields: ["ProjectName", "Name"], // common columns you showed
  },
  // Tableau Training Videos (second playlist list)
  {
    name: "Tableau Training Videos",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Business%20Intelligence%20Training%20Videos",
    urlField: null,
    textFields: [],
  },
];

const ROW_LIMIT = 8; // shown in dropdown
const CANDIDATES = 24; // initial pool for re-ranking
const STOPWORDS =
  "a an and are as at be by do for from how i in is it my of on or our that the their these this to what where who with you your can".split(
    " "
  );

// ------------------ NLP helpers ------------------
function norm(s: string): string {
  return s
    .toLowerCase()
    .replace(/[^a-z0-9\s"]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}
function esc(s: string): string {
  return s.replace(/['"]/g, "");
}

function parseQuery(raw: string): {
  phrases: string[];
  terms: string[];
  intent: "task" | "training" | "glossary" | "reports" | "general";
} {
  const q = norm(raw);
  // quoted phrases
  const phrases: string[] = [];
  const rx = /"([^"]+)"/g;
  let m: RegExpExecArray | null;
  while ((m = rx.exec(q)) !== null) phrases.push(m[1]);
  // remaining tokens minus stopwords/very short
  const tokens = q
    .replace(/"[^"]+"/g, " ")
    .split(" ")
    .filter(Boolean);
  const terms: string[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (STOPWORDS.indexOf(t) >= 0) continue;
    if (t.length <= 2) continue;
    terms.push(t);
  }
  // intents
  let intent: "task" | "training" | "glossary" | "reports" | "general" =
    "general";
  //   if (q.startsWith('how to') || q.startsWith('how do i') || q.indexOf('where can i')>=0) intent = 'task';
  //   if (q.startsWith('what is') || q.startsWith('define') || q.indexOf('meaning of')>=0)    intent = 'glossary';
  if (
    q.indexOf("how to") === 0 ||
    q.indexOf("how do i") === 0 ||
    q.indexOf("where can i") >= 0
  )
    intent = "task";
  if (
    q.indexOf("what is") === 0 ||
    q.indexOf("define") === 0 ||
    q.indexOf("meaning of") >= 0
  )
    intent = "glossary";
  if (
    q.indexOf("video") >= 0 ||
    q.indexOf("training") >= 0 ||
    q.indexOf("tutorial") >= 0 ||
    q.indexOf("watch") >= 0
  )
    intent = "training";
  if (
    q.indexOf("report") >= 0 ||
    q.indexOf("dashboard") >= 0 ||
    q.indexOf("power automate") >= 0
  )
    intent = "reports";
  return { phrases, terms, intent };
}

// synonyms/aliases typical for your site
const SYN: { [k: string]: string[] } = {
  "how to": ["guide", "steps", "tutorial"],
  tableau: ["bi", "analytics"],
  cognos: ["ibm cognos", "report", "reports"],
  vpn: ["virtual private network"],
  pto: ["time off", "vacation", "leave"],
  report: ["dashboard", "analysis", "summary"],
  reports: ["dashboards", "analyses", "summaries"],
  "power automate": ["powerautomate", "flow"],
};

function expandTerms(terms: string[], raw: string): string[] {
  const set: { [k: string]: boolean } = {};
  function add(s: string) {
    const t = norm(s);
    if (t) set[t] = true;
  }
  for (let i = 0; i < terms.length; i++) add(terms[i]);
  const words = norm(raw).split(" ").filter(Boolean);
  for (let i = 0; i + 1 < words.length; i++) {
    const phr = words[i] + " " + words[i + 1];
    const syns = SYN[phr];
    if (syns) for (let j = 0; j < syns.length; j++) add(syns[j]);
  }
  for (let i = 0; i < words.length; i++) {
    const syns = SYN[words[i]];
    if (syns) for (let j = 0; j < syns.length; j++) add(syns[j]);
  }
  const out: string[] = [];
  for (const k in set) out.push(k);
  return out;
}

// quick similarity: prefix > substring > bigram dice
function similarity(a: string, b: string): number {
  a = norm(a);
  b = norm(b);
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (b.indexOf(a) === 0 || a.indexOf(b) === 0) return 0.9;
  if (b.indexOf(a) >= 0 || a.indexOf(b) >= 0) return 0.7;
  function bigrams(s: string) {
    const v: string[] = [];
    for (let i = 0; i < s.length - 1; i++) v.push(s.slice(i, i + 2));
    return v;
  }
  const A = bigrams(a),
    B = bigrams(b);
  const SB: { [k: string]: boolean } = {};
  for (let i = 0; i < B.length; i++) SB[B[i]] = true;
  let inter = 0;
  for (let i = 0; i < A.length; i++) if (SB[A[i]]) inter++;
  return (2 * inter) / (A.length + B.length || 1);
}

// ------------------ KQL builders ------------------
function buildScopeKql(listPaths: string[], siteUrl: string): string {
  const items: string[] = [];
  for (let i = 0; i < listPaths.length; i++)
    items.push(`Path:"${listPaths[i]}"`);
  const docScope = `(IsDocument:1 AND Path:"${siteUrl}")`;
  const listScope = items.length ? `(${items.join(" OR ")})` : "";
  return listScope ? `(${docScope} OR ${listScope})` : docScope;
}

function buildTextKql(
  raw: string,
  expanded: string[],
  phrases: string[],
  intent: string
): string {
  const ors: string[] = [];
  for (let i = 0; i < expanded.length; i++) {
    const t = esc(expanded[i]);
    ors.push(`Title:${t}*`, `FileName:${t}*`, `${t}`); // include general content
  }
  const boosts: string[] = [`XRANK(cb=260) Title:"${esc(raw)}"`];
  for (let i = 0; i < phrases.length; i++)
    boosts.push(`XRANK(cb=220) "${esc(phrases[i])}"`);

  // intent-driven scope boosts
  if (intent === "task" || intent === "training") {
    const fav: string[] = [];
    for (let i = 0; i < SOURCES.length; i++)
      if (
        SOURCES[i].name === "FAQs" ||
        SOURCES[i].name === "Training" ||
        SOURCES[i].name.indexOf("Video") >= 0
      )
        fav.push(`Path:"${SOURCES[i].path}"`);
    if (fav.length) boosts.push(`XRANK(cb=160) (${fav.join(" OR ")})`);
  }
  if (intent === "glossary") {
    for (let i = 0; i < SOURCES.length; i++)
      if (SOURCES[i].name === "Glossary Terms")
        boosts.push(`XRANK(cb=180) Path:"${SOURCES[i].path}"`);
  }
  if (intent === "reports") {
    for (let i = 0; i < SOURCES.length; i++)
      if (SOURCES[i].name === "Reports")
        boosts.push(`XRANK(cb=180) Path:"${SOURCES[i].path}"`);
  }

  return `(${ors.join(" OR ")}) ${boosts.join(" ")}`;
}

// read one or more fields for an item (handles hyperlink objects)
async function readItemFields(
  sp: SPHttpClient,
  webUrl: string,
  listId: string,
  itemId: number,
  fields: string[]
): Promise<{ [k: string]: any }> {
  if (!fields || !fields.length) return {};
  const select = ["Id", "Title"].concat(fields).join(",");
  const resp = await sp.get(
    `${webUrl}/_api/web/lists(guid'${listId}')/items(${itemId})?$select=${select}`,
    SPHttpClient.configurations.v1
  );
  if (!resp.ok) return {};
  const j: any = await resp.json();
  const out: { [k: string]: any } = {};
  for (let i = 0; i < fields.length; i++) {
    const f = fields[i];
    const v: any = j[f];
    out[f] = v && typeof v === "object" && v.Url ? v.Url : v || "";
  }
  return out;
}

export class SiteDocsSuggestionsProvider extends BaseSuggestionProvider<{}> {
  public async getSuggestions(term: string): Promise<ISuggestion[]> {
    const raw = term ? term.trim() : "";
    if (!raw) return [];

    const webUrl = this.context.pageContext.web.absoluteUrl;

    // 1) parse + expand from full sentences
    const parsed = parseQuery(raw);
    const expanded = expandTerms(parsed.terms, raw);

    // 2) fetch a candidate pool (fast, security-trimmed)
    const scopeKql = buildScopeKql(
      SOURCES.map((s) => s.path),
      webUrl
    );
    const textKql = buildTextKql(raw, expanded, parsed.phrases, parsed.intent);
    const kql = `${scopeKql} AND ${textKql}`;

    const url =
      `${webUrl}/_api/search/query?querytext='${encodeURIComponent(kql)}'` +
      `&rowlimit=${CANDIDATES}` +
      `&selectproperties='Title,Path,FileType,ListId,ListItemId,HitHighlightedSummary,LastModifiedTime'` +
      `&trimduplicates=true`;

    const resp = await this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1
    );
    const data: any = await resp.json();
    const rows: any[] =
      (data &&
        data.PrimaryQueryResult &&
        data.PrimaryQueryResult.RelevantResults &&
        data.PrimaryQueryResult.RelevantResults.Table &&
        data.PrimaryQueryResult.RelevantResults.Table.Rows) ||
      [];

    // 3) enrich + compute closeness
    const scored: Array<{ score: number; sug: ISuggestion }> = [];

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      const cellsArr: any[] = row.Cells || [];
      const cells: { [k: string]: any } = {};
      for (let i = 0; i < cellsArr.length; i++)
        cells[cellsArr[i].Key] = cellsArr[i].Value;

      const title = cells.Title || cells.Path;
      const path = String(cells.Path || "");
      const listId = String(cells.ListId || "");
      const itemId = Number(cells.ListItemId || 0);
      const summary = String(cells.HitHighlightedSummary || "");

      // find which source
      let src: any = null;
      for (let i = 0; i < SOURCES.length; i++)
        if (path.indexOf(SOURCES[i].path) === 0) {
          src = SOURCES[i];
          break;
        }

      // get destination URL + descriptive fields
      let finalUrl: string = path;
      let textBlob = String(title) + " " + summary;

      if (src) {
        // destination link (Link/ClipLink/etc.)
        if (src.urlField) {
          const linkObj = await readItemFields(
            this.context.spHttpClient,
            webUrl,
            listId,
            itemId,
            [src.urlField]
          );
          if (linkObj[src.urlField]) finalUrl = String(linkObj[src.urlField]);
        }
        // extra text for NLP
        if (src.textFields && src.textFields.length) {
          const extra = await readItemFields(
            this.context.spHttpClient,
            webUrl,
            listId,
            itemId,
            src.textFields
          );
          for (let i = 0; i < src.textFields.length; i++) {
            const f = src.textFields[i];
            if (extra[f]) textBlob += " " + String(extra[f]);
          }
        }
      }

      // similarity score (title heavier than body)
      let s =
        similarity(raw, String(title)) * 100 + similarity(raw, textBlob) * 50;

      // intent nudges
      if (
        (parsed.intent === "task" || parsed.intent === "training") &&
        src &&
        (src.name === "FAQs" ||
          src.name === "Training" ||
          src.name.indexOf("Video") >= 0)
      )
        s += 12;
      if (parsed.intent === "glossary" && src && src.name === "Glossary Terms")
        s += 14;
      if (parsed.intent === "reports" && src && src.name === "Reports") s += 14;

      // tool keyword nudges (Tableau/Cognos)
      const qn = norm(raw);
      if (
        qn.indexOf("tableau") >= 0 &&
        String(title).toLowerCase().indexOf("tableau") >= 0
      )
        s += 6;
      if (
        qn.indexOf("cognos") >= 0 &&
        String(title).toLowerCase().indexOf("cognos") >= 0
      )
        s += 6;

      scored.push({
        score: s,
        sug: {
          displayText: src ? `[${src.name}] ${title}` : title,
          value: String(title), // what gets inserted into the box
          payload: { url: finalUrl }, // you can use this to navigate on select if desired
        } as ISuggestion,
      });
    }

    // 4) return the closest N
    scored.sort((a, b) => b.score - a.score);
    return scored.slice(0, ROW_LIMIT).map((x) => x.sug);
  }
}
