/* eslint-disable @typescript-eslint/explicit-function-return-type, @typescript-eslint/no-explicit-any, guard-for-in */

import {
  BaseSuggestionProvider,
  ISuggestion,
} from "@pnp/modern-search-extensibility";
import { SPHttpClient } from "@microsoft/sp-http";
import {
  IPropertyPaneGroup,
  PropertyPaneTextField,
  PropertyPaneToggle,
} from "@microsoft/sp-property-pane";
// Define properties interface for configuration
export interface ISiteDocsSuggestionsProviderProperties {
  maxSuggestions: number;
  enableZeroTerm: boolean;
  searchTimeout: number;
  enableDebugLogging: boolean;
}

interface DataSource {
  name: string;
  path: string;
  urlField: string | null;
  textFields: string[];
  priority: "critical" | "high" | "medium" | "low";
  intentWeights: {
    task: number;
    training: number;
    glossary: number;
    reports: number;
    general: number;
  };
  toolRelevance: {
    tableau: number;
    cognos: number;
    general: number;
  };
}

const ENHANCED_SOURCES: DataSource[] = [
  {
    name: "FAQs",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/FAQs",
    urlField: "Link",
    textFields: ["Question", "Answer"],
    priority: "critical",
    intentWeights: {
      task: 1.0,
      training: 0.3,
      glossary: 0.4,
      reports: 0.2,
      general: 0.6,
    },
    toolRelevance: { tableau: 0.7, cognos: 0.7, general: 1.0 },
  },
  {
    name: "Training",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Training",
    urlField: "ClipLink",
    textFields: ["Description", "Topics", "Tool"],
    priority: "critical",
    intentWeights: {
      task: 0.4,
      training: 1.0,
      glossary: 0.2,
      reports: 0.3,
      general: 0.5,
    },
    toolRelevance: { tableau: 0.9, cognos: 0.9, general: 0.8 },
  },
  {
    name: "Glossary Terms",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Glossary%20Terms",
    urlField: "Link",
    textFields: ["Definition"],
    priority: "critical",
    intentWeights: {
      task: 0.2,
      training: 0.1,
      glossary: 1.0,
      reports: 0.3,
      general: 0.4,
    },
    toolRelevance: { tableau: 0.3, cognos: 0.3, general: 0.9 },
  },
  {
    name: "Cognos Training Videos",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Cognos%20Training%20Videos",
    urlField: null,
    textFields: ["Title"],
    priority: "high",
    intentWeights: {
      task: 0.3,
      training: 0.9,
      glossary: 0.1,
      reports: 0.2,
      general: 0.3,
    },
    toolRelevance: { tableau: 0.1, cognos: 1.0, general: 0.2 },
  },
  {
    name: "Tableau Training Videos",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Business%20Intelligence%20Training%20Videos",
    urlField: null,
    textFields: ["Title"],
    priority: "high",
    intentWeights: {
      task: 0.3,
      training: 0.9,
      glossary: 0.1,
      reports: 0.2,
      general: 0.3,
    },
    toolRelevance: { tableau: 1.0, cognos: 0.1, general: 0.2 },
  },
  {
    name: "Featured Resources",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Playlist%20Test",
    urlField: null,
    textFields: ["Title"],
    priority: "medium",
    intentWeights: {
      task: 0.2,
      training: 0.4,
      glossary: 0.1,
      reports: 0.3,
      general: 0.5,
    },
    toolRelevance: { tableau: 0.5, cognos: 0.5, general: 0.7 },
  },
  {
    name: "Reports",
    path: "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/Reports_Power_Automate",
    urlField: null,
    textFields: ["ProjectName", "Name"],
    priority: "high",
    intentWeights: {
      task: 0.3,
      training: 0.2,
      glossary: 0.1,
      reports: 1.0,
      general: 0.4,
    },
    toolRelevance: { tableau: 0.6, cognos: 0.8, general: 0.6 },
  },
];

// ------------------ ADVANCED NLP CONFIGURATION ------------------
const CONFIG = {
  MAX_SUGGESTIONS: 8,
  SEARCH_CANDIDATES: 30,
  MIN_SCORE_THRESHOLD: 25,
  SIMILARITY_WEIGHTS: {
    title: 1.0,
    content: 0.6,
    metadata: 0.4,
  },
};

// ------------------ COMPREHENSIVE STOPWORDS ------------------
const STOPWORDS = new Set([
  "a",
  "an",
  "and",
  "are",
  "as",
  "at",
  "be",
  "by",
  "do",
  "for",
  "from",
  "how",
  "i",
  "in",
  "is",
  "it",
  "my",
  "of",
  "on",
  "or",
  "our",
  "that",
  "the",
  "their",
  "these",
  "this",
  "to",
  "what",
  "where",
  "who",
  "with",
  "you",
  "your",
  "can",
  "will",
  "would",
  "could",
  "should",
  "may",
  "might",
  "must",
  "shall",
]);

// ------------------ ADVANCED SYNONYM EXPANSION ------------------
const SYNONYM_MAP = new Map<string, string[]>([
  // Training & Learning
  [
    "how to",
    ["guide", "steps", "tutorial", "learn", "training", "instruction", "help"],
  ],
  [
    "learn",
    ["training", "tutorial", "guide", "instruction", "education", "study"],
  ],
  [
    "training",
    ["tutorial", "video", "instruction", "learning", "course", "workshop"],
  ],
  ["tutorial", ["guide", "training", "instruction", "lesson", "walkthrough"]],

  // Tools & Platforms
  [
    "tableau",
    ["bi", "analytics", "data visualization", "dashboard", "charts", "reports"],
  ],
  [
    "cognos",
    [
      "ibm cognos",
      "report",
      "reports",
      "analytics",
      "bi",
      "business intelligence",
    ],
  ],
  ["salesforce", ["crm", "customer relationship management", "database"]],

  // USC Advancement Specific
  [
    "advancement",
    ["fundraising", "development", "alumni relations", "donor relations"],
  ],
  ["prospect", ["donor", "constituent", "lead", "potential donor"]],
  [
    "solicitation",
    ["ask", "request", "proposal", "gift request", "fundraising ask"],
  ],
  ["constituent", ["donor", "alumnus", "alumni", "prospect", "supporter"]],

  // Technical Terms
  ["subscription", ["email", "notification", "alert", "update", "digest"]],
  ["collection", ["favorite", "bookmark", "group", "folder", "set"]],
  [
    "workset",
    ["donor list", "constituent list", "target list", "prospect list"],
  ],
  ["dashboard", ["report", "analytics", "visualization", "chart", "graph"]],

  // Common Abbreviations (USC specific)
  [
    "prm",
    ["primary relationship manager", "relationship manager", "fundraiser"],
  ],
  ["srm", ["secondary relationship manager", "assistant fundraiser"]],
  ["mgo", ["major gift officer", "major gifts", "high value fundraising"]],
  ["pgo", ["principal gift officer", "principal gifts", "major fundraising"]],
  [
    "tgo",
    ["transformational gift officer", "transformational gifts", "mega gifts"],
  ],
  ["cfr", ["corporate foundation relations", "corporate fundraising"]],
  ["lagm", ["leadership annual gift manager", "annual giving"]],

  // Query Intent Patterns
  ["create", ["make", "build", "generate", "produce", "develop"]],
  ["find", ["search", "locate", "discover", "identify"]],
  ["access", ["login", "connect", "open", "enter"]],
  ["share", ["send", "distribute", "forward", "collaborate"]],
  ["manage", ["organize", "handle", "control", "administer"]],
  ["schedule", ["plan", "arrange", "book", "set up"]],
  ["download", ["save", "export", "get", "retrieve"]],
  ["filter", ["sort", "organize", "categorize", "narrow down"]],
]);

// ------------------ INTENT RECOGNITION PATTERNS ------------------
interface IntentPattern {
  pattern: RegExp;
  intent: "task" | "training" | "glossary" | "reports" | "general";
  weight: number;
}

const INTENT_PATTERNS: IntentPattern[] = [
  // Task/How-to patterns
  {
    pattern: /^(how\s+(to|do\s+i|can\s+i|should\s+i))/i,
    intent: "task",
    weight: 1.0,
  },
  {
    pattern: /^(where\s+can\s+i|where\s+do\s+i)/i,
    intent: "task",
    weight: 1.0,
  },
  {
    pattern: /^(what\s+should\s+i|what\s+can\s+i)/i,
    intent: "task",
    weight: 1.0,
  },
  { pattern: /^(can\s+i|am\s+i\s+able)/i, intent: "task", weight: 0.9 },
  { pattern: /^(why\s+is|why\s+does|why\s+do)/i, intent: "task", weight: 0.8 },
  {
    pattern: /^(when\s+should|when\s+can|when\s+do)/i,
    intent: "task",
    weight: 0.8,
  },

  // Definition patterns
  { pattern: /^(what\s+is|what\s+are)/i, intent: "glossary", weight: 1.0 },
  { pattern: /^(define|definition\s+of)/i, intent: "glossary", weight: 1.0 },
  { pattern: /^(explain|explanation\s+of)/i, intent: "glossary", weight: 0.9 },
  {
    pattern: /^(meaning\s+of|what\s+does.*mean)/i,
    intent: "glossary",
    weight: 0.9,
  },
  {
    pattern: /^(difference\s+between|compare)/i,
    intent: "glossary",
    weight: 0.8,
  },

  // Training patterns
  { pattern: /(learn|learning|study)/i, intent: "training", weight: 0.9 },
  {
    pattern: /(tutorial|training|video|instruction)/i,
    intent: "training",
    weight: 1.0,
  },
  {
    pattern: /(guide|walkthrough|step\s+by\s+step)/i,
    intent: "training",
    weight: 0.9,
  },
  { pattern: /(teach|show\s+me|help\s+me)/i, intent: "training", weight: 0.8 },

  // Reports/Data patterns
  {
    pattern: /(report|dashboard|analytics|data)/i,
    intent: "reports",
    weight: 0.8,
  },
  {
    pattern: /(generate|create.*report|build.*dashboard)/i,
    intent: "reports",
    weight: 0.9,
  },
  {
    pattern: /(workset|constituent\s+list|donor\s+list)/i,
    intent: "reports",
    weight: 1.0,
  },
  { pattern: /(export|download.*data)/i, intent: "reports", weight: 0.7 },
];

// ------------------ ADVANCED TEXT PROCESSING ------------------
class AdvancedTextProcessor {
  static normalize(text: string): string {
    return text
      .toLowerCase()
      .replace(/[^\w\s"]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  static extractPhrases(text: string): string[] {
    const phrases: string[] = [];
    const quotedMatches = text.match(/"([^"]+)"/g);
    if (quotedMatches) {
      phrases.push(...quotedMatches.map((match) => match.replace(/"/g, "")));
    }
    return phrases;
  }

  static extractTerms(text: string): string[] {
    const normalized = this.normalize(text);
    const words = normalized.split(" ");
    return words
      .filter((word) => word.length > 2 && !STOPWORDS.has(word))
      .filter((word, index, array) => array.indexOf(word) === index); // Remove duplicates
  }

  static expandTerms(terms: string[]): string[] {
    const expanded: string[] = [];

    terms.forEach((term) => {
      if (expanded.indexOf(term) === -1) {
        expanded.push(term);
      }

      // Add synonyms
      const synonyms = SYNONYM_MAP.get(term);
      if (synonyms) {
        synonyms.forEach((synonym) => {
          if (expanded.indexOf(synonym) === -1) {
            expanded.push(synonym);
          }
          // Add words from multi-word synonyms
          synonym.split(" ").forEach((word) => {
            if (word.length > 2 && expanded.indexOf(word) === -1) {
              expanded.push(word);
            }
          });
        });
      }

      // Add related terms for compound words
      if (term.indexOf("_") !== -1 || term.indexOf("-") !== -1) {
        const parts = term.split(/[_-]/);
        parts.forEach((part) => {
          if (part.length > 2 && expanded.indexOf(part) === -1) {
            expanded.push(part);
          }
        });
      }
    });

    return expanded;
  }

  static detectIntent(query: string): {
    intent: "task" | "training" | "glossary" | "reports" | "general";
    confidence: number;
  } {
    const normalizedQuery = this.normalize(query);
    let bestMatch: {
      intent: "task" | "training" | "glossary" | "reports" | "general";
      confidence: number;
    } = { intent: "general", confidence: 0 };

    INTENT_PATTERNS.forEach((pattern) => {
      if (pattern.pattern.test(normalizedQuery)) {
        if (pattern.weight > bestMatch.confidence) {
          bestMatch = { intent: pattern.intent, confidence: pattern.weight };
        }
      }
    });

    return bestMatch;
  }

  static calculateSimilarity(text1: string, text2: string): number {
    const words1 = this.extractTerms(text1);
    const words2 = this.extractTerms(text2);

    if (words1.length === 0 || words2.length === 0) return 0;

    // Exact match
    if (text1.toLowerCase() === text2.toLowerCase()) return 1.0;

    // Prefix match
    if (
      text2.toLowerCase().indexOf(text1.toLowerCase()) === 0 ||
      text1.toLowerCase().indexOf(text2.toLowerCase()) === 0
    ) {
      return 0.9;
    }

    // Word overlap
    const set1: string[] = [];
    const set2: string[] = [];
    words1.forEach((word) => {
      if (set1.indexOf(word) === -1) set1.push(word);
    });
    words2.forEach((word) => {
      if (set2.indexOf(word) === -1) set2.push(word);
    });

    const intersection: string[] = [];
    set1.forEach((word) => {
      if (set2.indexOf(word) !== -1 && intersection.indexOf(word) === -1)
        intersection.push(word);
    });

    const union: string[] = [];
    set1.forEach((word) => {
      if (union.indexOf(word) === -1) union.push(word);
    });
    set2.forEach((word) => {
      if (union.indexOf(word) === -1) union.push(word);
    });

    const jaccardSimilarity = intersection.length / union.length;

    // Boost for word order similarity
    let orderBonus = 0;
    const minLength = Math.min(words1.length, words2.length);
    for (let i = 0; i < minLength; i++) {
      if (words1[i] === words2[i]) orderBonus += 0.1;
    }

    return Math.min(1.0, jaccardSimilarity + orderBonus / minLength);
  }
}

// ------------------ ENHANCED SEARCH STRATEGIES ------------------
class SearchStrategies {
  static async executeSearch(
    spHttpClient: SPHttpClient,
    webUrl: string,
    query: string,
    expandedTerms: string[]
  ): Promise<any[]> {
    const strategies = [
      this.strategy1_EnhancedKQL,
      this.strategy2_SimpleSearch,
      this.strategy3_DirectListAccess,
    ];

    for (const strategy of strategies) {
      try {
        const results = await strategy.call(
          this,
          spHttpClient,
          webUrl,
          query,
          expandedTerms
        );
        if (results.length > 0) {
          return results;
        }
      } catch (error) {
        // Continue to next strategy
        continue;
      }
    }

    return [];
  }

  private static async strategy1_EnhancedKQL(
    spHttpClient: SPHttpClient,
    webUrl: string,
    query: string,
    expandedTerms: string[]
  ): Promise<any[]> {
    // Build sophisticated KQL query
    const siteScope = `Path:"${webUrl}"`;
    const termQueries = expandedTerms.map(
      (term) => `(Title:"${term}"* OR FileName:"${term}"* OR "${term}")`
    );
    const kql = `${siteScope} AND (${termQueries.join(" OR ")})`;

    const url =
      `${webUrl}/_api/search/query?querytext='${encodeURIComponent(kql)}'` +
      `&rowlimit=${CONFIG.SEARCH_CANDIDATES}` +
      `&selectproperties='Title,Path,FileType,ListId,ListItemId,HitHighlightedSummary,LastModifiedTime'` +
      `&trimduplicates=true`;

    const resp = await spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!resp.ok) return [];

    const data = await resp.json();
    return data?.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [];
  }

  private static async strategy2_SimpleSearch(
    spHttpClient: SPHttpClient,
    webUrl: string,
    query: string,
    expandedTerms: string[]
  ): Promise<any[]> {
    const simpleKql = `Path:"${webUrl}" AND "${query}"`;
    const url =
      `${webUrl}/_api/search/query?querytext='${encodeURIComponent(
        simpleKql
      )}'` +
      `&rowlimit=${CONFIG.SEARCH_CANDIDATES}` +
      `&selectproperties='Title,Path,FileType,ListId,ListItemId,HitHighlightedSummary'` +
      `&trimduplicates=true`;

    const resp = await spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!resp.ok) return [];

    const data = await resp.json();
    return data?.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [];
  }

  private static async strategy3_DirectListAccess(
    spHttpClient: SPHttpClient,
    webUrl: string,
    query: string,
    expandedTerms: string[]
  ): Promise<any[]> {
    let results: any[] = [];
    const normalizedQuery = AdvancedTextProcessor.normalize(query);

    // Direct access to specific lists based on query content
    if (normalizedQuery.indexOf("cognos") !== -1) {
      const cognosResults = await this.queryListDirect(
        spHttpClient,
        webUrl,
        "Cognos Training Videos"
      );
      results = results.concat(cognosResults);
    }

    if (normalizedQuery.indexOf("tableau") !== -1) {
      const tableauResults = await this.queryListDirect(
        spHttpClient,
        webUrl,
        "Business Intelligence Training Videos"
      );
      results = results.concat(tableauResults);
    }

    return results;
  }

  private static async queryListDirect(
    spHttpClient: SPHttpClient,
    webUrl: string,
    listTitle: string
  ): Promise<any[]> {
    const listUrl = `${webUrl}/_api/web/lists/GetByTitle('${listTitle}')/items?$top=10&$select=Title,Id`;

    try {
      const resp = await spHttpClient.get(
        listUrl,
        SPHttpClient.configurations.v1
      );
      if (!resp.ok) return [];

      const data = await resp.json();
      const items = data.value || [];

      return items.map((item: any) => ({
        Cells: [
          { Key: "Title", Value: item.Title },
          {
            Key: "Path",
            Value: `${webUrl}/Lists/${encodeURIComponent(
              listTitle
            )}/DispForm.aspx?ID=${item.Id}`,
          },
          { Key: "ListId", Value: "direct-list-id" },
          { Key: "ListItemId", Value: item.Id },
          { Key: "HitHighlightedSummary", Value: "" },
        ],
      }));
    } catch (error) {
      return [];
    }
  }
}

// ------------------ ADVANCED SCORING ENGINE ------------------
class ScoringEngine {
  static calculateScore(
    query: string,
    title: string,
    content: string,
    source: DataSource,
    intent: { intent: string; confidence: number },
    metadata: any = {}
  ): number {
    let score = 0;

    // Base similarity scores
    const titleSimilarity = AdvancedTextProcessor.calculateSimilarity(
      query,
      title
    );
    const contentSimilarity = AdvancedTextProcessor.calculateSimilarity(
      query,
      content
    );

    score += titleSimilarity * CONFIG.SIMILARITY_WEIGHTS.title * 100;
    score += contentSimilarity * CONFIG.SIMILARITY_WEIGHTS.content * 100;

    // Priority-based scoring
    const priorityMultipliers = {
      critical: 1.5,
      high: 1.2,
      medium: 1.0,
      low: 0.8,
    };
    score *= priorityMultipliers[source.priority];

    // Intent-based scoring
    const intentWeight =
      source.intentWeights[
        intent.intent as keyof typeof source.intentWeights
      ] || 0.5;
    score *= 1 + intentWeight * intent.confidence;

    // Tool relevance scoring
    const toolRelevance = this.calculateToolRelevance(query, source);
    score *= 1 + toolRelevance * 0.3;

    // Content quality bonus
    const contentQuality = this.assessContentQuality(title, content);
    score *= 1 + contentQuality * 0.2;

    // Metadata bonuses
    if (metadata.priority) {
      score += metadata.priority * 10;
    }

    return Math.round(score);
  }

  private static calculateToolRelevance(
    query: string,
    source: DataSource
  ): number {
    const normalizedQuery = AdvancedTextProcessor.normalize(query);

    if (normalizedQuery.indexOf("tableau") !== -1) {
      return source.toolRelevance.tableau;
    } else if (normalizedQuery.indexOf("cognos") !== -1) {
      return source.toolRelevance.cognos;
    } else {
      return source.toolRelevance.general;
    }
  }

  private static assessContentQuality(title: string, content: string): number {
    let quality = 0;

    // Title quality
    if (title.length > 10 && title.length < 100) quality += 0.2;

    // Content richness
    if (content.length > 50) quality += 0.3;
    if (content.length > 200) quality += 0.2;

    // Structured content indicators
    if (content.indexOf(":") !== -1 || content.indexOf("-") !== -1)
      quality += 0.1;
    if (content.indexOf(".") !== -1 && content.split(".").length > 2)
      quality += 0.2;

    return Math.min(1.0, quality);
  }
}

// ------------------ MAIN ENHANCED SUGGESTION PROVIDER ------------------
export class EnhancedNlpSuggestionsProvider extends BaseSuggestionProvider<ISiteDocsSuggestionsProviderProperties> {
  public _isZeroTermSuggestionsEnabled: boolean = true;
  private _searchTimeout: number = 5000;

  public async onInit(): Promise<void> {
    // Initialize provider properties with defaults
    this.properties = this.properties || {
      maxSuggestions: 8,
      enableZeroTerm: true,
      searchTimeout: 5000,
      enableDebugLogging: true, // Enable by default for testing
    };

    // Update configuration based on properties
    CONFIG.MAX_SUGGESTIONS = this.properties.maxSuggestions;
    this._searchTimeout = this.properties.searchTimeout;
    this._isZeroTermSuggestionsEnabled = this.properties.enableZeroTerm;

    // Always log initialization for testing
    console.log(
      "🔧 EnhancedNlpSuggestionsProvider initialized with properties:",
      this.properties
    );
    console.log("🌐 Web URL:", this.context.pageContext.web.absoluteUrl);
    console.log("📊 Configuration:", CONFIG);
  }
  public async getSuggestions(term: string): Promise<ISuggestion[]> {
    try {
      if (!term?.trim()) return [];

      if (this.properties.enableDebugLogging) {
        console.log("🔍 getSuggestions called with term:", term);
      }

      const webUrl = this.context.pageContext.web.absoluteUrl;
      const rawQuery = term.trim();

      // Advanced NLP processing
      const terms = AdvancedTextProcessor.extractTerms(rawQuery);
      const expandedTerms = AdvancedTextProcessor.expandTerms(terms);
      const intent = AdvancedTextProcessor.detectIntent(rawQuery);

      if (this.properties.enableDebugLogging) {
        console.log("🧠 NLP Processing:", { terms, expandedTerms, intent });
      }

      // Execute search strategies with timeout
      const searchPromise = SearchStrategies.executeSearch(
        this.context.spHttpClient,
        webUrl,
        rawQuery,
        expandedTerms
      );

      const timeoutPromise = new Promise<any[]>((_, reject) => {
        setTimeout(
          () => reject(new Error("Search timeout")),
          this._searchTimeout
        );
      });

      const searchResults = await Promise.race([searchPromise, timeoutPromise]);

      if (searchResults.length === 0) {
        if (this.properties.enableDebugLogging) {
          console.log("❌ No search results found");
        }
        return [];
      }

      if (this.properties.enableDebugLogging) {
        console.log("✅ Found search results:", searchResults.length);
      }

      // Process and score results
      const scoredResults: Array<{ score: number; suggestion: ISuggestion }> =
        [];

      for (const row of searchResults) {
        const result = await this.processSearchResult(row, webUrl);
        if (!result) continue;

        const { title, content, source, finalUrl } = result;

        // Calculate advanced score
        const score = ScoringEngine.calculateScore(
          rawQuery,
          title,
          content,
          source,
          intent,
          { priority: this.extractPriority(row) }
        );

        if (score >= CONFIG.MIN_SCORE_THRESHOLD) {
          scoredResults.push({
            score,
            suggestion: {
              displayText: `[${source.name}] ${title}`,
              payload: { url: finalUrl, source: source.name, score },
            } as ISuggestion,
          });
        }
      }

      // Sort by score and return top results
      scoredResults.sort((a, b) => b.score - a.score);

      const finalSuggestions = scoredResults
        .slice(0, CONFIG.MAX_SUGGESTIONS)
        .map((result) => result.suggestion);

      if (this.properties.enableDebugLogging) {
        console.log("🎯 Final suggestions:", finalSuggestions.length);
      }

      return finalSuggestions;
    } catch (error) {
      if (this.properties.enableDebugLogging) {
        console.error("❌ Error in getSuggestions:", error);
      }
      return [];
    }
  }

  public async getZeroTermSuggestions(): Promise<ISuggestion[]> {
    if (!this._isZeroTermSuggestionsEnabled) {
      return [];
    }

    try {
      if (this.properties.enableDebugLogging) {
        console.log("🌟 getZeroTermSuggestions called");
      }

      // Return popular/featured content when search box gets focus
      const zeroTermSuggestions: ISuggestion[] = [
        {
          displayText: "Popular FAQs",
        },
        {
          displayText: "Training Videos",
        },
        {
          displayText: "Recent Reports",
        },
        {
          displayText: "Glossary Terms",
        },
      ];

      if (this.properties.enableDebugLogging) {
        console.log("🌟 Zero term suggestions:", zeroTermSuggestions.length);
      }

      return zeroTermSuggestions;
    } catch (error) {
      if (this.properties.enableDebugLogging) {
        console.error("❌ Error in getZeroTermSuggestions:", error);
      }
      return [];
    }
  }

  public getPropertyPaneGroupsConfiguration(): IPropertyPaneGroup[] {
    return [
      {
        groupName: "Configuration",
        groupFields: [
          PropertyPaneTextField("providerProperties.maxSuggestions", {
            label: "Maximum Suggestions",
            value: this.properties?.maxSuggestions?.toString() || "8",
            description: "Maximum number of suggestions to display (1-20)",
          }),
          PropertyPaneToggle("providerProperties.enableZeroTerm", {
            label: "Enable Zero Term Suggestions",
            checked: this.properties?.enableZeroTerm ?? true,
          }),
          PropertyPaneTextField("providerProperties.searchTimeout", {
            label: "Search Timeout (ms)",
            value: this.properties?.searchTimeout?.toString() || "5000",
            description: "Maximum time to wait for search results (1000-10000)",
          }),
          PropertyPaneToggle("providerProperties.enableDebugLogging", {
            label: "Enable Debug Logging",
            checked: this.properties?.enableDebugLogging ?? false,
          }),
        ],
      },
    ];
  }

  public onPropertyUpdate(propertyPath: string, newValue: any): void {
    if (this.properties.enableDebugLogging) {
      console.log("🔧 Property updated:", propertyPath, newValue);
    }

    // Handle property updates
    if (propertyPath === "providerProperties.maxSuggestions") {
      const maxSuggestions = parseInt(newValue);
      if (maxSuggestions >= 1 && maxSuggestions <= 20) {
        CONFIG.MAX_SUGGESTIONS = maxSuggestions;
      }
    } else if (propertyPath === "providerProperties.enableZeroTerm") {
      this._isZeroTermSuggestionsEnabled = newValue;
    } else if (propertyPath === "providerProperties.searchTimeout") {
      const timeout = parseInt(newValue);
      if (timeout >= 1000 && timeout <= 10000) {
        this._searchTimeout = timeout;
      }
    }
  }

  public get isZeroTermSuggestionsEnabled(): boolean {
    return this._isZeroTermSuggestionsEnabled;
  }

  private async processSearchResult(
    row: any,
    webUrl: string
  ): Promise<{
    title: string;
    content: string;
    source: DataSource;
    finalUrl: string;
  } | null> {
    const cells = this.extractCells(row);
    if (!cells) return null;

    const title = cells.Title || cells.Path || "";
    const path = String(cells.Path || "");
    const listId = String(cells.ListId || "");
    const itemId = Number(cells.ListItemId || 0);
    const summary = String(cells.HitHighlightedSummary || "");

    // Find matching source
    let source: DataSource | undefined;
    for (let i = 0; i < ENHANCED_SOURCES.length; i++) {
      const s = ENHANCED_SOURCES[i];
      if (path.indexOf(s.path) !== -1) {
        source = s;
        break;
      }
    }
    if (!source) return null;

    // Build content and URL
    let content = `${title} ${summary}`;
    let finalUrl = path;

    // Enrich with additional fields
    if (source.textFields.length > 0) {
      try {
        const additionalFields = await this.readItemFields(
          webUrl,
          listId,
          itemId,
          source.textFields
        );

        source.textFields.forEach((field: string) => {
          if (additionalFields[field]) {
            content += ` ${additionalFields[field]}`;
          }
        });
      } catch (error) {
        // Continue without additional fields
      }
    }

    // Get final URL
    if (source.urlField) {
      try {
        const urlFields = await this.readItemFields(webUrl, listId, itemId, [
          source.urlField,
        ]);
        if (urlFields[source.urlField]) {
          finalUrl = String(urlFields[source.urlField]);
        }
      } catch (error) {
        // Use default path
      }
    }

    return { title, content, source, finalUrl };
  }

  private extractCells(row: any): { [key: string]: any } | null {
    if (!row.Cells || !Array.isArray(row.Cells)) return null;

    const cells: { [key: string]: any } = {};
    row.Cells.forEach((cell: any) => {
      if (cell.Key && cell.Value !== undefined) {
        cells[cell.Key] = cell.Value;
      }
    });

    return cells;
  }

  private async readItemFields(
    webUrl: string,
    listId: string,
    itemId: number,
    fields: string[]
  ): Promise<{ [key: string]: any }> {
    if (!fields.length) return {};

    const selectFields = ["Id", "Title", ...fields].join(",");
    const url = `${webUrl}/_api/web/lists(guid'${listId}')/items(${itemId})?$select=${selectFields}`;

    try {
      const resp = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1
      );
      if (!resp.ok) return {};

      const data = await resp.json();
      const result: { [key: string]: any } = {};

      fields.forEach((field) => {
        const value = data[field];
        result[field] = value?.Url || value || "";
      });

      return result;
    } catch (error) {
      return {};
    }
  }

  private extractPriority(row: any): number {
    // Extract priority from search result metadata if available
    const cells = this.extractCells(row);
    if (!cells) return 0;

    // Check for priority fields
    if (cells.Priority) return Number(cells.Priority) || 0;
    if (cells.TrainPriority) return Number(cells.TrainPriority) || 0;

    return 0;
  }
}

export { EnhancedNlpSuggestionsProvider as SiteDocsSuggestionsProvider };
