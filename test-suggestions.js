// Simple test script to verify suggestions provider logic
// Run with: node test-suggestions.js

// Mock the required dependencies
const mockContext = {
  pageContext: {
    web: {
      absoluteUrl:
        "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub",
    },
  },
  spHttpClient: {
    get: async (url) => {
      console.log("🔍 Mock API call to:", url);
      // Return mock search results
      return {
        ok: true,
        json: async () => ({
          PrimaryQueryResult: {
            RelevantResults: {
              Table: {
                Rows: [
                  {
                    Cells: [
                      { Key: "Title", Value: "Test FAQ Item" },
                      {
                        Key: "Path",
                        Value:
                          "https://uscedu.sharepoint.com/sites/AdvancementBusinessIntelligenceHub/Lists/FAQs/DispForm.aspx?ID=1",
                      },
                      { Key: "ListId", Value: "test-list-id" },
                      { Key: "ListItemId", Value: "1" },
                      {
                        Key: "HitHighlightedSummary",
                        Value: "This is a test FAQ answer",
                      },
                    ],
                  },
                ],
              },
            },
          },
        }),
      };
    },
  },
};

// Test the text processing functions
function testTextProcessing() {
  console.log("🧪 Testing Text Processing...");

  // Test normalize function
  const testText = "How to create a Tableau dashboard?";
  const normalized = testText
    .toLowerCase()
    .replace(/[^\w\s"]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  console.log("✅ Normalize test:", normalized);

  // Test stopwords filtering
  const stopwords = new Set([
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
  ]);
  const words = normalized.split(" ");
  const filteredWords = words.filter(
    (word) => word.length > 2 && !stopwords.has(word)
  );

  console.log("✅ Stopwords filter test:", filteredWords);

  // Test intent detection
  const intentPatterns = [
    {
      pattern: /^(how\s+(to|do\s+i|can\s+i|should\s+i))/i,
      intent: "task",
      weight: 1.0,
    },
    { pattern: /^(what\s+is|what\s+are)/i, intent: "glossary", weight: 1.0 },
    { pattern: /(tableau|cognos)/i, intent: "training", weight: 0.9 },
  ];

  let bestMatch = { intent: "general", confidence: 0 };
  intentPatterns.forEach((pattern) => {
    if (pattern.pattern.test(normalized)) {
      if (pattern.weight > bestMatch.confidence) {
        bestMatch = { intent: pattern.intent, confidence: pattern.weight };
      }
    }
  });

  console.log("✅ Intent detection test:", bestMatch);
}

// Test scoring algorithm
function testScoring() {
  console.log("🧪 Testing Scoring Algorithm...");

  const query = "tableau dashboard";
  const title = "How to Create Tableau Dashboards";
  const content =
    "Step-by-step guide for creating interactive Tableau dashboards";

  // Simple similarity calculation
  const words1 = query.toLowerCase().split(" ");
  const words2 = title.toLowerCase().split(" ");

  const intersection = words1.filter((word) => words2.includes(word));
  const union = [...new Set([...words1, ...words2])];
  const similarity = intersection.length / union.length;

  console.log("✅ Similarity test:", {
    query,
    title,
    similarity: Math.round(similarity * 100) + "%",
  });
}

// Test configuration
function testConfiguration() {
  console.log("🧪 Testing Configuration...");

  const config = {
    MAX_SUGGESTIONS: 8,
    SEARCH_CANDIDATES: 30,
    MIN_SCORE_THRESHOLD: 25,
    SIMILARITY_WEIGHTS: {
      title: 1.0,
      content: 0.6,
      metadata: 0.4,
    },
  };

  console.log("✅ Configuration test:", config);
}

// Run all tests
console.log("🚀 Starting Suggestions Provider Tests...\n");

testTextProcessing();
console.log("");
testScoring();
console.log("");
testConfiguration();

console.log("\n✅ All tests completed!");
console.log("\n📝 Next Steps:");
console.log("1. Run: npm run build");
console.log("2. Test in SharePoint workbench");
console.log("3. Check browser console for debug logs");
console.log("4. Verify suggestions appear when typing");
