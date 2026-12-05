
const RSS_FEEDS = [
  { name: "TechCrunch", url: "https://techcrunch.com/feed/" },
  { name: "The Verge", url: "https://www.theverge.com/rss/index.xml" },
  { name: "Ars Technica", url: "https://feeds.arstechnica.com/arstechnica/index" },
  { name: "WIRED", url: "https://www.wired.com/feed/rss" },
  { name: "Engadget", url: "https://www.engadget.com/rss.xml" }
];

function collectTechnologyNews() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("News_Articles");

  if (!sheet) {
    throw new Error("News_Articles sheet not found!");
  }

  const articles = [];

  RSS_FEEDS.forEach(feed => {
    try {
      const response = UrlFetchApp.fetch(feed.url, {
        muteHttpExceptions: true,
        followRedirects: true
      });

      if (response.getResponseCode() !== 200) {
        throw new Error("HTTP " + response.getResponseCode());
      }

      const xml = XmlService.parse(response.getContentText());
      const root = xml.getRootElement();
      let entries = [];

      if (root.getName().toLowerCase() === "feed") {
        entries = root.getChildren("entry", root.getNamespace());
      } else {
        const channel = root.getChild("channel") || root;
        entries = channel.getChildren("item");
      }

      entries.slice(0, 10).forEach(entry => {
        const ns = entry.getNamespace();

        const getText = name => {
          const child = entry.getChild(name) ||
            (ns ? entry.getChild(name, ns) : null);
          return child ? child.getText() : "";
        };

        let link = getText("link");

        if (!link) {
          const linkNode = entry.getChild("link", ns);
          if (linkNode && linkNode.getAttribute("href")) {
            link = linkNode.getAttribute("href").getValue();
          }
        }

        const title = getText("title");
        const published = getText("pubDate") ||
          getText("published") || getText("updated");

        const summary = getText("description") ||
          getText("summary") || getText("content");

        if (title && link) {
          articles.push([
            new Date(),
            feed.name,
            title,
            link,
            published,
            "",
            summary.replace(/<[^>]*>/g, " ").slice(0, 500),
            "",
            ""
          ]);
        }
      });

      Logger.log(feed.name + ": RSS fetched successfully");

    } catch (error) {
      Logger.log(feed.name + ": " + error.message);
    }
  });

  const unique = [...new Map(
    articles.map(article => [article[3], article])
  ).values()];

  if (unique.length === 0) {
    throw new Error("No articles collected. Check the RSS feeds.");
  }

  const lastRow = sheet.getLastRow();

  sheet.getRange(lastRow + 1, 1, unique.length, 9)
    .setValues(unique);

  Logger.log("Total unique articles collected: " + unique.length);
}

function generateDailyDigest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const newsSheet = ss.getSheetByName("News_Articles");
  const digestSheet = ss.getSheetByName("Daily_Digest");

  if (!newsSheet || !digestSheet) {
    throw new Error("Required sheet tabs are missing.");
  }

  const apiKey = PropertiesService
    .getScriptProperties()
    .getProperty("GEMINI_API_KEY");

  if (!apiKey) {
    throw new Error("Gemini API key not found in Script Properties.");
  }

  const lastRow = newsSheet.getLastRow();

  if (lastRow < 2) {
    throw new Error("No news articles found.");
  }

  const rows = newsSheet.getRange(2, 1, lastRow - 1, 9)
    .getValues()
    .filter(row => row[1] && row[2] && row[3]);

  const articles = rows.map((row, index) => ({
    id: index + 1,
    source: row[1],
    title: row[2],
    link: row[3],
    published: String(row[4]),
    summary: String(row[6]).slice(0, 350)
  }));

  const prompt = `
You are TrendPulse AI, a professional technology news analyst
and social media strategist.

Analyse the following technology news articles.

Select exactly 5 important, interesting and useful stories.
Prefer significant developments in AI, startups, software,
gadgets, cybersecurity, business and emerging technology.

Return ONLY valid JSON in this exact format:

{
  "digest": [
    {
      "article_id": 1,
      "headline": "Short engaging headline",
      "summary": "Clear summary in 2 sentences",
      "category": "AI",
      "trend_score": 9,
      "brand_post_idea": "A creative social media post idea for a technology brand"
    }
  ]
}

Rules:
- Return exactly 5 stories.
- article_id must match an ID in the supplied articles.
- Do not invent news or facts.
- Do not invent source links.
- Give each story a score from 1 to 10.
- Make post ideas creative and practical.
- Use simple professional English.

ARTICLES:
${JSON.stringify(articles)}
`;

  const url =
    "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=" +
    encodeURIComponent(apiKey);

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        responseMimeType: "application/json",
        temperature: 0.4
      }
    }),
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();
  const responseText = response.getContentText();

  if (status !== 200) {
    throw new Error("Gemini API error " + status + ": " +
      responseText.slice(0, 1000));
  }

  const result = JSON.parse(responseText);
  const aiText = result.candidates[0].content.parts
    .map(part => part.text || "")
    .join("");

  const parsed = JSON.parse(aiText);

  if (!parsed.digest || parsed.digest.length !== 5) {
    throw new Error("Gemini did not return exactly 5 stories.");
  }

  const articleMap = new Map(
    articles.map(article => [article.id, article])
  );

  const output = parsed.digest.map((item, index) => {
    const original = articleMap.get(Number(item.article_id));

    if (!original) {
      throw new Error("Invalid article ID returned by Gemini.");
    }

    return [
      new Date(),
      index + 1,
      item.headline,
      item.summary,
      original.source,
      original.link,
      item.category,
      item.brand_post_idea
    ];
  });

  if (digestSheet.getLastRow() > 1) {
    digestSheet.getRange(
      2, 1, digestSheet.getLastRow() - 1, 8
    ).clearContent();
  }

  digestSheet.getRange(2, 1, 5, 8).setValues(output);

  Logger.log("TrendPulse AI generated 5 digest stories successfully!");
}

function createTrendPulseDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dashboard = ss.getSheetByName("Dashboard");
  const digest = ss.getSheetByName("Daily_Digest");

  dashboard.getCharts().forEach(c => dashboard.removeChart(c));

  const rows = digest.getRange(2, 1, 5, 8).getValues();

  const categories = {};
  const sources = {};

  rows.forEach(r => {
    if (r[6]) categories[r[6]] = (categories[r[6]] || 0) + 1;
    if (r[4]) sources[r[4]] = (sources[r[4]] || 0) + 1;
  });

  const categoryData = [["Category", "Stories"],
    ...Object.entries(categories)];
  const sourceData = [["News Source", "Stories"],
    ...Object.entries(sources)];

  dashboard.getRange("J1:K20").clearContent();
  dashboard.getRange("M1:N20").clearContent();

  dashboard.getRange(1, 10, categoryData.length, 2)
    .setValues(categoryData);
  dashboard.getRange(1, 13, sourceData.length, 2)
    .setValues(sourceData);

  const chart1 = dashboard.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dashboard.getRange(1, 10, categoryData.length, 2))
    .setPosition(7, 1, 0, 0)
    .setOption("title", "Technology News Categories")
    .setOption("pieHole", 0.4)
    .build();

  dashboard.insertChart(chart1);

  const chart2 = dashboard.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dashboard.getRange(1, 13, sourceData.length, 2))
    .setPosition(7, 6, 0, 0)
    .setOption("title", "News Source Distribution")
    .build();

  dashboard.insertChart(chart2);

  Logger.log("Both dashboard charts created successfully!");
}
function runDailyTrendPulse() {
  collectTechnologyNews();
  generateDailyDigest();
  createTrendPulseDashboard();
}

