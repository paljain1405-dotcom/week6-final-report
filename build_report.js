const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun, Table, TableRow,
  TableCell, WidthType, ShadingType, AlignmentType, BorderStyle, Header, Footer,
  PageNumber, LevelFormat, VerticalAlign
} = require("docx");
const fs = require("fs");

const CODE_FONT = "Consolas";
const BODY_FONT = "Calibri";
const ACCENT = "1F4E79";

function heading1(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_1, spacing: { before: 320, after: 150 } });
}
function heading2(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 } });
}
function body(text) {
  return new Paragraph({
    children: [new TextRun({ text, font: BODY_FONT, size: 22 })],
    spacing: { after: 160 },
    alignment: AlignmentType.JUSTIFIED,
  });
}
function bullet(text) {
  return new Paragraph({
    children: [new TextRun({ text, font: BODY_FONT, size: 22 })],
    bullet: { level: 0 },
    spacing: { after: 80 },
  });
}
function codeBlock(lines) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
      left: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
      right: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
    },
    rows: [new TableRow({ children: [new TableCell({
      width: { size: 100, type: WidthType.PERCENTAGE },
      shading: { type: ShadingType.CLEAR, fill: "F5F5F5" },
      margins: { top: 120, bottom: 120, left: 150, right: 150 },
      children: lines.map((l) => new Paragraph({
        children: [new TextRun({ text: l || " ", font: CODE_FONT, size: 18, color: "1B1B1B" })],
        spacing: { after: 0 },
      })),
    })]})],
  });
}
function caption(text) {
  return new Paragraph({
    children: [new TextRun({ text, italics: true, size: 18, font: BODY_FONT, color: "555555" })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 240, before: 60 },
  });
}
function image(path, width, height) {
  return new Paragraph({
    children: [new ImageRun({ type: "png", data: fs.readFileSync(path), transformation: { width, height } })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 60 },
  });
}
function cellText(text, opts = {}) {
  return new TableCell({
    children: [new Paragraph({ children: [new TextRun({ text, font: BODY_FONT, size: 20, ...opts })] })],
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    shading: opts.header ? { type: ShadingType.CLEAR, fill: ACCENT } : undefined,
    width: { size: opts.width || 20, type: WidthType.PERCENTAGE },
  });
}
function dataTable(headers, rowsData, colWidths) {
  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => cellText(h, { bold: true, color: "FFFFFF", header: true, width: colWidths[i] })),
  });
  const bodyRows = rowsData.map((r) => new TableRow({
    children: r.map((c, i) => cellText(String(c), { width: colWidths[i] })),
  }));
  return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [headerRow, ...bodyRows] });
}

const doc = new Document({
  numbering: { config: [{ reference: "bullet-list", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT }] }] },
  sections: [{
    properties: {
      page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, bottom: 1080, left: 1080, right: 1080 } },
    },
    headers: {
      default: new Header({ children: [new Paragraph({
        alignment: AlignmentType.RIGHT,
        children: [new TextRun({ text: "Yuva Intern – Data Science Internship – Week 6 (Final Report)", size: 16, color: "888888", font: BODY_FONT })],
      })]}),
    },
    footers: {
      default: new Footer({ children: [new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({ text: "Page ", size: 16, font: BODY_FONT, color: "888888" }),
          new TextRun({ children: [PageNumber.CURRENT], size: 16, font: BODY_FONT, color: "888888" }),
        ],
      })]}),
    },
    children: [
      // Title block
      new Paragraph({
        children: [new TextRun({ text: "Comprehensive Reporting and Performance Evaluation", bold: true, size: 40, font: BODY_FONT, color: ACCENT })],
        alignment: AlignmentType.CENTER, spacing: { after: 100 },
      }),
      new Paragraph({
        children: [new TextRun({ text: "Final Internship Report — Applying Python for Data Science in the Beauty & Wellness Industry", size: 24, font: BODY_FONT, color: "444444" })],
        alignment: AlignmentType.CENTER, spacing: { after: 300 },
      }),
      new Paragraph({ children: [new TextRun({ text: "Week 6 Final Task Report — Data Science Internship, Yuva Intern", size: 22, font: BODY_FONT, italics: true })], alignment: AlignmentType.CENTER, spacing: { after: 60 } }),
      new Paragraph({ children: [new TextRun({ text: "Prepared by: Palak Jain", size: 22, font: BODY_FONT })], alignment: AlignmentType.CENTER, spacing: { after: 40 } }),
      new Paragraph({ children: [new TextRun({ text: "Program: B.Tech Computer Science, JECRC, Jaipur", size: 22, font: BODY_FONT })], alignment: AlignmentType.CENTER, spacing: { after: 40 } }),
      new Paragraph({ children: [new TextRun({ text: "Date: August 2026", size: 22, font: BODY_FONT })], alignment: AlignmentType.CENTER, spacing: { after: 400 } }),

      // 1. Introduction and Background
      heading1("1. Introduction and Background"),
      body("This report marks the conclusion of a six-week Data Science internship completed with Yuva Intern, focused on applying Python-based data analysis techniques to the beauty and wellness industry. Across the six weeks, the internship progressed deliberately from foundational data exploration through to natural language processing and, finally, to business strategy — mirroring the real-world lifecycle of a data science project inside a company: understand the data, extract insight, listen to the customer, and turn all of it into a decision."),
      body("This final report does not simply restate each week's deliverable. Its purpose is to step back and evaluate the internship as a single connected body of work: what methods were used and why, what was actually learned from the data at each stage, how effective each analytical approach was, what went wrong along the way, and what a next iteration of this work would look like in a real company setting."),
      heading2("1.1 Internship Timeline"),
      dataTable(
        ["Week", "Task Focus", "Core Deliverable"],
        [
          ["Week 1", "Exploratory Data Analysis", "Data cleaning, univariate/bivariate analysis, and visualization of a beauty & wellness product dataset"],
          ["Week 2–3", "Applied data science tasks", "Continued hands-on practice with Python-based data workflows"],
          ["Week 4", "Text Analytics & Sentiment Analysis", "NLP pipeline classifying 300 customer reviews as positive/negative/neutral"],
          ["Week 5", "Strategic Analysis & Data-Driven Proposal", "Business strategy synthesizing sales, marketing, segment, and sentiment data"],
          ["Week 6", "Comprehensive Reporting (this report)", "Final synthesis, performance evaluation, and forward-looking recommendations"],
        ],
        [14, 40, 46]
      ),
      caption("Table 1 — Six-week internship timeline and task progression"),

      // 2. Methodologies
      heading1("2. Methodologies Used Across Tasks"),
      body("Although each week had a different analytical focus, a consistent methodology was applied throughout: build or source a clean dataset, apply the appropriate Python toolset for the task at hand, validate results against a reasonable ground truth wherever possible, visualize findings for a non-technical audience, and document the full pipeline for reproducibility."),
      heading2("2.1 Exploratory Data Analysis (Week 1)"),
      body("The internship began with foundational EDA on a synthetic beauty and wellness dataset: handling missing values, checking data types and distributions, and using univariate and bivariate visualizations (histograms, box plots, correlation heatmaps) to understand the shape of the data before any modeling or inference was attempted. This week established the habit — carried through the rest of the internship — of never analyzing a dataset without first understanding its structure, quality, and quirks."),
      heading2("2.2 Text Analytics and Sentiment Analysis (Week 4)"),
      body("Week 4 introduced natural language processing. Raw customer review text was cleaned (lowercasing, punctuation/URL removal), tokenized and lemmatized using NLTK, and scored for sentiment using TextBlob's lexicon-based polarity model. A key methodological decision was to score sentiment on the original review text rather than the aggressively cleaned version, since punctuation and negation words carry real sentiment signal that cleaning would otherwise destroy — this was a genuine emerging insight rather than something copied from a template."),
      codeBlock([
        "def get_sentiment(text: str):",
        "    polarity = TextBlob(text).sentiment.polarity",
        "    if polarity > 0.1:  label = \"positive\"",
        "    elif polarity < -0.1:  label = \"negative\"",
        "    else:  label = \"neutral\"",
        "    return polarity, label",
      ]),
      caption("Code Snippet 1 — Core sentiment classification logic used in Week 4"),
      heading2("2.3 Strategic Analysis (Week 5)"),
      body("Week 5 shifted from pure analysis to business strategy. Three new datasets — monthly category sales, marketing channel performance, and customer segment value — were built and analyzed using pandas group-by aggregations, growth-rate calculations, and ROAS/CAC efficiency metrics. Crucially, the Week 4 sentiment output was reused as an input here rather than treated as a standalone artifact, allowing customer-review evidence to be cross-checked against sales and marketing data."),
      codeBlock([
        "growth_pct = (late_3mo_avg - early_3mo_avg) / early_3mo_avg * 100",
        "channel_summary[\"cac_inr\"] = spend * 1000 / new_customers",
        "segments[\"ltv_index\"] = aov * repeat_rate * purchase_frequency",
      ]),
      caption("Code Snippet 2 — Core business metrics computed in Week 5"),
      heading2("2.4 Tools and Libraries Used Across the Internship"),
      bullet("pandas, numpy — data loading, cleaning, aggregation, and metric computation (all six weeks)"),
      bullet("matplotlib, seaborn — all charting and visual reporting"),
      bullet("NLTK, TextBlob, wordcloud — text preprocessing and sentiment analysis (Week 4)"),
      bullet("docx (Word report generation) — professional report deliverables for every task"),

      // 3. Key Findings
      heading1("3. Summary of Key Findings by Task"),
      heading2("3.1 Week 1 — Exploratory Data Analysis"),
      body("The EDA task built the analytical foundation for the rest of the internship: it confirmed that a synthetic-but-realistic dataset approach was workable for beauty and wellness analysis, established a repeatable data-cleaning process, and produced the first set of visual summaries (distribution plots, category breakdowns) that later tasks would build on conceptually."),
      heading2("3.2 Week 4 — Sentiment Analysis"),
      body("Of 300 customer reviews analyzed, 54% were classified positive, 23.3% negative, and 22.7% neutral, with the sentiment model achieving 76% accuracy against ground-truth labels. Star ratings and predicted sentiment aligned closely, giving confidence that the model captured genuine signal. Word-cloud analysis showed clearly distinct vocabularies between positive reviews (\"love\", \"great\", \"recommend\") and negative reviews (\"disappointed\", \"waste\", \"irritation\")."),
      image("w4_sentiment_distribution.png", 340, 255),
      caption("Figure 1 — Week 4: Sentiment distribution across 300 customer reviews"),
      image("w4_rating_vs_sentiment.png", 340, 219),
      caption("Figure 2 — Week 4: Star rating vs. predicted sentiment, validating the model against an independent signal"),
      heading2("3.3 Week 5 — Strategic Analysis"),
      body("Building directly on the Week 4 sentiment findings, the Week 5 strategic analysis found that Aromatherapy (+30.1%) and Wellness Supplements (+27.2%) were the fastest-growing product categories, while Face Masks was declining (-16.3%) with the highest return rate of any category (5.7%). This decline was traced directly to negative sentiment concentrated in the Green Tea Face Pack — the single clearest example in the internship of two independent datasets (reviews and sales) confirming the same root cause. Marketing analysis further showed Email/CRM (6.6x ROAS) and Organic Search (5.1x ROAS) meaningfully outperforming Offline Retail (1.8x ROAS), and Gen X customers (35-50) delivering the highest lifetime value despite being a smaller share of the customer base."),
      image("w5_revenue_trend.png", 460, 280),
      caption("Figure 3 — Week 5: 12-month revenue trend by product category"),
      image("w5_channel_roas.png", 400, 256),
      caption("Figure 4 — Week 5: Marketing channel ROAS comparison"),
      image("w5_segment_ltv.png", 400, 271),
      caption("Figure 5 — Week 5: Estimated customer lifetime value by segment"),

      // 4. Performance Evaluation
      heading1("4. Performance Evaluation"),
      body("This section evaluates the effectiveness of the approach taken in each task, judged against what a professional data science deliverable should achieve: correctness, reproducibility, clarity of communication, and actionable value."),
      dataTable(
        ["Task", "What Worked Well", "What Could Be Stronger"],
        [
          ["Week 1 (EDA)", "Established a clean, repeatable data-cleaning and visualization workflow", "Could have gone further into outlier handling and feature-relationship analysis"],
          ["Week 4 (Sentiment)", "76% validated accuracy; clear alignment between star ratings and predicted sentiment", "Lexicon-based scoring misses sarcasm and mixed sentiment within a single review"],
          ["Week 5 (Strategy)", "Successfully connected three independent datasets into one coherent, evidence-backed narrative", "Recommendations rely on a single snapshot of data; would benefit from a live, updating dashboard"],
        ],
        [20, 42, 38]
      ),
      caption("Table 2 — Self-assessment of strengths and improvement areas by task"),
      body("Overall, the strongest result of the internship was the Week 4–Week 5 connection: identifying that a specific product's negative reviews and a specific category's declining sales were the same underlying business problem seen from two different data sources. This is exactly the kind of cross-functional thinking that separates a data analysis exercise from a data-driven business decision, and it is the single most valuable skill demonstrated across the six weeks."),

      // 5. Challenges
      heading1("5. Challenges Encountered"),
      bullet("Working with synthetic data: since real, licensed review and sales data was not available, datasets had to be generated carefully to be internally consistent and realistic enough to yield meaningful (not trivially obvious) patterns — this took deliberate design rather than pure randomness."),
      bullet("Sentiment threshold tuning: getting the neutral-sentiment band right in Week 4 required iteration; too narrow a band misclassified mild reviews, too wide a band swallowed genuine sentiment."),
      bullet("Balancing depth with clarity: strategic recommendations in Week 5 needed to be specific enough to be actionable but simple enough for a non-technical stakeholder to act on without a data science background."),
      bullet("Tooling and environment setup: earlier in the internship, time was spent resolving local development environment issues (Node.js/package conflicts) while exploring parallel freelancing tools — a reminder that environment setup is a real and recurring cost in any data science workflow, not just a one-time hurdle."),

      // 6. Lessons Learned
      heading1("6. Lessons Learned"),
      bullet("Data preprocessing decisions are not neutral — the choice to score sentiment on raw vs. cleaned text materially changed accuracy, reinforcing that every preprocessing step should be justified, not applied by default."),
      bullet("The most valuable insights come from connecting datasets, not analyzing them in isolation. The Face Masks/Green Tea Face Pack finding only emerged because sentiment data and sales data were examined together."),
      bullet("A synthetic dataset, if built thoughtfully, is a legitimate and useful tool for practicing and demonstrating a full analytical pipeline — but it also means findings should be framed as illustrative of a method, not as claims about a real market, when presented outside this internship context."),
      bullet("Validating a model against any available ground truth (as done in Week 4) is essential — without the 76% accuracy check, there would have been no way to know whether the sentiment classifications were trustworthy enough to base a business recommendation on."),

      // 7. Future Scope
      heading1("7. Future Scope for Improvement"),
      body("If this internship's work were extended into a real production setting, several improvements would materially increase its value:"),
      bullet("Replace lexicon-based sentiment scoring (TextBlob) with a fine-tuned transformer-based model to better handle sarcasm, mixed sentiment, and domain-specific language."),
      bullet("Move from static monthly analysis to a live dashboard (e.g., built with Plotly Dash or Power BI) so category, channel, and sentiment metrics can be monitored continuously rather than recomputed manually each cycle."),
      bullet("Incorporate real customer data (with appropriate privacy and consent handling) to validate whether the patterns found in synthetic data — such as the Gen X segment's high lifetime value — hold in an actual market."),
      bullet("Extend the sentiment-monitoring proposal from Week 5 into an automated alerting system, so that a product-level sentiment spike triggers a review before it shows up in a quarterly revenue decline."),
      bullet("Add basic predictive modeling (e.g., forecasting next-quarter category revenue) to shift the work from descriptive/diagnostic analytics toward predictive analytics."),

      // 8. Conclusion
      heading1("8. Conclusion"),
      body("Across six weeks, this internship progressed from foundational exploratory data analysis to natural language processing and, ultimately, to a full data-driven business strategy — culminating in this final synthesis report. The clearest evidence of growth over the internship is not any single chart or metric, but the ability demonstrated in Weeks 4 and 5 to treat separate analyses as parts of one connected story, using evidence from one dataset to validate and explain findings in another. That habit of cross-checking and synthesis, more than any individual Python technique, is the core data science skill this internship was designed to build."),
    ],
  }],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync("Week6_Final_Report_Comprehensive_Evaluation.docx", buffer);
  console.log("Report generated.");
});
