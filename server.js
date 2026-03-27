import { readFileSync } from "fs";
import Anthropic from "@anthropic-ai/sdk";
import express from "express";
import ExcelJS from "exceljs";
import { fileURLToPath } from "url";
import { dirname, join } from "path";

// Load .env
const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);
try {
  const envFile = readFileSync(join(__dirname, ".env"), "utf-8");
  envFile.split("\n").forEach((line) => {
    const [key, ...val] = line.split("=");
    if (key && val.length) process.env[key.trim()] = val.join("=").trim();
  });
} catch {}

const app = express();
app.use(express.json());
app.use(express.static(join(__dirname, "public")));

const anthropic = new Anthropic();

const SYSTEM_PROMPT = `Je bent een top-tier social media strategist, content planner en copywriter.
Je genereert een weekplanning voor social media content op basis van de input van de gebruiker.

BELANGRIJK: Je output MOET valid JSON zijn en NIETS anders. Geen markdown, geen uitleg, alleen JSON.

Het JSON-formaat is:
{
  "pillars": ["pillar1", "pillar2", "pillar3"],
  "posts": [
    {
      "dag": "Ma 30/03",
      "tijd": "07:30",
      "platform": "LinkedIn",
      "pillar": "Pillar naam",
      "format": "Tekstpost",
      "hook": "De scroll-stopper eerste zin",
      "beschrijving": "Kernboodschap in 2-3 zinnen",
      "cta": "Call-to-action",
      "visueel": "Beeld-/videosuggestie en art direction",
      "repurpose": "Hoe hergebruiken op andere platformen"
    }
  ]
}

REGELS:
- Genereer 12-16 posts verspreid over de hele week (maandag t/m zaterdag)
- Gebruik de opgegeven platformen, varieer per dag
- Maak 3-5 content pillars gebaseerd op de activiteit en het thema
- Elke hook moet een scroll-stopper zijn (curiosity gap, bold statement, vraag, story, statistiek)
- CTA's variëren: engagement, soft ask, traffic, share, DM-trigger
- Formats variëren: tekstpost, carousel, reel/video, stories, thread
- Visuele briefings zijn concreet en actionable
- Repurpose-instructies laten zien hoe 1 idee → meerdere platformen gaat
- Taal: Nederlands
- Tone of voice: empathisch, warm, menselijk
- Optimale posttijden voor België/Nederland

PLATFORM-SPECIFIEK:
- Instagram: Reels, carousels (5-10 slides), stories. Hashtags 3-5. Hook in eerste 125 tekens.
- LinkedIn: Tekstposts (1300-1900 tekens), document posts. Max 3-5 hashtags. Professioneel maar menselijk.
- TikTok: Hook in 1-2 sec. 15-60 sec. Trending sounds. Ondertiteling altijd.
- Facebook: Langere posts, community-focus, native video.
- X/Twitter: Kort & punchy (70-100 tekens), threads (max 5-7), max 1-2 hashtags.
- YouTube: Shorts (30-60s verticaal), SEO-titels, thumbnail-beschrijving.`;

app.post("/api/generate", async (req, res) => {
  const { activiteit, why, thema, platformen, week } = req.body;

  if (!activiteit || !thema || !platformen?.length) {
    return res.status(400).json({ error: "Vul alle verplichte velden in." });
  }

  const userPrompt = `Maak een weekplanning voor de volgende week: ${week || "komende week"}

PROFIEL:
- Activiteit/Merk: ${activiteit}
- Why (bestaansreden): ${why || "Niet opgegeven"}
- Thema/Niche: ${thema}
- Platformen: ${platformen.join(", ")}

Genereer een complete weekplanning in JSON-formaat met 12-16 posts.`;

  try {
    const message = await anthropic.messages.create({
      model: "claude-sonnet-4-20250514",
      max_tokens: 8000,
      messages: [
        { role: "user", content: userPrompt },
      ],
      system: SYSTEM_PROMPT,
    });

    const text = message.content[0].text;

    // Extract JSON from response (handle potential markdown wrapping)
    let jsonStr = text;
    const jsonMatch = text.match(/\{[\s\S]*\}/);
    if (jsonMatch) jsonStr = jsonMatch[0];

    const data = JSON.parse(jsonStr);
    res.json(data);
  } catch (err) {
    console.error("Generation error:", err);
    res.status(500).json({
      error: "Er ging iets mis bij het genereren. Probeer opnieuw.",
    });
  }
});

app.post("/api/download", async (req, res) => {
  const { posts, activiteit, week } = req.body;

  const workbook = new ExcelJS.Workbook();
  const ws = workbook.addWorksheet("Weekplanning");

  // Header styling
  const headerStyle = {
    font: { bold: true, color: { argb: "FFFFFFFF" }, size: 11 },
    fill: {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF2B5797" },
    },
    alignment: { wrapText: true, vertical: "middle" },
    border: {
      top: { style: "thin" },
      bottom: { style: "thin" },
      left: { style: "thin" },
      right: { style: "thin" },
    },
  };

  const columns = [
    { header: "Dag", key: "dag", width: 12 },
    { header: "Tijd", key: "tijd", width: 8 },
    { header: "Platform", key: "platform", width: 14 },
    { header: "Content Pillar", key: "pillar", width: 22 },
    { header: "Format", key: "format", width: 20 },
    { header: "Hook", key: "hook", width: 50 },
    { header: "Beschrijving", key: "beschrijving", width: 55 },
    { header: "CTA", key: "cta", width: 45 },
    { header: "Visuele Briefing", key: "visueel", width: 50 },
    { header: "Repurpose", key: "repurpose", width: 50 },
  ];

  ws.columns = columns;

  // Style header row
  ws.getRow(1).eachCell((cell) => {
    Object.assign(cell, headerStyle);
    cell.font = headerStyle.font;
    cell.fill = headerStyle.fill;
    cell.alignment = headerStyle.alignment;
    cell.border = headerStyle.border;
  });

  // Add data rows
  const lightFill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFF2F7FB" },
  };
  const cellBorder = {
    top: { style: "thin" },
    bottom: { style: "thin" },
    left: { style: "thin" },
    right: { style: "thin" },
  };

  posts.forEach((post, i) => {
    const row = ws.addRow(post);
    row.eachCell((cell) => {
      cell.alignment = { wrapText: true, vertical: "top" };
      cell.border = cellBorder;
      if (i % 2 === 0) cell.fill = lightFill;
    });
  });

  // Freeze header & auto-filter
  ws.views = [{ state: "frozen", ySplit: 1 }];
  ws.autoFilter = `A1:J${posts.length + 1}`;

  const filename = `Weekplanning_${(activiteit || "content").replace(/\s+/g, "_")}.xlsx`;
  res.setHeader(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );
  res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);

  await workbook.xlsx.write(res);
  res.end();
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Social Content Planner draait op http://localhost:${PORT}`);
});
