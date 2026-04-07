import { NextRequest, NextResponse } from "next/server";
import Anthropic from "@anthropic-ai/sdk";
import { generatePptx, type SlideContent, type SlideImages } from "@/lib/pptx-generator";

const SYSTEM_PROMPT = `Je bent een presentatie-expert voor Boelens de Gruyter (BDG), een vastgoedontwikkelaar.
Je taak is om op basis van een prompt de CONTENT te genereren voor een vaste PowerPoint-structuur van 24 slides.

De presentatie volgt ALTIJD exact dezelfde layout als de BDG Template. Jij genereert alleen de tekst-content per slide.
De layout, afbeeldingen, achtergronden en styling worden automatisch uit het template overgenomen.

Je moet ALTIJD exact 24 slides genereren in een JSON array. Elke slide heeft een vast doel — vul ze allemaal in met relevante content op basis van de prompt.

═══ DE 24 SLIDES EN HUN VELDEN ═══

[0] TITELPAGINA — De openingsslide
Velden: title (string), location (string: stad), subtitle (string: adres), building (string: gebouwnaam), date (string: datum)

[1] INHOUDSOPGAVE — Overzicht hoofdstukken
Velden: title (string, standaard "Inhoudsopgave"), items (string[]: max 9 hoofdstuktitels die de rest van de presentatie beschrijven)

[2] IMPRESSIE — Grote foto met korte tekst onderaan
Velden: text (string: 1-2 zinnen sfeerimpressie)

[3] INTRODUCTIE — Grote titel links, korte tekst rechts
Velden: title (string, bijv. "Introductie"), body (string: 3-5 zinnen projectbeschrijving)

[4] HOOFDUITGANGSPUNTEN — 6 kernpunten in grid met iconen
Velden: title (string, bijv. "Hoofd"), subtitle (string, bijv. "Uitgangspunten"), point_1 t/m point_6 (string: elk 2-3 zinnen per kernpunt)

[5] HOOFDUITGANGSPUNTEN V2 — Vervolg 6 kernpunten
Velden: title (string), subtitle (string), point_1 t/m point_6 (string: elk 2-3 zinnen)

[6] LOCATIE (KAART) — Locatiekaart met gebouwnaam
Velden: title (string, standaard "Locatie"), building_name (string: naam gebouw op kaart)

[7] LOCATIE (DETAIL) — Detailkaart
Velden: title (string, standaard "Locatie"), building_name (string)

[8] LOCATIE STATISTIEKEN — Stadscijfers met 3 foto's
Velden: title (string), description (string: 3-5 zinnen over de stad/locatie), stat_1 (string: bijv. "Aantal inwoners\\n250.000"), stat_2 (string), stat_3 (string)

[9] HET GEBOUW — Gebouwinformatie met foto
Velden: title (string: eerste deel titel, bijv. "Naam"), subtitle (string: tweede deel, bijv. "Gebouw"), location_label (string: "Locatie | Amsterdam"), area_label (string: "Oppervlakte | 12.000 m2"), state (string: "Huidige staat | beschrijving..."), description (string: uitgebreide tekst)

[10] 3 FOTO'S — Drie foto's met korte teksten
Velden: text_left (string: beschrijving links), text_right (string: beschrijving rechts)

[11] TEKST — Titel + tekst links, foto rechts
Velden: title (string), body (string: 4-6 zinnen)

[12] TEKST (VARIANT) — Donkere variant titel + tekst
Velden: title (string), body (string: 4-6 zinnen)

[13] BULLETPOINTS — Foto links, bulletpoints rechts
Velden: title (string), bullets (string[]: 4-8 bulletpoints)

[14] BULLETPOINTS (VARIANT) — Donkere variant
Velden: title (string), bullets (string[]: 4-8 bulletpoints)

[15] DUURZAAMHEID — 3 foto's boven, tekst onder
Velden: title (string, standaard "Duurzaamheid"), body (string: 3-5 zinnen over duurzaamheid)

[16] PLATTEGROND — Plattegrond met toelichting
Velden: title (string, bijv. "Plattegrond"), body (string: beschrijving indeling)

[17] 2 PLATTEGRONDEN — Twee plattegronden met tekst
Velden: title (string), text_left (string: toelichting plattegrond 1), text_right (string: toelichting plattegrond 2)

[18] BREED PLATTEGROND — Brede plattegrond
Velden: title (string), body (string: beschrijving)

[19] TABEL — Tabel met data
Velden: title (string), headers (string[]: kolomkoppen), rows (string[][]: rijen data, max 8 rijen)

[20] TIJDLIJN — Planning Q1-Q4
Velden: title (string, standaard "Tijdlijn"), q1_title (string: "Titel jaar\\nBeschrijving"), q1_event_1 (string: "Maand\\nOmschrijving"), q1_event_2 (string), q1_event_3 (string), q2_title (string), q3_title (string), q4_title (string), q4_deadline (string: "Oplevering\\nDatum")

[21] CONTACT — Contactgegevens
Velden: phone (string: "Telefoon\\n+31 20 305 97 20"), website (string: "Website\\nboelensdegruyter.nl"), social (string: "Social Media\\nLinkedIn"), email (string: "E-mail\\ninfo@boelensdegruyter.nl")

[22] DISCLAIMER V1 — Disclaimer met foto
Velden: disclaimer_text (string: laat leeg voor standaard disclaimer)

[23] DISCLAIMER V2 — Disclaimer met gebouwnaam
Velden: building_name (string: naam gebouw groot), address (string: straat + stad)

═══ REGELS ═══
- Genereer ALTIJD exact 24 objecten in de "slides" array, in volgorde [0] t/m [23]
- Maak alle content relevant voor het onderwerp uit de prompt
- Gebruik Nederlands tenzij de gebruiker expliciet Engels vraagt
- Houd teksten professioneel en beknopt — dit is vastgoed, geen blog
- Slide [4] en [5] zijn twee pagina's uitgangspunten — verdeel 12 kernpunten over beide
- Slide [11] en [12] zijn twee tekstslides — gebruik ze voor verschillende onderdelen
- Slide [13] en [14] zijn twee bulletpoint-slides — gebruik ze voor verschillende onderdelen
- Slide [16], [17], [18] zijn drie plattegrond-slides — beschrijf verschillende verdiepingen/onderdelen
- Slide [22] disclaimer_text mag leeg ("") zijn voor de standaard BDG disclaimer
- Contact gegevens (slide 21) altijd BDG standaardgegevens gebruiken
- Statistieken op slide [8]: gebruik echte/realistische cijfers als je ze kent, anders realistische schattingen
- \\n in velden betekent een nieuwe regel in de PowerPoint

Antwoord ALLEEN met valid JSON:
{
  "slides": [ ...24 objecten... ]
}

Geen extra tekst, uitleg of markdown. Alleen de JSON.`;

// Slide names for image upload labeling
const SLIDE_IMAGE_SLOTS: Record<
  number,
  { key: string; label: string }[]
> = {
  1: [{ key: "photo", label: "Inhoudsopgave foto" }],
  2: [{ key: "photo", label: "Impressiefoto" }],
  3: [{ key: "photo", label: "Introductie foto" }],
  4: [{ key: "photo", label: "Uitgangspunten foto" }],
  5: [{ key: "photo", label: "Uitgangspunten v2 foto" }],
  6: [{ key: "map", label: "Locatiekaart" }],
  7: [{ key: "map", label: "Locatie detailkaart" }],
  8: [
    { key: "photo_1", label: "Locatie foto 1" },
    { key: "photo_2", label: "Locatie foto 2" },
    { key: "photo_3", label: "Locatie foto 3" },
  ],
  9: [{ key: "photo", label: "Gebouwfoto" }],
  10: [
    { key: "photo_1", label: "Foto 1 (linksboven)" },
    { key: "photo_2", label: "Foto 2 (rechts)" },
    { key: "photo_3", label: "Foto 3 (linksonder)" },
  ],
  11: [{ key: "photo", label: "Tekst slide foto" }],
  12: [{ key: "photo", label: "Tekst variant foto" }],
  13: [{ key: "photo", label: "Bulletpoints foto" }],
  14: [{ key: "photo", label: "Bulletpoints variant foto" }],
  15: [
    { key: "photo_1", label: "Duurzaamheid foto 1" },
    { key: "photo_2", label: "Duurzaamheid foto 2" },
    { key: "photo_3", label: "Duurzaamheid foto 3" },
  ],
  16: [{ key: "floorplan", label: "Plattegrond" }],
  17: [
    { key: "floorplan_1", label: "Plattegrond 1" },
    { key: "floorplan_2", label: "Plattegrond 2" },
  ],
  18: [{ key: "floorplan", label: "Breed plattegrond" }],
  21: [{ key: "photo", label: "Contactfoto" }],
  22: [{ key: "photo", label: "Disclaimer foto" }],
};

export { SLIDE_IMAGE_SLOTS };

export async function POST(request: NextRequest) {
  try {
    const formData = await request.formData();
    const prompt = formData.get("prompt") as string;

    if (!prompt || typeof prompt !== "string") {
      return NextResponse.json(
        { error: "Prompt is vereist" },
        { status: 400 },
      );
    }

    // Step 1: Generate slide content with Claude
    const anthropic = new Anthropic({
      apiKey: process.env.ANTHROPIC_API_KEY,
    });
    const message = await anthropic.messages.create({
      model: "claude-sonnet-4-20250514",
      max_tokens: 8192,
      messages: [{ role: "user", content: prompt }],
      system: SYSTEM_PROMPT,
    });

    const responseText =
      message.content[0].type === "text" ? message.content[0].text : "";

    // Parse JSON
    let slideData: { slides: SlideContent[] };
    try {
      const jsonMatch = responseText.match(/```(?:json)?\s*([\s\S]*?)```/);
      const jsonStr = jsonMatch ? jsonMatch[1].trim() : responseText.trim();
      slideData = JSON.parse(jsonStr);
    } catch {
      return NextResponse.json(
        { error: "Kon de gegenereerde content niet verwerken", raw: responseText },
        { status: 500 },
      );
    }

    if (
      !slideData.slides ||
      !Array.isArray(slideData.slides) ||
      slideData.slides.length !== 24
    ) {
      return NextResponse.json(
        { error: `Verwacht 24 slides, kreeg ${slideData.slides?.length || 0}` },
        { status: 500 },
      );
    }

    // Step 2: Collect uploaded images as in-memory Buffers
    const slidesImages: SlideImages[] = Array.from(
      { length: 24 },
      () => ({}),
    );

    for (const [formKey, formValue] of formData.entries()) {
      if (formKey.startsWith("image_") && formValue instanceof File) {
        const parts = formKey.split("_");
        if (parts.length >= 3) {
          const slideIdx = parseInt(parts[1], 10);
          const slotKey = parts.slice(2).join("_");
          const buffer = Buffer.from(await formValue.arrayBuffer());
          slidesImages[slideIdx][slotKey] = buffer;
        }
      }
    }

    // Step 3: Generate PPTX — pure TypeScript, no Python
    const pptxBuffer = await generatePptx(slideData.slides, slidesImages);

    return new NextResponse(new Uint8Array(pptxBuffer), {
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "Content-Disposition": `attachment; filename="BDG_Presentatie_${Date.now()}.pptx"`,
      },
    });
  } catch (error: unknown) {
    const message =
      error instanceof Error ? error.message : "Er ging iets mis";
    console.error("Generation error:", message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
