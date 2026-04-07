/**
 * Slide definitions matching BDG_Template_IM_Presentatie_V4.
 * Each entry maps to an actual slide in template.pptx.
 */

export interface TextField {
  key: string;
  label: string;
  type: "text" | "textarea" | "items";
  default?: string;
  placeholder?: string;
}

export interface ImageSlot {
  key: string;
  label: string;
  placeholderIdx: number; // -1 for direct images (not layout placeholders)
  position: { left: number; top: number; width: number; height: number };
}

export interface SlideDefinition {
  templateIndex: number;
  name: string;
  description: string;
  locked?: boolean; // always included, cannot be toggled off
  textFields: TextField[];
  imageSlots: ImageSlot[];
}

export const SLIDE_DEFINITIONS: SlideDefinition[] = [
  // ─── Slide 1: Titelpagina ───────────────────────────────────────
  {
    templateIndex: 0,
    name: "Titelpagina",
    description: "Openingspagina met BDG-branding",
    locked: true,
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Informatie Memorandum", placeholder: "Informatie Memorandum" },
      { key: "location", label: "Stad", type: "text", placeholder: "Amsterdam" },
      { key: "subtitle", label: "Adres", type: "text", placeholder: "Straatlaan 1-100" },
      { key: "building", label: "Gebouwnaam", type: "text", placeholder: "Naam gebouw" },
      { key: "date", label: "Datum", type: "text", placeholder: "April 2026" },
    ],
    imageSlots: [],
  },

  // ─── Slide 2: Inhoudsopgave ─────────────────────────────────────
  {
    templateIndex: 1,
    name: "Inhoudsopgave",
    description: "Overzicht van hoofdstukken",
    textFields: [
      { key: "items", label: "Hoofdstukken (één per regel)", type: "items", placeholder: "Introductie\nLocatie\nHet Gebouw\nHuurders\nFinancieel\nDuurzaamheid" },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (links)", placeholderIdx: 10, position: { left: 467078, top: 1943100, width: 5628921, height: 4438856 } },
    ],
  },

  // ─── Slide 3: Impressie ─────────────────────────────────────────
  {
    templateIndex: 2,
    name: "Impressie",
    description: "Groot beeld met korte tekst onderaan",
    textFields: [
      { key: "text", label: "Onderschrift", type: "textarea", placeholder: "Een korte beschrijving van het beeld..." },
    ],
    imageSlots: [
      { key: "photo", label: "Impressiefoto (groot)", placeholderIdx: 10, position: { left: -1, top: 931544, width: 11241741, height: 3875780 } },
    ],
  },

  // ─── Slide 4: Introductie ──────────────────────────────────────
  {
    templateIndex: 3,
    name: "Introductie",
    description: "Grote titel links, tekst rechts, foto midden",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Introductie", placeholder: "Introductie" },
      { key: "body", label: "Tekst (rechts)", type: "textarea", placeholder: "Beschrijving van het project..." },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (midden)", placeholderIdx: 11, position: { left: 989013, top: 931863, width: 7267575, height: 5367337 } },
    ],
  },

  // ─── Slide 5: Hoofduitgangspunten ──────────────────────────────
  {
    templateIndex: 4,
    name: "Hoofduitgangspunten",
    description: "6 kernpunten met iconen en foto bovenaan",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Hoofd", placeholder: "Hoofd" },
      { key: "subtitle", label: "Subtitel", type: "text", default: "Uitgangspunten", placeholder: "Uitgangspunten" },
      { key: "point_1", label: "Punt 1", type: "textarea", placeholder: "Eerste kernpunt..." },
      { key: "point_2", label: "Punt 2", type: "textarea", placeholder: "Tweede kernpunt..." },
      { key: "point_3", label: "Punt 3", type: "textarea", placeholder: "Derde kernpunt..." },
      { key: "point_4", label: "Punt 4", type: "textarea", placeholder: "Vierde kernpunt..." },
      { key: "point_5", label: "Punt 5", type: "textarea", placeholder: "Vijfde kernpunt..." },
      { key: "point_6", label: "Punt 6", type: "textarea", placeholder: "Zesde kernpunt..." },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (bovenaan)", placeholderIdx: 11, position: { left: 1, top: 0, width: 9945548, height: 3363913 } },
    ],
  },

  // ─── Slide 6: Locatie (kaart) ──────────────────────────────────
  {
    templateIndex: 6,
    name: "Locatie",
    description: "Kaart met locatie-informatie",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Locatie", placeholder: "Locatie" },
      { key: "building_name", label: "Gebouwnaam (op kaart)", type: "text", placeholder: "Naam van het gebouw" },
    ],
    imageSlots: [
      { key: "map", label: "Kaart / luchtfoto", placeholderIdx: 11, position: { left: 2635648, top: 0, width: 9556352, height: 6040316 } },
    ],
  },

  // ─── Slide 7: Locatie statistieken ─────────────────────────────
  {
    templateIndex: 8,
    name: "Locatie Statistieken",
    description: "Stadscijfers met 3 foto's",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Locatie", placeholder: "Locatie" },
      { key: "description", label: "Beschrijving (links)", type: "textarea", placeholder: "Beschrijving van de stad..." },
      { key: "stat_1_label", label: "Statistiek 1 label", type: "text", placeholder: "Aantal inwoners" },
      { key: "stat_1_value", label: "Statistiek 1 waarde", type: "text", placeholder: "250.000" },
      { key: "stat_2_label", label: "Statistiek 2 label", type: "text", placeholder: "Aantal studenten" },
      { key: "stat_2_value", label: "Statistiek 2 waarde", type: "text", placeholder: "50.000" },
      { key: "stat_3_label", label: "Statistiek 3 label", type: "text", placeholder: "Werkgelegenheid" },
      { key: "stat_3_value", label: "Statistiek 3 waarde", type: "text", placeholder: "150.000" },
    ],
    imageSlots: [
      { key: "photo_1", label: "Foto 1 (rechtsboven)", placeholderIdx: 10, position: { left: 4983163, top: 642938, width: 3328987, height: 1616075 } },
      { key: "photo_2", label: "Foto 2 (rechtsmidden)", placeholderIdx: 11, position: { left: 4983163, top: 2620963, width: 3328987, height: 1616075 } },
      { key: "photo_3", label: "Foto 3 (rechtsonder)", placeholderIdx: 12, position: { left: 4983163, top: 4598988, width: 3328987, height: 1616075 } },
    ],
  },

  // ─── Slide 8: Het Gebouw ───────────────────────────────────────
  {
    templateIndex: 9,
    name: "Het Gebouw",
    description: "Gebouwinformatie met foto",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Naam", placeholder: "Naam" },
      { key: "subtitle", label: "Subtitel", type: "text", default: "Gebouw", placeholder: "Gebouw" },
      { key: "location_label", label: "Locatie", type: "text", placeholder: "Amsterdam" },
      { key: "area_label", label: "Oppervlakte", type: "text", placeholder: "12.000 m2" },
      { key: "state", label: "Huidige staat", type: "textarea", placeholder: "Beschrijving van de huidige staat..." },
      { key: "description", label: "Omschrijving", type: "textarea", placeholder: "Uitgebreide beschrijving..." },
    ],
    imageSlots: [
      { key: "photo", label: "Gebouwfoto", placeholderIdx: 10, position: { left: 479425, top: 931863, width: 6165850, height: 5926137 } },
    ],
  },

  // ─── Slide 9: 3 Foto's ────────────────────────────────────────
  {
    templateIndex: 10,
    name: "3 Foto's",
    description: "Drie foto's met korte teksten",
    textFields: [
      { key: "text_right", label: "Tekst (rechtsonder)", type: "textarea", placeholder: "Beschrijving bij de foto's..." },
      { key: "text_left", label: "Tekst (linksmidden)", type: "textarea", placeholder: "Extra toelichting..." },
    ],
    imageSlots: [
      { key: "photo_1", label: "Foto 1 (linksboven)", placeholderIdx: 11, position: { left: 467079, top: 0, width: 2217791, height: 3227294 } },
      { key: "photo_2", label: "Foto 2 (rechts groot)", placeholderIdx: 12, position: { left: 4505325, top: 0, width: 6346895, height: 5244353 } },
      { key: "photo_3", label: "Foto 3 (linksonder)", placeholderIdx: 13, position: { left: 467079, top: 3429000, width: 3328416, height: 2961921 } },
    ],
  },

  // ─── Slide 10: Tekst ──────────────────────────────────────────
  {
    templateIndex: 11,
    name: "Tekst",
    description: "Titel en tekst links, foto rechts",
    textFields: [
      { key: "title", label: "Titel", type: "text", placeholder: "Titel voor tekst" },
      { key: "body", label: "Tekst", type: "textarea", placeholder: "Uw tekst hier..." },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (rechts)", placeholderIdx: 10, position: { left: 6497022, top: 1, width: 5141407, height: 6180082 } },
    ],
  },

  // ─── Slide 11: Tekst (donkere variant) ────────────────────────
  {
    templateIndex: 12,
    name: "Tekst (variant)",
    description: "Titel en tekst links, foto rechts — donkere achtergrond",
    textFields: [
      { key: "title", label: "Titel", type: "text", placeholder: "Titel voor tekst" },
      { key: "body", label: "Tekst", type: "textarea", placeholder: "Uw tekst hier..." },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (rechts)", placeholderIdx: 10, position: { left: 6497022, top: 1, width: 5141407, height: 6180082 } },
    ],
  },

  // ─── Slide 12: Bulletpoints ───────────────────────────────────
  {
    templateIndex: 13,
    name: "Bulletpoints",
    description: "Foto links, bulletpoints rechts",
    textFields: [
      { key: "title", label: "Titel", type: "text", placeholder: "Titel bulletpoints" },
      { key: "bullets", label: "Bulletpoints (één per regel)", type: "items", placeholder: "Eerste punt\nTweede punt\nDerde punt" },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (links)", placeholderIdx: -1, position: { left: 553570, top: 0, width: 5141407, height: 6180083 } },
    ],
  },

  // ─── Slide 13: Bulletpoints (donkere variant) ─────────────────
  {
    templateIndex: 14,
    name: "Bulletpoints (variant)",
    description: "Foto links, bulletpoints rechts — donkere achtergrond",
    textFields: [
      { key: "title", label: "Titel", type: "text", placeholder: "Titel bulletpoints" },
      { key: "bullets", label: "Bulletpoints (één per regel)", type: "items", placeholder: "Eerste punt\nTweede punt\nDerde punt" },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (links)", placeholderIdx: -1, position: { left: 553570, top: 0, width: 5141407, height: 6180083 } },
    ],
  },

  // ─── Slide 14: Duurzaamheid ───────────────────────────────────
  {
    templateIndex: 15,
    name: "Duurzaamheid",
    description: "3 foto's bovenaan, titel en tekst onderaan",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Duurzaamheid", placeholder: "Duurzaamheid" },
      { key: "body", label: "Tekst", type: "textarea", placeholder: "Beschrijving duurzaamheidsaspecten..." },
    ],
    imageSlots: [
      { key: "photo_1", label: "Foto 1 (links)", placeholderIdx: -1, position: { left: 0, top: 931586, width: 4334204, height: 2726016 } },
      { key: "photo_2", label: "Foto 2 (midden)", placeholderIdx: -1, position: { left: 4544418, top: 931545, width: 4158828, height: 2726056 } },
      { key: "photo_3", label: "Foto 3 (rechts)", placeholderIdx: -1, position: { left: 8913458, top: 931544, width: 3278540, height: 2726056 } },
    ],
  },

  // ─── Slide 15: Plattegrond ────────────────────────────────────
  {
    templateIndex: 16,
    name: "Plattegrond",
    description: "Plattegrond met toelichting",
    textFields: [
      { key: "title", label: "Titel", type: "text", default: "Plattegrond", placeholder: "Een plattegrond" },
      { key: "body", label: "Toelichting (rechts)", type: "textarea", placeholder: "Beschrijving bij de plattegrond..." },
    ],
    imageSlots: [
      { key: "floorplan", label: "Plattegrond", placeholderIdx: -1, position: { left: 545122, top: 1843226, width: 5093677, height: 3375692 } },
    ],
  },

  // ─── Slide 16: Tabel ─────────────────────────────────────────
  {
    templateIndex: 19,
    name: "Tabel",
    description: "Tabel met BDG-styling",
    textFields: [
      { key: "title", label: "Titel", type: "text", placeholder: "Titel tabel" },
      { key: "table_data", label: "Tabelinhoud (tab-gescheiden, eerste rij = headers)", type: "textarea", placeholder: "Kolom 1\tKolom 2\tKolom 3\nWaarde 1\tWaarde 2\tWaarde 3" },
    ],
    imageSlots: [],
  },

  // ─── Slide 17: Contact ────────────────────────────────────────
  {
    templateIndex: 21,
    name: "Contact",
    description: "Contactgegevens met foto",
    textFields: [
      { key: "phone", label: "Telefoon", type: "text", placeholder: "+31 (0)20 305 97 20" },
      { key: "website", label: "Website", type: "text", default: "boelensdegruyter.nl", placeholder: "boelensdegruyter.nl" },
      { key: "social", label: "Social Media", type: "text", placeholder: "LinkedIn" },
      { key: "email", label: "E-mail", type: "text", placeholder: "info@boelensdegruyter.nl" },
    ],
    imageSlots: [
      { key: "photo", label: "Contactfoto", placeholderIdx: 10, position: { left: 988358, top: 931545, width: 5609640, height: 5079290 } },
    ],
  },

  // ─── Slide 18: Disclaimer ────────────────────────────────────
  {
    templateIndex: 22,
    name: "Disclaimer",
    description: "Disclaimer met foto bovenaan",
    textFields: [
      { key: "text", label: "Disclaimertekst (optioneel, standaard wordt gebruikt)", type: "textarea", placeholder: "" },
    ],
    imageSlots: [
      { key: "photo", label: "Foto (bovenaan)", placeholderIdx: 11, position: { left: 0, top: 0, width: 12192000, height: 4686300 } },
    ],
  },
];
