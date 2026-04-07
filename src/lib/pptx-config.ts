/**
 * PPTX Template Configuration
 * Field positions, image slots, and constants ported from Python bdg_template.py
 */

// ─── Constants ────────────────────────────────────────────────────
export const NUM_TEMPLATE_SLIDES = 24;
export const FONT_HEADING = "Manrope";
export const FONT_BODY = "Manrope Light";
export const COLOR_PRIMARY = "3F647B";
export const COLOR_WHITE = "FFFFFF";

// ─── XML Namespaces ───────────────────────────────────────────────
export const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
} as const;

// ─── Text field positions per slide ───────────────────────────────
// Each entry: { key, pos: [left, top] } in EMU
export interface FieldDef {
  key: string;
  pos: [number, number];
}

export const SLIDE_FIELDS: Record<number, FieldDef[]> = {
  0: [
    { key: "title", pos: [662041, 1923747] },
    { key: "_subtitle_line", pos: [662041, 3548604] },
    { key: "date", pos: [729278, 5926712] },
  ],
  1: [
    { key: "title", pos: [942567, 680247] },
    { key: "_numbers", pos: [7201611, 2522922] },
    { key: "_items_text", pos: [7799538, 2523708] },
  ],
  2: [
    { key: "text", pos: [836216, 4993929] },
  ],
  3: [
    { key: "title", pos: [516368, 489289] },
    { key: "body", pos: [8680077, 2028616] },
  ],
  4: [
    { key: "title", pos: [453613, 502737] },
    { key: "subtitle", pos: [1186472, 1253657] },
    { key: "point_1", pos: [833565, 4215170] },
    { key: "point_2", pos: [833564, 5563260] },
    { key: "point_3", pos: [4104552, 4221389] },
    { key: "point_4", pos: [4104551, 5569479] },
    { key: "point_5", pos: [7375539, 4228618] },
    { key: "point_6", pos: [7375538, 5576708] },
  ],
  5: [
    { key: "title", pos: [453613, 502737] },
    { key: "subtitle", pos: [1186472, 1253657] },
    { key: "point_1", pos: [833565, 3966383] },
    { key: "point_2", pos: [833564, 5314473] },
    { key: "point_3", pos: [4104552, 3972602] },
    { key: "point_4", pos: [4104551, 5320692] },
    { key: "point_5", pos: [7375539, 3979831] },
    { key: "point_6", pos: [7375538, 5327921] },
  ],
  6: [
    { key: "title", pos: [473783, 502737] },
    { key: "building_name", pos: [569053, 3235505] },
  ],
  7: [
    { key: "title", pos: [473783, 502737] },
    { key: "building_name", pos: [569053, 3235505] },
  ],
  8: [
    { key: "title", pos: [473783, 502737] },
    { key: "description", pos: [536259, 2236392] },
    { key: "stat_1", pos: [8889893, 966247] },
    { key: "stat_2", pos: [8889893, 2882695] },
    { key: "stat_3", pos: [8889893, 4860847] },
  ],
  9: [
    { key: "title", pos: [453613, 502737] },
    { key: "subtitle", pos: [1186472, 1253657] },
    { key: "location_label", pos: [7124700, 1218431] },
    { key: "area_label", pos: [9591416, 1218431] },
    { key: "state", pos: [7124700, 2228405] },
    { key: "description", pos: [7124700, 4186154] },
  ],
  10: [
    { key: "text_left", pos: [2817627, 2173086] },
    { key: "text_right", pos: [4398184, 5379916] },
  ],
  11: [
    { key: "title", pos: [781197, 559208] },
    { key: "body", pos: [781197, 1769269] },
  ],
  12: [
    { key: "title", pos: [781197, 559208] },
    { key: "body", pos: [781197, 2034309] },
  ],
  13: [
    { key: "title", pos: [6402047, 747466] },
    { key: "_bullets_text", pos: [6402047, 1930596] },
  ],
  14: [
    { key: "title", pos: [6402047, 747466] },
    { key: "_bullets_text", pos: [6402047, 2195636] },
  ],
  15: [
    { key: "title", pos: [772405, 3904102] },
    { key: "body", pos: [753182, 4921621] },
  ],
  16: [
    { key: "title", pos: [781197, 559208] },
    { key: "body", pos: [7211761, 2067769] },
  ],
  17: [
    { key: "title", pos: [781197, 559208] },
    { key: "text_left", pos: [1929945, 5769941] },
    { key: "text_right", pos: [7539437, 5769941] },
  ],
  18: [
    { key: "title", pos: [781197, 559208] },
    { key: "body", pos: [2580576, 5769941] },
  ],
  19: [
    { key: "title", pos: [781198, 559208] },
  ],
  20: [
    { key: "title", pos: [781197, 559208] },
    { key: "q1_title", pos: [1030430, 4500392] },
    { key: "q1_event_1", pos: [2880396, 2073144] },
    { key: "q1_event_2", pos: [3406329, 4161911] },
    { key: "q1_event_3", pos: [4247677, 2109382] },
    { key: "q2_title", pos: [5055897, 4500392] },
    { key: "q3_title", pos: [7027369, 1629445] },
    { key: "q4_title", pos: [9009159, 4500392] },
    { key: "q4_deadline", pos: [9320787, 1618168] },
  ],
  21: [
    { key: "phone", pos: [7057213, 3224380] },
    { key: "website", pos: [9523929, 3224380] },
    { key: "social", pos: [7057213, 4234354] },
    { key: "email", pos: [9523929, 4234354] },
  ],
  22: [
    { key: "disclaimer_text", pos: [1030429, 5506152] },
  ],
  23: [
    { key: "building_name", pos: [622986, 1122970] },
    { key: "address", pos: [3379019, 2035143] },
  ],
};

// ─── Image slots per slide ────────────────────────────────────────
export interface ImageSlotDef {
  key: string;
  idx: number; // placeholder index, -1 for direct image shapes
  pos: [number, number, number, number]; // [left, top, width, height] in EMU
}

export const IMAGE_SLOTS: Record<number, ImageSlotDef[]> = {
  1: [{ key: "photo", idx: 10, pos: [467078, 1943100, 5628921, 4438856] }],
  2: [{ key: "photo", idx: 10, pos: [-1, 931544, 11241741, 3875780] }],
  3: [{ key: "photo", idx: 11, pos: [989013, 931863, 7267575, 5367337] }],
  4: [{ key: "photo", idx: 11, pos: [1, 0, 9945548, 3363913] }],
  5: [{ key: "photo", idx: 11, pos: [1, 0, 9945548, 3363913] }],
  6: [{ key: "map", idx: 11, pos: [2635648, 0, 9556352, 6040316] }],
  7: [{ key: "map", idx: 11, pos: [2641918, 0, 9556352, 6040316] }],
  8: [
    { key: "photo_1", idx: 10, pos: [4983163, 642938, 3328987, 1616075] },
    { key: "photo_2", idx: 11, pos: [4983163, 2620963, 3328987, 1616075] },
    { key: "photo_3", idx: 12, pos: [4983163, 4598988, 3328987, 1616075] },
  ],
  9: [{ key: "photo", idx: 10, pos: [479425, 931863, 6165850, 5926137] }],
  10: [
    { key: "photo_1", idx: 11, pos: [467079, 0, 2217791, 3227294] },
    { key: "photo_2", idx: 12, pos: [4505325, 0, 6346895, 5244353] },
    { key: "photo_3", idx: 13, pos: [467079, 3429000, 3328416, 2961921] },
  ],
  11: [{ key: "photo", idx: 10, pos: [6497022, 1, 5141407, 6180082] }],
  12: [{ key: "photo", idx: 10, pos: [6497022, 1, 5141407, 6180082] }],
  13: [{ key: "photo", idx: -1, pos: [553570, 0, 5141407, 6180083] }],
  14: [{ key: "photo", idx: -1, pos: [553570, 0, 5141407, 6180083] }],
  15: [
    { key: "photo_1", idx: -1, pos: [0, 931586, 4334204, 2726016] },
    { key: "photo_2", idx: -1, pos: [4544418, 931545, 4158828, 2726056] },
    { key: "photo_3", idx: -1, pos: [8913458, 931544, 3278540, 2726056] },
  ],
  16: [{ key: "floorplan", idx: -1, pos: [545122, 1843226, 5093677, 3375692] }],
  17: [
    { key: "floorplan_1", idx: -1, pos: [545122, 1843226, 5093677, 3375692] },
    { key: "floorplan_2", idx: -1, pos: [6096000, 1843226, 5093677, 3375692] },
  ],
  18: [{ key: "floorplan", idx: -1, pos: [1402371, 1406087, 9387255, 3904467] }],
  21: [{ key: "photo", idx: 10, pos: [988358, 931545, 5609640, 5079290] }],
  22: [{ key: "photo", idx: 11, pos: [0, 0, 12192000, 4686300] }],
};

// ─── Placeholder text patterns to clean up ────────────────────────
export const PLACEHOLDER_PATTERNS = [
  /faketekst/i,
  /Lorem ipsum/i,
  /XXXXXX/,
  /XXX t\/m XXX/,
  /XX maand 2026/,
  /Naam stad/,
  /Naam gebouw/,
  /Naam van het gebouw/,
  /\bXXX\b/,
];

export const PLACEHOLDER_RE = new RegExp(
  PLACEHOLDER_PATTERNS.map((r) => r.source).join("|"),
  "i",
);

// ─── Computed fields ──────────────────────────────────────────────
export function computeFields(
  slideIndex: number,
  content: Record<string, unknown>,
): Record<string, string> {
  const computed: Record<string, string> = {};

  if (slideIndex === 0) {
    const parts = [
      content.location as string || "",
      content.subtitle as string || "",
      content.building as string || "",
    ].filter(Boolean);
    computed._subtitle_line = parts.join("\n");
  } else if (slideIndex === 1) {
    let items = content.items as string[] | string;
    if (typeof items === "string") {
      items = items.split("\n").map((s) => s.trim()).filter(Boolean);
    }
    if (Array.isArray(items)) {
      computed._numbers = items.map((_, i) => `${String(i + 1).padStart(2, "0")}.`).join("\n");
      computed._items_text = items.join("\n");
    }
  } else if (slideIndex === 13 || slideIndex === 14) {
    let bullets = content.bullets as string[] | string;
    if (typeof bullets === "string") {
      bullets = bullets.split("\n").map((s) => s.trim()).filter(Boolean);
    }
    if (Array.isArray(bullets)) {
      computed._bullets_text = bullets.map((b) => `\u2014  ${b}`).join("\n");
    }
  }

  return computed;
}
