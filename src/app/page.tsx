"use client";

import { useState, useRef } from "react";

type Status = "idle" | "generating" | "success" | "error";

// ─── Template definitions ─────────────────────────────────────────
interface Template {
  id: string;
  name: string;
  description: string;
  slideCount: number;
  color: string;
}

const TEMPLATES: Template[] = [
  {
    id: "bdg-im",
    name: "IM Presentatie",
    description: "Informatie Memorandum — volledig vastgoed presentatie template met 24 slides",
    slideCount: 24,
    color: "#3F647B",
  },
  // More templates will be added here later
];

// ─── Image slots per slide ────────────────────────────────────────
const SLIDE_IMAGE_CONFIG: {
  slideIndex: number;
  slideName: string;
  slots: { key: string; label: string }[];
}[] = [
  { slideIndex: 1, slideName: "Inhoudsopgave", slots: [{ key: "photo", label: "Foto (links)" }] },
  { slideIndex: 2, slideName: "Impressie", slots: [{ key: "photo", label: "Impressiefoto (groot)" }] },
  { slideIndex: 3, slideName: "Introductie", slots: [{ key: "photo", label: "Foto (midden)" }] },
  { slideIndex: 4, slideName: "Uitgangspunten", slots: [{ key: "photo", label: "Foto (bovenaan)" }] },
  { slideIndex: 5, slideName: "Uitgangspunten v2", slots: [{ key: "photo", label: "Foto (bovenaan)" }] },
  { slideIndex: 6, slideName: "Locatie (kaart)", slots: [{ key: "map", label: "Kaart / Luchtfoto" }] },
  { slideIndex: 7, slideName: "Locatie (detail)", slots: [{ key: "map", label: "Detailkaart" }] },
  {
    slideIndex: 8, slideName: "Locatie statistieken", slots: [
      { key: "photo_1", label: "Foto 1" },
      { key: "photo_2", label: "Foto 2" },
      { key: "photo_3", label: "Foto 3" },
    ],
  },
  { slideIndex: 9, slideName: "Het Gebouw", slots: [{ key: "photo", label: "Gebouwfoto" }] },
  {
    slideIndex: 10, slideName: "3 Foto's", slots: [
      { key: "photo_1", label: "Foto 1 (linksboven)" },
      { key: "photo_2", label: "Foto 2 (rechts groot)" },
      { key: "photo_3", label: "Foto 3 (linksonder)" },
    ],
  },
  { slideIndex: 11, slideName: "Tekst", slots: [{ key: "photo", label: "Foto (rechts)" }] },
  { slideIndex: 12, slideName: "Tekst (variant)", slots: [{ key: "photo", label: "Foto (rechts)" }] },
  { slideIndex: 13, slideName: "Bulletpoints", slots: [{ key: "photo", label: "Foto (links)" }] },
  { slideIndex: 14, slideName: "Bulletpoints (variant)", slots: [{ key: "photo", label: "Foto (links)" }] },
  {
    slideIndex: 15, slideName: "Duurzaamheid", slots: [
      { key: "photo_1", label: "Foto 1 (links)" },
      { key: "photo_2", label: "Foto 2 (midden)" },
      { key: "photo_3", label: "Foto 3 (rechts)" },
    ],
  },
  { slideIndex: 16, slideName: "Plattegrond", slots: [{ key: "floorplan", label: "Plattegrond" }] },
  {
    slideIndex: 17, slideName: "2 Plattegronden", slots: [
      { key: "floorplan_1", label: "Plattegrond 1" },
      { key: "floorplan_2", label: "Plattegrond 2" },
    ],
  },
  { slideIndex: 18, slideName: "Breed plattegrond", slots: [{ key: "floorplan", label: "Plattegrond (breed)" }] },
  { slideIndex: 21, slideName: "Contact", slots: [{ key: "photo", label: "Contactfoto" }] },
  { slideIndex: 22, slideName: "Disclaimer", slots: [{ key: "photo", label: "Foto (bovenaan)" }] },
];

export default function Home() {
  const [selectedTemplate, setSelectedTemplate] = useState<string>("bdg-im");
  const [prompt, setPrompt] = useState("");
  const [status, setStatus] = useState<Status>("idle");
  const [error, setError] = useState("");
  const [showImages, setShowImages] = useState(false);
  const [images, setImages] = useState<Record<string, File>>({});
  const [previews, setPreviews] = useState<Record<string, string>>({});
  const fileInputRefs = useRef<Record<string, HTMLInputElement | null>>({});

  function handleImageSelect(formKey: string, file: File | null) {
    if (!file) return;
    setImages((prev) => ({ ...prev, [formKey]: file }));
    const url = URL.createObjectURL(file);
    setPreviews((prev) => ({ ...prev, [formKey]: url }));
  }

  function removeImage(formKey: string) {
    setImages((prev) => {
      const next = { ...prev };
      delete next[formKey];
      return next;
    });
    setPreviews((prev) => {
      if (prev[formKey]) URL.revokeObjectURL(prev[formKey]);
      const next = { ...prev };
      delete next[formKey];
      return next;
    });
    const input = fileInputRefs.current[formKey];
    if (input) input.value = "";
  }

  async function handleGenerate() {
    if (!prompt.trim() || !selectedTemplate) return;
    setStatus("generating");
    setError("");

    try {
      const formData = new FormData();
      formData.append("prompt", prompt.trim());
      formData.append("template", selectedTemplate);

      for (const [key, file] of Object.entries(images)) {
        formData.append(key, file);
      }

      const response = await fetch("/api/generate", {
        method: "POST",
        body: formData,
      });

      if (!response.ok) {
        const errData = await response.json().catch(() => ({}));
        throw new Error(errData.error || "Er ging iets mis");
      }

      const blob = await response.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      const disposition = response.headers.get("Content-Disposition");
      const filename =
        disposition?.match(/filename="(.+)"/)?.[1] ||
        `BDG_Presentatie_${Date.now()}.pptx`;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(url);
      setStatus("success");
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : "Er ging iets mis";
      setError(message);
      setStatus("error");
    }
  }

  const imageCount = Object.keys(images).length;
  const currentTemplate = TEMPLATES.find((t) => t.id === selectedTemplate);

  return (
    <div className="flex flex-col min-h-screen">
      {/* Header */}
      <header className="w-full py-8 px-8 md:px-16">
        <div className="max-w-6xl mx-auto flex items-center justify-between">
          <div className="flex items-center gap-4">
            <div className="logo-shape-blue" />
            <div className="font-extrabold text-sm tracking-widest leading-tight uppercase">
              Boelens<br />de Gruyter
            </div>
          </div>
          <div className="text-sm font-bold uppercase tracking-widest opacity-60">
            Presentatie Generator
          </div>
        </div>
      </header>

      {/* Main */}
      <main className="flex-1 px-8 md:px-16 pb-20">
        <div className="max-w-6xl mx-auto">

          {/* Hero title */}
          <div className="mb-12">
            <h1 className="text-5xl md:text-6xl font-extrabold leading-tight mb-4">
              Nieuwe<br />presentatie
            </h1>
            <hr className="divider-accent mb-6" />
            <p className="text-lg font-semibold opacity-70 max-w-xl">
              Selecteer een template, beschrijf het project, en de AI genereert
              automatisch een volledige professionele presentatie.
            </p>
          </div>

          {/* Template selection */}
          <div className="mb-10">
            <h2 className="text-xs font-bold uppercase tracking-widest mb-4 opacity-60">
              1. Kies een template
            </h2>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
              {TEMPLATES.map((template) => (
                <button
                  key={template.id}
                  type="button"
                  onClick={() => setSelectedTemplate(template.id)}
                  className={`template-card bg-white rounded-lg p-6 text-left ${
                    selectedTemplate === template.id ? "selected" : ""
                  }`}
                >
                  <div className="flex items-start justify-between mb-3">
                    <div
                      className="w-10 h-10 rounded flex items-center justify-center text-white font-bold text-sm"
                      style={{ backgroundColor: template.color }}
                    >
                      {template.slideCount}
                    </div>
                    {selectedTemplate === template.id && (
                      <div className="w-6 h-6 rounded-full bg-[var(--primary-blue)] flex items-center justify-center">
                        <svg className="w-3.5 h-3.5 text-white" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={3}>
                          <path strokeLinecap="round" strokeLinejoin="round" d="M5 13l4 4L19 7" />
                        </svg>
                      </div>
                    )}
                  </div>
                  <h3 className="font-bold text-base mb-1">{template.name}</h3>
                  <p className="text-xs opacity-60 leading-relaxed">{template.description}</p>
                </button>
              ))}

              {/* Placeholder for future templates */}
              <div className="template-card bg-white/40 rounded-lg p-6 text-left border-2 border-dashed border-[var(--primary-blue)]/20 flex items-center justify-center"
                   style={{ cursor: "default" }}>
                <div className="text-center opacity-40">
                  <div className="text-2xl mb-1">+</div>
                  <p className="text-xs font-bold uppercase tracking-wide">Meer templates binnenkort</p>
                </div>
              </div>
            </div>
          </div>

          {/* Content section */}
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
            {/* Left: Prompt + images */}
            <div className="lg:col-span-2">
              <h2 className="text-xs font-bold uppercase tracking-widest mb-4 opacity-60">
                2. Beschrijf het project
              </h2>

              <div className="bg-white rounded-lg p-8">
                <textarea
                  value={prompt}
                  onChange={(e) => setPrompt(e.target.value)}
                  placeholder="Bijv. 'Informatie memorandum voor een kantoorgebouw aan de Zuidas in Amsterdam, 12.000m2, volledig verhuurd, BREEAM Excellent, oplevering Q3 2027...'"
                  className="w-full h-44 px-5 py-4 border-2 border-[var(--primary-blue)]/10 rounded-lg text-sm
                             focus:outline-none focus:border-[var(--primary-blue)] resize-none
                             placeholder:opacity-40 transition-colors"
                  style={{ color: "var(--primary-blue)" }}
                  disabled={status === "generating"}
                />

                {/* Image upload toggle */}
                <button
                  type="button"
                  onClick={() => setShowImages(!showImages)}
                  className="mt-4 flex items-center gap-2 text-sm font-bold cursor-pointer
                             transition-colors uppercase tracking-wide opacity-70 hover:opacity-100"
                >
                  <svg
                    className={`w-4 h-4 transition-transform ${showImages ? "rotate-90" : ""}`}
                    fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}
                  >
                    <path strokeLinecap="round" strokeLinejoin="round" d="M9 5l7 7-7 7" />
                  </svg>
                  Afbeeldingen ({imageCount})
                </button>

                {/* Image upload grid */}
                {showImages && (
                  <div className="mt-4 space-y-4 animate-slide-up">
                    <p className="text-xs opacity-50">
                      Upload eigen afbeeldingen per slide. Niet-ingevulde slots behouden de template-afbeelding.
                    </p>
                    {SLIDE_IMAGE_CONFIG.map((slideConfig) => (
                      <div key={slideConfig.slideIndex} className="border border-[var(--primary-blue)]/10 rounded-lg p-4">
                        <div className="text-xs font-bold opacity-50 mb-2 uppercase tracking-wide">
                          Slide {slideConfig.slideIndex + 1}: {slideConfig.slideName}
                        </div>
                        <div className={`grid gap-3 ${slideConfig.slots.length > 1 ? "grid-cols-2 sm:grid-cols-3" : "grid-cols-1"}`}>
                          {slideConfig.slots.map((slot) => {
                            const formKey = `image_${slideConfig.slideIndex}_${slot.key}`;
                            const preview = previews[formKey];
                            return (
                              <div key={formKey} className="relative">
                                <label className="text-xs opacity-50 mb-1 block">{slot.label}</label>
                                {preview ? (
                                  <div className="relative group">
                                    <img
                                      src={preview}
                                      alt={slot.label}
                                      className="w-full h-20 object-cover rounded border border-[var(--primary-blue)]/10"
                                    />
                                    <button
                                      type="button"
                                      onClick={() => removeImage(formKey)}
                                      className="absolute top-1 right-1 bg-[var(--accent-orange)] text-white rounded-full w-5 h-5
                                                 flex items-center justify-center text-xs opacity-0 group-hover:opacity-100
                                                 transition-opacity cursor-pointer"
                                    >
                                      x
                                    </button>
                                  </div>
                                ) : (
                                  <label
                                    className="flex items-center justify-center w-full h-20 border-2 border-dashed
                                               border-[var(--primary-blue)]/15 rounded cursor-pointer
                                               hover:border-[var(--primary-blue)]/40 hover:bg-[var(--primary-blue)]/5
                                               transition-colors"
                                  >
                                    <span className="text-xs opacity-40">+ Upload</span>
                                    <input
                                      type="file"
                                      accept="image/*"
                                      className="hidden"
                                      ref={(el) => { fileInputRefs.current[formKey] = el; }}
                                      onChange={(e) => handleImageSelect(formKey, e.target.files?.[0] || null)}
                                    />
                                  </label>
                                )}
                              </div>
                            );
                          })}
                        </div>
                      </div>
                    ))}
                  </div>
                )}

                {/* Generate button */}
                <button
                  onClick={handleGenerate}
                  disabled={!prompt.trim() || !selectedTemplate || status === "generating"}
                  className="btn-bdg-filled mt-6 w-full"
                >
                  {status === "generating" ? (
                    <span className="flex items-center justify-center gap-3">
                      <svg className="animate-spin h-4 w-4" viewBox="0 0 24 24" fill="none">
                        <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
                        <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z" />
                      </svg>
                      {currentTemplate?.slideCount || 24} slides worden gegenereerd...
                    </span>
                  ) : (
                    `Genereer Presentatie (${currentTemplate?.slideCount || 24} slides)${imageCount > 0 ? ` + ${imageCount} afbeelding${imageCount > 1 ? "en" : ""}` : ""}`
                  )}
                </button>

                {/* Status messages */}
                {status === "generating" && (
                  <div className="mt-4 animate-slide-up">
                    <div className="border-l-4 border-[var(--primary-blue)] pl-4 py-3">
                      <p className="text-sm font-semibold">
                        De AI schrijft content voor alle {currentTemplate?.slideCount || 24} slides en genereert de PowerPoint.
                      </p>
                      <p className="text-xs opacity-60 mt-1">Dit duurt ongeveer 15-30 seconden...</p>
                      <div className="mt-2 h-1 bg-[var(--primary-blue)]/10 rounded-full overflow-hidden">
                        <div className="h-full rounded-full animate-pulse-slow w-2/3 bg-[var(--primary-blue)]" />
                      </div>
                    </div>
                  </div>
                )}

                {status === "success" && (
                  <div className="mt-4 animate-slide-up">
                    <div className="border-l-4 border-[var(--accent-orange)] pl-4 py-3">
                      <p className="text-sm font-bold">Presentatie succesvol gegenereerd en gedownload!</p>
                      <p className="text-xs opacity-60 mt-1">
                        {currentTemplate?.slideCount || 24} slides in de exacte BDG template-structuur.
                      </p>
                    </div>
                  </div>
                )}

                {status === "error" && (
                  <div className="mt-4 animate-slide-up">
                    <div className="border-l-4 border-red-400 pl-4 py-3">
                      <p className="text-sm font-bold text-red-600">Er ging iets mis</p>
                      <p className="text-xs text-red-500 mt-1">{error}</p>
                    </div>
                  </div>
                )}
              </div>
            </div>

            {/* Right: Examples + info */}
            <div className="lg:col-span-1">
              <h2 className="text-xs font-bold uppercase tracking-widest mb-4 opacity-60">
                Voorbeelden
              </h2>

              <div className="space-y-3">
                {[
                  "Informatie memorandum voor een nieuwbouw kantoorgebouw in Rotterdam, 8.000m2 verhuurbaar, oplevering Q3 2027",
                  "Presentatie over de herontwikkeling van een voormalig industrieterrein in Utrecht tot mixed-use woonwijk met 200 woningen",
                  "Investment memorandum voor een volledig verhuurd retailcomplex in Eindhoven met 15 winkeleenheden",
                ].map((example, i) => (
                  <button
                    key={i}
                    onClick={() => setPrompt(example)}
                    className="block w-full text-left text-xs bg-white rounded-lg p-4 cursor-pointer
                               transition-all hover:shadow-md leading-relaxed font-semibold opacity-70
                               hover:opacity-100"
                  >
                    {example}
                  </button>
                ))}
              </div>

              {/* Template info */}
              {currentTemplate && (
                <div className="mt-6 border-l-4 border-[var(--primary-blue)] pl-4">
                  <h3 className="font-bold text-sm mb-2">{currentTemplate.name}</h3>
                  <p className="text-xs opacity-60 leading-relaxed">
                    {currentTemplate.description}
                  </p>
                  <p className="text-xs font-bold mt-2 opacity-40">
                    {currentTemplate.slideCount} slides
                  </p>
                </div>
              )}
            </div>
          </div>
        </div>
      </main>

      {/* Footer */}
      <footer className="py-6 px-8 md:px-16">
        <div className="max-w-6xl mx-auto flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="logo-shape-blue" style={{ width: 20, height: 20 }} />
            <span className="text-xs font-bold uppercase tracking-widest opacity-40">
              Boelens de Gruyter
            </span>
          </div>
          <span className="text-xs opacity-30">
            Presentatie Generator
          </span>
        </div>
      </footer>
    </div>
  );
}
