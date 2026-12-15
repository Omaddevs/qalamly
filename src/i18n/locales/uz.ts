// Uzbek (Latin) — default interface language. Source of truth for message keys.
export const uz = {
  "app.name": "OfficeAI",
  "app.tagline": "Aqlli ofis yordamchingiz",
  "status.title": "Ulanish holati",
  "status.loading": "Microsoft Word bilan bog'lanmoqda…",
  "status.host": "Ilova",
  "status.platform": "Platforma",
  "status.version": "Versiya",
  "status.wordApi": "Word API",
  "status.notInOffice": "Microsoft Word topilmadi. Plaginni Word ichida oching.",
  "status.connected": "Word bilan ulangan",
  "status.backend": "Server",
  "status.backendNotConfigured": "Ulanmagan (sozlanmagan)",
  "status.backendConfigured": "Sozlangan",
  "status.stageNotice": "Bu dastlabki versiya: modullar keyingi bosqichlarda qo'shiladi.",
  "common.unknown": "Noma'lum",
} as const;

export type MessageKey = keyof typeof uz;
export type Messages = Record<MessageKey, string>;
