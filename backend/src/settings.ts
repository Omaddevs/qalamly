// Settings the admin panel changes at run time, kept in app_settings as JSON. A setting that was
// never saved falls back to the environment (config.ts).

import type { Config } from "./config.js";
import { nowIso, type Db } from "./db.js";

export interface Limits {
  /** AI units a day on the free plan. */
  free: number;
  /** AI units a day on Pro. */
  pro: number;
}

export class AppSettings {
  constructor(private readonly db: Db, private readonly config: Config) {}

  get<T>(key: string): T | null {
    const row = this.db.prepare("SELECT value FROM app_settings WHERE key = ?").get(key) as { value: string } | undefined;
    if (!row) return null;
    try {
      return JSON.parse(row.value) as T;
    } catch {
      return null;
    }
  }

  set(key: string, value: unknown): void {
    this.db.prepare(`
      INSERT INTO app_settings (key, value, updated_at) VALUES (?, ?, ?)
      ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at
    `).run(key, JSON.stringify(value), nowIso());
  }

  /** Daily AI units by plan: the admin's values, else FREE_DAILY_UNITS / PRO_DAILY_UNITS. */
  limits(): Limits {
    const saved = this.get<Partial<Limits>>("limits") ?? {};
    return {
      free: typeof saved.free === "number" ? saved.free : this.config.FREE_DAILY_UNITS,
      pro: typeof saved.pro === "number" ? saved.pro : this.config.PRO_DAILY_UNITS,
    };
  }
}
