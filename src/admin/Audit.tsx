// Jurnal: every change made from the panel, newest first.

import { useState } from "react";
import { admin } from "./api";
import { Card, Empty, ErrorBox, PageHead, Pager, RefreshButton, Segmented, Skeleton, useLoad } from "./ui";
import { AuditList } from "./UserPage";

const KINDS = [
  { value: "", label: "Hammasi" },
  { value: "user.plan", label: "Obunalar" },
  { value: "payment.", label: "Toʻlovlar" },
  { value: "donation.", label: "Donatlar" },
  { value: "user.block", label: "Bloklash" },
  { value: "user.", label: "Hisoblar" },
  { value: "settings.", label: "Sozlamalar" },
  { value: "admin.", label: "Kirishlar" },
  { value: "bot.", label: "Bot" },
];

export function Audit() {
  const [page, setPage] = useState(1);
  const [action, setAction] = useState("");
  const log = useLoad(() => admin.audit(page, action), [page, action]);
  const pages = log.data ? Math.max(1, Math.ceil(log.data.total / log.data.limit)) : 1;
  return (
    <div className="ad-page">
      <PageHead title="Jurnal" sub="Admin paneldan qilingan har bir oʻzgarish: kim, qachon, qaysi IP dan">
        <RefreshButton onClick={log.reload} busy={log.busy} />
      </PageHead>
      <Card>
        <div className="ad-filter-row">
          <Segmented value={action} onChange={(v) => { setAction(v); setPage(1); }} options={KINDS} />
        </div>
        {log.error && !log.data ? <ErrorBox error={log.error} onRetry={log.reload} />
          : !log.data ? <Skeleton h={300} />
          : log.data.items.length ? <AuditList items={log.data.items} withUser />
          : <Empty>Hali yozuv yoʻq.</Empty>}
        {log.data && <Pager page={page} pages={pages} total={log.data.total} onPage={setPage} />}
      </Card>
    </div>
  );
}
