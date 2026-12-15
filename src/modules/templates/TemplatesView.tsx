import { useMemo, useState } from "react";
import {
  Badge, Button, Caption1, Card, makeStyles, SearchBox, Tab, TabList, Text, tokens,
} from "@fluentui/react-components";
import { useI18n, type MessageKey } from "../../i18n";
import { ViewLayout } from "../../components/ViewLayout";
import { FeatureNotice } from "../../components/FeatureNotice";
import { TemplateThumbnail } from "./TemplateThumbnail";
import { searchTemplates, TEMPLATE_CATEGORIES, TEMPLATES, type TemplateCategory } from "./catalog";

const useStyles = makeStyles({
  tabs: { marginLeft: "-10px", marginRight: "-10px", flexWrap: "wrap" },
  muted: { color: tokens.colorNeutralForeground3 },
  list: { display: "flex", flexDirection: "column", gap: "10px" },
  card: { display: "grid", gridTemplateColumns: "52px 1fr", columnGap: "12px", padding: "10px" },
  body: { display: "flex", flexDirection: "column", gap: "4px", minWidth: 0 },
  badges: { display: "flex", flexWrap: "wrap", gap: "4px", marginTop: "2px" },
  use: { alignSelf: "flex-start", marginTop: "6px" },
});

const categoryKey = (c: TemplateCategory) => `tpl.cat.${c}` as MessageKey;

export function TemplatesView() {
  const styles = useStyles();
  const { t, locale } = useI18n();
  const [query, setQuery] = useState("");
  const [category, setCategory] = useState<TemplateCategory | "all">("all");
  const results = useMemo(() => searchTemplates(TEMPLATES, query, category), [query, category]);

  return (
    <ViewLayout title={t("nav.templates")}>
      <FeatureNotice kind="stage" stage={6} />
      <SearchBox placeholder={t("tpl.search")} value={query} onChange={(_, d) => setQuery(d.value)} />
      <TabList className={styles.tabs} size="small" selectedValue={category}
        onTabSelect={(_, d) => setCategory(d.value as TemplateCategory | "all")}>
        <Tab value="all">{t("tpl.all")}</Tab>
        {TEMPLATE_CATEGORIES.map((c) => <Tab key={c} value={c}>{t(categoryKey(c))}</Tab>)}
      </TabList>
      <Caption1 className={styles.muted}>{t("tpl.count", { count: results.length })}</Caption1>

      {results.length === 0 ? (
        <Text className={styles.muted}>{t("tpl.empty")}</Text>
      ) : (
        <div className={styles.list}>
          {results.map((tpl) => (
            <Card key={tpl.id} className={styles.card} size="small">
              <TemplateThumbnail layout={tpl.layout} />
              <div className={styles.body}>
                <Text weight="semibold">{tpl.title[locale]}</Text>
                <Caption1 className={styles.muted}>{tpl.description[locale]}</Caption1>
                <div className={styles.badges}>
                  <Badge appearance="tint" color="brand" title={t("tpl.category")}>{t(categoryKey(tpl.category))}</Badge>
                  <Badge appearance="outline" color="informative" title={t("tpl.language")}>
                    {tpl.languages.map((l) => l.toUpperCase()).join(" · ")}
                  </Badge>
                  <Badge appearance="outline" color="informative" title={t("tpl.format")}>{tpl.format}</Badge>
                </div>
                <Button className={styles.use} size="small" appearance="primary" disabled>{t("tpl.use")}</Button>
              </div>
            </Card>
          ))}
        </div>
      )}
    </ViewLayout>
  );
}
