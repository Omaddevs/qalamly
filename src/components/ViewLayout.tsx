import type { ReactNode } from "react";
import { makeStyles, Text, tokens } from "@fluentui/react-components";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "14px", padding: "14px 16px 20px" },
  title: { color: tokens.colorNeutralForeground1 },
});

export function ViewLayout({ title, children }: { title: string; children: ReactNode }) {
  const styles = useStyles();
  return (
    <section className={styles.root} aria-label={title}>
      <Text as="h2" size={500} weight="semibold" className={styles.title} style={{ margin: 0 }}>
        {title}
      </Text>
      {children}
    </section>
  );
}
