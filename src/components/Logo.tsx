import { makeStyles } from "@fluentui/react-components";

const useStyles = makeStyles({
  root: { display: "inline-flex", alignItems: "center", gap: "8px", flexShrink: 0 },
  mark: { display: "block", height: "38px", width: "auto" },
  wordmark: {
    display: "block",
    height: "27px",
    width: "auto",
    marginTop: "-2px",
    "@media (max-width: 400px)": { height: "23px" },
    "@media (max-width: 330px)": { display: "none" },
  },
});

/** Official "qalam ai" logo: pen-nib mark + wordmark (assets in public/assets/brand). */
export function Logo() {
  const s = useStyles();
  return (
    <span className={s.root} role="img" aria-label="qalam ai">
      <img className={s.mark} src="/assets/brand/qalam-mark.png" alt="" width={22} height={38} draggable={false} />
      <img className={s.wordmark} src="/assets/brand/qalam-wordmark.png" alt="" width={81} height={27} draggable={false} />
    </span>
  );
}
