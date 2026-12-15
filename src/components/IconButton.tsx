import { forwardRef, type ButtonHTMLAttributes, type ReactNode } from "react";
import { shorthands, makeStyles, mergeClasses } from "@fluentui/react-components";
import { palette } from "../styles/palette";

const useStyles = makeStyles({
  root: {
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    width: "38px",
    height: "38px",
    flexShrink: 0,
    borderRadius: "12px",
    border: `1px solid ${palette.border}`,
    backgroundColor: palette.surface,
    color: palette.text,
    cursor: "pointer",
    boxShadow: "0 1px 2px rgba(16, 24, 40, 0.04)",
    transitionProperty: "background-color, border-color",
    transitionDuration: "120ms",
    ":hover": { backgroundColor: palette.surfaceAlt, ...shorthands.borderColor(palette.borderStrong) },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "2px" },
    ":disabled": { cursor: "not-allowed", opacity: 0.55 },
  },
  active: { backgroundColor: palette.limeSoft, ...shorthands.borderColor(palette.limeLine) },
});

type Props = ButtonHTMLAttributes<HTMLButtonElement> & { icon: ReactNode; active?: boolean };

/** Square outlined icon button used in the header and composer. */
export const IconButton = forwardRef<HTMLButtonElement, Props>(function IconButton(
  { icon, active, className, ...rest }, ref,
) {
  const s = useStyles();
  return (
    <button ref={ref} type="button" className={mergeClasses(s.root, active && s.active, className)} {...rest}>
      {icon}
    </button>
  );
});
