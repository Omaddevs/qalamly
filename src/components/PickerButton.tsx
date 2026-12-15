import type { ReactNode } from "react";
import { Menu, MenuItemRadio, MenuList, MenuPopover, MenuTrigger } from "@fluentui/react-components";
import { CaretDown } from "@phosphor-icons/react";

export interface PickerItem<T extends string> {
  value: T;
  label: string;
  badge: ReactNode;
}

/** A large two-line button (caption + value with a badge) that opens a single-choice menu. */
export function PickerButton<T extends string>({
  value, items, onChange, caption, ariaLabel,
}: { value: T; items: readonly PickerItem<T>[]; onChange: (v: T) => void; caption: string; ariaLabel: string }) {
  const current = items.find((i) => i.value === value) ?? items[0];
  return (
    <Menu
      checkedValues={{ pick: [value] }}
      onCheckedValueChange={(_, d) => d.checkedItems[0] && onChange(d.checkedItems[0] as T)}
      positioning={{ position: "below", align: "start", offset: 6 }}
    >
      <MenuTrigger disableButtonEnhancement>
        <button type="button" className="tr-lang" aria-label={ariaLabel}>
          {current?.badge}
          <span className="tr-lang-text">
            <span className="tr-lang-cap">{caption}</span>
            <span className="tr-lang-name">{current?.label}</span>
          </span>
          <CaretDown size={13} weight="bold" className="tr-lang-caret" />
        </button>
      </MenuTrigger>
      <MenuPopover className="tr-menu">
        <MenuList>
          {items.map((i) => (
            <MenuItemRadio key={i.value} name="pick" value={i.value} icon={<>{i.badge}</>}>{i.label}</MenuItemRadio>
          ))}
        </MenuList>
      </MenuPopover>
    </Menu>
  );
}
