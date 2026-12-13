/**
 * Folio Select primitives injected through DocxEditor's `components` prop, identical to Folio's built-in ones
 * (same @base-ui/react parts, same `folio-default-select-*` classes; Folio does not export its defaults) except
 * that built-in paragraph style names are shown in Polish. Other pickers (font, size, zoom) render as before.
 */
import { cloneElement, isValidElement, type ReactElement, type ReactNode } from 'react';
import { Select } from '@base-ui/react/select';
import type { FolioUIComponents } from '@stll/folio-react';
import { POLISH_STYLE_ITEMS, polishStyleName } from './style-names-pl';

type FolioSelect = FolioUIComponents['Select'];
const cn = (...parts: Array<string | undefined>): string => parts.filter(Boolean).join(' ');

/** The style picker renders `<span style>{name}</span>`; keep the span (its look) and translate its text. */
function translateChildren(value: string, children: ReactNode): ReactNode {
  const byId = polishStyleName(value);
  if (byId) {
    if (isValidElement(children)) return cloneElement(children as ReactElement<{ children?: ReactNode }>, {}, byId);
    return byId;
  }
  if (isValidElement(children)) {
    const inner = (children.props as { children?: ReactNode }).children;
    if (typeof inner === 'string') {
      const byName = polishStyleName(inner);
      if (byName) return cloneElement(children as ReactElement<{ children?: ReactNode }>, {}, byName);
    }
  }
  return children;
}

export const FOLIO_SELECT_PL: FolioSelect = {
  Root: ({ items, value, ...props }) => (
    // Style ids only: a selected id then shows its Polish label in the closed picker; font/size/zoom values never match.
    <Select.Root
      {...props}
      value={value}
      items={items ?? (typeof value === 'string' && Object.hasOwn(POLISH_STYLE_ITEMS, value) ? POLISH_STYLE_ITEMS : undefined)}
    />
  ),
  Trigger: ({ className, children, size, ...props }) => (
    <Select.Trigger className={cn('folio-default-select-trigger', className)} data-size={size} {...props}>
      {children}
      <Select.Icon className="folio-default-select-icon">
        <svg aria-hidden="true" fill="none" height="16" stroke="currentColor" strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" viewBox="0 0 24 24" width="16" xmlns="http://www.w3.org/2000/svg">
          <path d="m7 15 5 5 5-5M7 9l5-5 5 5" />
        </svg>
      </Select.Icon>
    </Select.Trigger>
  ),
  Value: ({ className, ...props }) => <Select.Value className={cn('folio-default-select-value', className)} {...props} />,
  Popup: ({ className, children, ...props }) => (
    <Select.Portal>
      <Select.Positioner align="start" className="folio-default-select-positioner folio-root" side="bottom" sideOffset={4}>
        <Select.Popup className={cn('folio-default-select-popup', className)} {...props}>
          <Select.List>{children}</Select.List>
        </Select.Popup>
      </Select.Positioner>
    </Select.Portal>
  ),
  Item: ({ className, children, value, ...props }) => (
    <Select.Item className={cn('folio-default-select-item', className)} value={value} {...props}>
      <Select.ItemText>{typeof value === 'string' ? translateChildren(value, children) : children}</Select.ItemText>
    </Select.Item>
  ),
};
