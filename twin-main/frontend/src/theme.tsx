// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { useEffect, useState, type CSSProperties, type ReactNode } from 'react';
import { FluentProvider, teamsDarkTheme, teamsLightTheme, type Theme } from '@fluentui/react-components';

const fontFamilyBase =
  "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'Microsoft YaHei', sans-serif";
const fontFamilyMonospace =
  "'SF Mono', 'Cascadia Code', Consolas, 'Liberation Mono', monospace";

// CSS owns the palette; Fluent portals inherit the same live custom properties.
const twinTokens: Partial<Theme> = {
  fontFamilyBase,
  fontFamilyMonospace,
  colorNeutralBackground1: 'var(--bg-elev)',
  colorNeutralBackground2: 'var(--bg-elev2)',
  colorNeutralBackground3: 'var(--bg)',
  colorNeutralBackground1Hover: 'var(--bg-hover)',
  colorNeutralBackground1Pressed: 'var(--bg-pressed)',
  colorNeutralForeground1: 'var(--text)',
  colorNeutralForeground2: 'var(--text-secondary)',
  colorNeutralForeground3: 'var(--text-muted)',
  colorNeutralForegroundDisabled: 'var(--text-disabled)',
  colorNeutralStroke1: 'var(--border-strong)',
  colorNeutralStroke2: 'var(--border)',
  colorNeutralStrokeAccessible: 'var(--border-accessible)',
  colorStrokeFocus2: 'var(--focus)',
  colorNeutralForegroundOnBrand: 'var(--accent-on)',
  colorBrandBackground: 'var(--brand-bg)',
  colorBrandBackgroundHover: 'var(--brand-bg-hover)',
  colorBrandBackgroundPressed: 'var(--brand-bg-pressed)',
  colorBrandBackground2: 'var(--accent-bg)',
  colorBrandForeground1: 'var(--brand-fg)',
  colorBrandForeground2: 'var(--accent-fg)',
  colorBrandForegroundLink: 'var(--accent)',
  colorBrandForegroundLinkHover: 'var(--accent-hover)',
  colorBrandStroke1: 'var(--brand-fg)',
  colorBrandStroke2: 'var(--brand-border)',
  colorCompoundBrandForeground1: 'var(--brand-fg)',
  colorCompoundBrandForeground1Hover: 'var(--accent-hover)',
  colorCompoundBrandForeground1Pressed: 'var(--accent-hover)',
  colorCompoundBrandStroke: 'var(--brand-fg)',
  colorCompoundBrandStrokeHover: 'var(--accent-hover)',
  colorCompoundBrandStrokePressed: 'var(--accent-hover)',
  colorStatusDangerBackground1: 'var(--bad-bg)',
  colorStatusDangerBackground3: 'var(--danger-bg)',
  colorStatusDangerForeground1: 'var(--danger)',
  colorStatusDangerForeground2: 'var(--bad-fg)',
  colorStatusSuccessBackground1: 'var(--ok-bg)',
  colorStatusSuccessForeground2: 'var(--ok-fg)',
  colorStatusWarningBackground1: 'var(--warn-bg)',
  colorStatusWarningForeground1: 'var(--warn)',
  colorStatusWarningForeground2: 'var(--warn-fg)',
};

const themes = {
  dark: { ...teamsDarkTheme, ...twinTokens },
  light: { ...teamsLightTheme, ...twinTokens },
};

const readTheme = () => document.documentElement.dataset.theme === 'light' ? themes.light : themes.dark;

export function TwinFluentProvider({ children, style }: { children: ReactNode; style?: CSSProperties }) {
  const [theme, setTheme] = useState(readTheme);
  useEffect(() => {
    const update = () => setTheme(readTheme());
    window.addEventListener('twin-theme-change', update);
    update();
    return () => window.removeEventListener('twin-theme-change', update);
  }, []);
  return <FluentProvider theme={theme} style={style}>{children}</FluentProvider>;
}
