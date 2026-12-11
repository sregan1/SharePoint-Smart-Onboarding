import { Theme, webDarkTheme, webLightTheme } from '@fluentui/react-components';
import { readableTextOn } from './colorUtils';

export interface IBrandColors {
  primary: string;
  darkAlt: string;
  dark: string;
  darker: string;
  light: string;
  lighter: string;
}

export const DEFAULT_BRAND: IBrandColors = {
  primary: '#0078d4',
  darkAlt: '#106ebe',
  dark: '#005a9e',
  darker: '#004578',
  light: '#c7e0f4',
  lighter: '#deecf9',
};

/** Fluent theme tinted with the site's theme colors; inverted sites start from the dark base. */
export function buildTheme(b: IBrandColors, isInverted: boolean): Theme {
  const fg = isInverted ? b.light : b.primary;
  const fgHover = isInverted ? b.lighter : b.darkAlt;
  const fgPressed = isInverted ? b.lighter : b.dark;
  return {
    ...(isInverted ? webDarkTheme : webLightTheme),
    colorNeutralForegroundOnBrand: readableTextOn(b.primary),
    colorBrandBackground: b.primary,
    colorBrandBackgroundHover: b.darkAlt,
    colorBrandBackgroundPressed: b.dark,
    colorBrandBackgroundSelected: b.darkAlt,
    colorBrandBackgroundStatic: b.primary,
    colorBrandBackground2: isInverted ? b.darker : b.lighter,
    colorBrandBackground2Hover: isInverted ? b.dark : b.light,
    colorBrandBackground2Pressed: isInverted ? b.dark : b.light,
    colorBrandBackground3Static: b.dark,
    colorBrandBackground4Static: b.darker,
    colorCompoundBrandBackground: b.primary,
    colorCompoundBrandBackgroundHover: b.darkAlt,
    colorCompoundBrandBackgroundPressed: b.dark,
    colorBrandForeground1: fg,
    colorBrandForeground2: fgHover,
    colorBrandForeground2Hover: fgPressed,
    colorBrandForeground2Pressed: b.darker,
    colorCompoundBrandForeground1: fg,
    colorCompoundBrandForeground1Hover: fgHover,
    colorCompoundBrandForeground1Pressed: fgPressed,
    colorBrandForegroundLink: fg,
    colorBrandForegroundLinkHover: fgHover,
    colorBrandForegroundLinkPressed: fgPressed,
    colorBrandForegroundLinkSelected: fg,
    colorBrandStroke1: fg,
    colorBrandStroke2: b.light,
    colorBrandStroke2Hover: b.primary,
    colorBrandStroke2Pressed: b.darkAlt,
    colorCompoundBrandStroke: fg,
    colorCompoundBrandStrokeHover: b.darkAlt,
    colorCompoundBrandStrokePressed: b.dark,
  };
}
