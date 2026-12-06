/** Shared color/typography tokens for local PPTX themes. */
export type DeckStyleTokens = {
  name: string;
  primary: string;
  secondary: string;
  accent: string;
  background: string;
  surface: string;
  text: string;
  textOnAccent: string;
  muted: string;
  /** Presenton-style structural stroke / hairline. */
  stroke: string;
  accents: string[];
  fontFamily: string;
  tone: "light" | "dark";
};
