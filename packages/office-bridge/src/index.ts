export {
  buildMinimalPptx,
  type BuildPptxOptions,
  type MinimalSlide,
  type SlideImage,
} from "./minimal-pptx.js";

export async function createDeckBytes(
  slides: import("./minimal-pptx.js").MinimalSlide[],
  options?: import("./minimal-pptx.js").BuildPptxOptions,
): Promise<Uint8Array> {
  const { buildMinimalPptx } = await import("./minimal-pptx.js");
  return buildMinimalPptx(slides, options);
}
