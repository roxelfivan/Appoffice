export {
  buildMinimalPptx,
  type BuildPptxOptions,
  type MinimalSlide,
  type SlideImage,
} from "./minimal-pptx.js";
export {
  buildComponentPptx,
  type BuildComponentPptxOptions,
  type CompiledSlideImage,
  type CompiledSlideInput,
} from "./compiler/build-component-pptx.js";
export {
  bakeThemeColors,
  buildPptxFromReference,
  resolvePrototypeIndices,
  mapReferenceIndex,
  estimateShapeCapacity,
  fillSlideXml,
  fitTextToCapacity,
  parseThemeSchemeColors,
  type ReferenceFillSlide,
  type TextFitSlot,
} from "./reference-pptx.js";
export {
  brandSchemeColors,
  buildPptxFromGalleryPicks,
  looksLikeCompleteZip,
  recolorSlideToBrand,
  type BuildFromGalleryOptions,
  type GalleryBytesLoader,
} from "./gallery-pptx.js";
