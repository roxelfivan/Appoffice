import {
  buildComponentPptx,
  type BuildComponentPptxOptions,
  type CompiledSlideInput,
} from "./compiler/build-component-pptx.js";
import {
  buildMinimalPptx,
  type BuildPptxOptions,
  type MinimalSlide,
} from "./minimal-pptx.js";

export type CreateDeckInput = {
  outputPath: string;
  slides: MinimalSlide[];
  components?: CompiledSlideInput[];
  theme?: BuildPptxOptions & BuildComponentPptxOptions;
};

export type CreateDeckResult = {
  outputPath: string;
  engine: "minimal" | "components";
  bytes: Uint8Array;
};

export { buildMinimalPptx, buildComponentPptx, type MinimalSlide, type CompiledSlideInput };

/** Write a themed .pptx via the local OOXML builder. */
export async function createDeck(
  input: CreateDeckInput,
): Promise<CreateDeckResult> {
  const { writeFile, mkdir } = await import("node:fs/promises");
  const path = await import("node:path");
  await mkdir(path.dirname(input.outputPath), { recursive: true });

  if (input.components && input.components.length > 0) {
    const bytes = await buildComponentPptx(input.components, input.theme);
    await writeFile(input.outputPath, bytes);
    return { outputPath: input.outputPath, engine: "components", bytes };
  }

  const bytes = await buildMinimalPptx(input.slides, input.theme);
  await writeFile(input.outputPath, bytes);
  return { outputPath: input.outputPath, engine: "minimal", bytes };
}

export async function validatePptxZip(filePath: string): Promise<boolean> {
  const { readFile } = await import("node:fs/promises");
  const bytes = await readFile(filePath);
  return bytes[0] === 0x50 && bytes[1] === 0x4b;
}
