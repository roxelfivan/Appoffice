import {
  buildMinimalPptx,
  type BuildPptxOptions,
  type MinimalSlide,
} from "./minimal-pptx.js";
import { isOfficeCliAvailable, runOfficeCli } from "./officecli.js";

export type CreateDeckInput = {
  outputPath: string;
  slides: MinimalSlide[];
  preferOfficeCli?: boolean;
  theme?: BuildPptxOptions;
};

export type CreateDeckResult = {
  outputPath: string;
  engine: "officecli" | "minimal";
  bytes?: Uint8Array;
};

export { isOfficeCliAvailable, runOfficeCli };
export { buildMinimalPptx, type MinimalSlide };

export async function createDeck(
  input: CreateDeckInput,
): Promise<CreateDeckResult> {
  const { writeFile, mkdir } = await import("node:fs/promises");
  const path = await import("node:path");
  await mkdir(path.dirname(input.outputPath), { recursive: true });

  if (input.preferOfficeCli) {
    const available = await isOfficeCliAvailable();
    if (available) {
      const create = await runOfficeCli(["create", input.outputPath]);
      if (!create.ok) {
        throw new Error(
          `officecli create failed: ${create.stderr || create.stdout}`,
        );
      }
      for (const slide of input.slides) {
        const addSlide = await runOfficeCli([
          "add",
          input.outputPath,
          "/",
          "--type",
          "slide",
          "--prop",
          `title=${slide.title}`,
        ]);
        if (!addSlide.ok) {
          throw new Error(
            `officecli add slide failed: ${addSlide.stderr || addSlide.stdout}`,
          );
        }
      }
      return { outputPath: input.outputPath, engine: "officecli" };
    }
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
