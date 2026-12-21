import { readFile, readdir } from "node:fs/promises";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { DefaultSettings, TaskUtils } from "@microsoft/powerquery-parser";

const repositoryRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const powerQueryDirectory = join(repositoryRoot, "power-query");
const manifestPath = join(powerQueryDirectory, "manifest.json");
const negativeFixturePath = join(repositoryRoot, "tests", "m-parser", "negative_reserved_parameter.m");
const positiveFixturePath = join(repositoryRoot, "tests", "m-parser", "positive_reserved_parameter.m");

function formatParserError(error) {
    const token = error?.innerError?.foundToken?.token;
    const position = token?.positionStart;
    const location = position
        ? `line ${position.lineNumber + 1}, column ${position.lineCodeUnit + 1}, code unit ${position.codeUnit}`
        : "location unavailable";
    const message = error?.message ?? error?.innerError?.message ?? String(error);
    return `${message} (${location})`;
}

async function parseText(filePath) {
    const text = await readFile(filePath, "utf8");
    return TaskUtils.tryLexParse(DefaultSettings, text);
}

async function parseExpectedSuccess(filePath) {
    const result = await parseText(filePath);
    if (!TaskUtils.isOk(result)) {
        throw new Error(`${relative(repositoryRoot, filePath)}: ${formatParserError(result.error)}`);
    }
    console.log(`PASS ${relative(repositoryRoot, filePath)}`);
}

async function parseNegativeRegression(filePath) {
    const result = await parseText(filePath);
    if (TaskUtils.isOk(result)) {
        throw new Error(`${relative(repositoryRoot, filePath)} unexpectedly parsed successfully`);
    }

    const token = result.error?.innerError?.foundToken?.token;
    const expectedTokenKind = result.error?.innerError?.expectedTokenKind;
    if (token?.data !== "error" || token?.kind !== "KeywordError" || expectedTokenKind !== "Identifier") {
        throw new Error(`${relative(repositoryRoot, filePath)} failed for an unexpected reason: ${formatParserError(result.error)}`);
    }

    console.log(`PASS ${relative(repositoryRoot, filePath)}: parser rejected reserved parameter at ${formatParserError(result.error)}`);
}

const manifest = JSON.parse(await readFile(manifestPath, "utf8"));
const manifestFiles = manifest.query_order.map((entry) => entry.file).sort();
const directoryFiles = (await readdir(powerQueryDirectory))
    .filter((file) => file.endsWith(".m"))
    .sort();

if (JSON.stringify(manifestFiles) !== JSON.stringify(directoryFiles)) {
    throw new Error(`Manifest M coverage mismatch. Manifest: ${manifestFiles.join(", ")}; directory: ${directoryFiles.join(", ")}`);
}

for (const file of manifestFiles) {
    await parseExpectedSuccess(join(powerQueryDirectory, file));
}

await parseNegativeRegression(negativeFixturePath);
await parseExpectedSuccess(positiveFixturePath);
console.log(`M parser: PASS (${manifestFiles.length} production files; manifest coverage exact)`);
