/* Optional development check. Pass a Playwright module path as the first argument. */
const { chromium } = require(process.argv[2] || "playwright");
const { spawn } = require("node:child_process");
const path = require("node:path");
const fs = require("node:fs");
const assert = require("node:assert/strict");
const root = path.resolve(__dirname, "..");
const output = path.join(root, "build", "ui-qa");
fs.mkdirSync(output, { recursive: true });

async function main() {
  const server = spawn(
    path.join(root, ".venv", "Scripts", "python.exe"),
    ["-u", "-m", "docxfix", "ui", "--no-browser", "--port", "0"],
    { cwd: root, windowsHide: true, stdio: ["ignore", "pipe", "pipe"] },
  );
  let browser, base, page;
  const errors = [];
  try {
    base = await new Promise((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new Error("Local test server did not become ready")),
        15000,
      );
      let logs = "";
      server.stdout.on("data", (chunk) => {
        logs += chunk.toString();
        const match = logs.match(/http:\/\/127\.0\.0\.1:\d+\//);
        if (match) {
          clearTimeout(timer);
          resolve(match[0]);
        }
      });
      server.on("error", reject);
      server.on("exit", (code) => {
        clearTimeout(timer);
        if (!base) reject(new Error(`Server exited: ${code}`));
      });
    });
    browser = await chromium.launch({
      headless: true,
      channel: process.argv[3] || undefined,
    });
    page = await browser.newPage({
      viewport: { width: 1440, height: 1050 },
      acceptDownloads: true,
    });
    page.on("pageerror", (error) => errors.push(error.message));
    page.on("console", (message) => {
      if (message.type() === "error") errors.push(message.text());
    });
    page.on("request", (request) => {
      if (!request.url().startsWith(base) && !request.url().startsWith("data:"))
        errors.push(`Unexpected network request: ${request.url()}`);
    });
    await page.goto(base);
    await page.screenshot({
      path: path.join(output, "welcome.png"),
      fullPage: true,
    });
    await page
      .locator("#file")
      .setInputFiles(path.join(root, "build", "office-qa", "original.docx"));
    await page.locator("#workspace").waitFor({ state: "visible" });
    await page.locator("#paragraph-1").click();
    await page.locator("#preview").click();
    await page.locator("#previewDialog").waitFor({ state: "visible" });
    assert.equal(await page.locator("#apply").isDisabled(), true);
    await page.locator("#cancelPreview").click();
    await page.locator("#counter").selectOption("link");
    for (const id of ["level", "marker", "promote", "demote", "useCustom"])
      assert.equal(await page.locator(`#${id}`).isDisabled(), true);
    await page.locator("#counter").selectOption("restart");
    assert.equal(await page.locator("#useCustom").isDisabled(), false);
    await page.locator("#level").selectOption("4");
    await page.locator("#marker").selectOption({ label: "a." });
    await page.locator("#counter").selectOption("restart");
    await page.locator("#preview").click();
    await page.locator("#previewDialog").waitFor({ state: "visible" });
    assert.match(await page.locator("#changes").innerText(), /a\./);
    await page.locator("#apply").click();
    assert.match(await page.locator("#paragraph-1").innerText(), /a\./);
    await page.locator("#undo").click();
    await page.waitForFunction(() =>
      document.querySelector("#paragraph-1").textContent.includes("（一）"),
    );
    await page.locator("#redo").click();
    await page.waitForFunction(() =>
      document.querySelector("#paragraph-1").textContent.includes("a."),
    );
    await page.locator("#target").selectOption("moda");
    await page.waitForFunction(
      () => !document.querySelector("#check").disabled,
    );
    await page.locator("#language").click();
    assert.equal(
      await page.locator("#marker option").first().innerText(),
      "Keep current markers",
    );
    assert.match(await page.locator("#preview").innerText(), /Preview/);
    await page.screenshot({
      path: path.join(output, "editor-en.png"),
      fullPage: true,
    });
    await page.locator("#clearSelection").click();
    await page.locator("#paragraph-1").click();
    await page.locator("#paragraph-2").click();
    await page.locator("#level").selectOption("3");
    await page.locator("details.custom").first().locator("summary").click();
    await page.locator("#customFormat").selectOption("decimal");
    await page.locator("#customTemplate").fill("Exhibit {n}:");
    await page.locator("#useCustom").click();
    await page.locator("#counter").selectOption("start");
    await page.locator("#start").fill("9");
    await page.locator("#preview").click();
    await page.locator("#previewDialog").waitFor({ state: "visible" });
    assert.match(await page.locator("#changes").innerText(), /Exhibit 10:/);
    await page.locator("#apply").click();
    const downloaded = page.waitForEvent("download");
    await page.locator("#save").click();
    const download = await downloaded;
    assert.match(download.suggestedFilename(), /-fixed\.docx$/);
    await download.saveAs(path.join(output, "downloaded.docx"));
    await page.waitForFunction(() =>
      document.querySelector("#status").textContent.includes("ready"),
    );
    await page
      .locator("#file")
      .setInputFiles(path.join(root, "build", "office-qa", "original.odt"));
    await page.waitForFunction(
      () => document.querySelector("#kind").textContent === "ODT",
    );
    await page.locator("#paragraph-1").click();
    await page.locator("#level").selectOption("4");
    await page.locator("#marker").selectOption({ label: "a." });
    await page.locator("#counter").selectOption("restart");
    await page.locator("details.custom").nth(1).locator("summary").click();
    await page.locator("#latinFont").fill("Times New Roman");
    await page.locator("#paragraphLanguage").selectOption("zh-TW");
    await page.locator("#preview").click();
    await page.locator("#previewDialog").waitFor({ state: "visible" });
    assert.match(await page.locator("#changes").innerText(), /zh-TW/);
    await page.locator("#apply").click();
    const odtDownload = page.waitForEvent("download");
    await page.locator("#save").click();
    await (await odtDownload).saveAs(path.join(output, "downloaded.odt"));
    await page.waitForFunction(() =>
      document.querySelector("#status").textContent.includes("ready"),
    );
    await page.locator("#language").click();
    assert.equal(
      await page.locator("#marker option").first().innerText(),
      "保持目前標號",
    );
    assert.match(await page.locator("#status").innerText(), /已備妥/);
    await page.screenshot({
      path: path.join(output, "editor-zh.png"),
      fullPage: true,
    });
    await page.setViewportSize({ width: 390, height: 844 });
    await page.screenshot({
      path: path.join(output, "editor-mobile.png"),
      fullPage: true,
    });
    const overflow = await page.evaluate(
      () => document.documentElement.scrollWidth > window.innerWidth,
    );
    assert.equal(overflow, false, "Mobile page must not overflow horizontally");
    assert.deepEqual(
      errors,
      [],
      "Browser must have no script, CSP or external-request errors",
    );
    fs.writeFileSync(
      path.join(output, "results.json"),
      JSON.stringify(
        {
          passed: true,
          checks: [
            "offline resources",
            "DOCX selection and independent level/marker",
            "preview",
            "undo/redo",
            "custom 9->10 sequence",
            "both format downloads",
            "MODA destination",
            "English/Traditional Chinese",
            "mobile no horizontal overflow",
            "no browser errors",
          ],
        },
        null,
        2,
      ),
    );
    console.log(
      "UI checks passed (DOCX, ODT, preview, undo/redo, custom markers, bilingual, mobile).",
    );
  } catch (error) {
    if (page) {
      await page.screenshot({
        path: path.join(output, "failure.png"),
        fullPage: true,
      });
      fs.writeFileSync(
        path.join(output, "failure.txt"),
        (await page.locator("body").innerText()) +
          "\n" +
          JSON.stringify(errors),
      );
    }
    throw error;
  } finally {
    if (browser) await browser.close();
    if (base)
      await fetch(new URL("api/shutdown", base), {
        method: "POST",
        body: "{}",
      });
    await new Promise((resolve) => {
      if (server.exitCode !== null) resolve();
      else server.once("exit", resolve);
    });
  }
}
main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
