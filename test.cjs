const { chromium } = require("playwright-core"),
  assert = require("node:assert/strict");
(async () => {
  const browser = await chromium.launch({ channel: "chrome" });
  try {
    const page = await browser.newPage();
    page.setDefaultTimeout(4000);
    const errors = [];
    page.on("pageerror", (e) => {
      console.log(e);
      errors.push(e.message);
    });
    page.on("dialog", (d) => d.accept());
    await page.goto("file://" + process.cwd() + "/dist/Sheets.html");
    const press = (k) => page.keyboard.press(k);
    const enter = async (s) => {
      await page.keyboard.type(s);
      await press("Enter");
    };
    await enter("7");
    await enter("9");
    await enter("=SUM(A1:A2)");
    const read = () => page.locator('[data-x="0"][data-y="2"]').textContent();
    assert.equal(await read(), "16");
    await page.locator('[data-x="0"][data-y="0"]').dblclick();
    assert.equal(await page.isVisible("#edit"), true);
    await press("ControlOrMeta+a");
    await enter("3");
    assert.equal(await read(), "12");
    await page.click("#undo");
    assert.equal(await read(), "16");
    assert.equal(
      await page.evaluate(() => shiftFormula("=A1+$B$2+C$4", 1, 2)),
      "=B3+$B$2+D$4",
    );
    await page.click("#example");
    await page.screenshot({ path: "build/page.png" });
    const total = () => page.locator('[data-x="3"][data-y="5"]').textContent();
    assert.equal(await total(), "$565.00");
    await page.click("#add");
    await enter("second");
    async function download(id) {
      const wait = page.waitForEvent("download");
      await page.click("#" + id);
      const dl = await wait;
      const path = "build/" + dl.suggestedFilename();
      await dl.saveAs(path);
      return path;
    }
    const file = await download("save");
    await page.click("#newBook");
    await page.setInputFiles("#file", file);
    await page.waitForSelector(".tab:nth-of-type(5)");
    assert.equal(await total(), "$565.00");
    const csv = await download("csv");
    await page.setInputFiles("#file", csv);
    await page.waitForFunction(
      () => document.querySelectorAll(".tab").length === 1,
    );
    assert.equal(Number(await total()), 565);
    await page.reload();
    assert.equal(Number(await total()), 565);
    assert.deepEqual(errors, []);
    console.log("Editor, XLSX, CSV, draft passed");
  } finally {
    await browser.close();
  }
})().catch((e) => {
  console.error(e);
  process.exitCode = 1;
});
