import { chromium } from "@playwright/test";

for (const channel of [undefined, "chrome", "msedge"])
  for (const factor of ["1", "1.25", "1.5", "2"]) {
    const name = `${channel ?? "chromium"} at ${factor}`;
    let browser;
    try {
      browser = await chromium.launch({ channel, args: [`--force-device-scale-factor=${factor}`] });
      const context = await browser.newContext({ viewport: null });
      const page = await context.newPage();
      await page.setContent("<body></body>");
      await page.addScriptTag({ path: "probe/out/probe-entry.js" });
      console.log(name, browser.version(), JSON.stringify(await page.evaluate(() => globalThis.readCanvas())));
      const cdp = await context.newCDPSession(page);
      for (const deviceScaleFactor of [1, 2]) {
        await cdp.send("Emulation.setDeviceMetricsOverride", { width: 1200, height: 900, deviceScaleFactor, mobile: false });
        await page.waitForTimeout(200);
        console.log(`  then ${deviceScaleFactor}`, JSON.stringify(await page.evaluate(() => globalThis.readCanvas())));
      }
    } catch (error) {
      console.log(name, "not run:", String(error).split("\n")[0]);
    }
    await browser?.close();
  }
