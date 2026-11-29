const fs = require("node:fs/promises");
const path = require("node:path");

async function build() {
  const root = __dirname;
  const output = path.join(root, "dist");
  const apiBase = (process.env.API_BASE_URL || "").replace(/\/$/, "");
  if (apiBase && !apiBase.startsWith("https://")) {
    throw new Error("API_BASE_URL must use HTTPS in production.");
  }
  await fs.rm(output, { recursive: true, force: true });
  await fs.mkdir(output, { recursive: true });
  for (const file of ["index.html", "app.css", "app.js", "icon.svg"]) {
    await fs.copyFile(path.join(root, file), path.join(output, file));
  }
  await fs.writeFile(path.join(output, "config.js"), `window.APP_CONFIG = ${JSON.stringify({ apiBase })};\n`);
  console.log(`Built Telegram Mini App${apiBase ? ` for ${new URL(apiBase).host}` : " (API URL not configured)"}.`);
}

build().catch((error) => { console.error(error); process.exit(1); });
