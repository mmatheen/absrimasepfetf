import { build } from "esbuild";
import { mkdirSync, readFileSync, writeFileSync, copyFileSync } from "fs";
const v = Date.now().toString(36);
mkdirSync("dist", { recursive: true });
await build({ entryPoints: ["src/app.jsx"], bundle: true, minify: true, format: "iife", jsx: "automatic", target: "es2019", outfile: "dist/app.js", define: { "process.env.NODE_ENV": '"production"' }, logLevel: "info" });
copyFileSync("src/styles.css", "dist/app.css");
writeFileSync("dist/index.html", readFileSync("src/index.html", "utf8").replaceAll("__V__", v));
