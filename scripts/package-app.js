/**
 * Script para generar el paquete .zip de la app de Teams.
 *
 * Uso:
 *   BOT_ID=tu-bot-id npm run package
 *
 * Genera: appPackage/teams-event-notifier.zip
 */

const fs = require("fs");
const path = require("path");
const { execSync } = require("child_process");

// Leer BOT_ID del env o del .env file
let botId = process.env.BOT_ID;

if (!botId) {
  try {
    const envFile = fs.readFileSync(path.join(__dirname, "..", ".env"), "utf-8");
    const match = envFile.match(/BOT_ID=(.+)/);
    if (match) botId = match[1].trim();
  } catch (e) {
    // ignore
  }
}

if (!botId) {
  console.error("❌ BOT_ID no encontrado. Configúralo en .env o pásalo como variable de entorno:");
  console.error("   BOT_ID=tu-bot-id npm run package");
  process.exit(1);
}

console.log(`📦 Empaquetando app con BOT_ID: ${botId}\n`);

const appPackageDir = path.join(__dirname, "..", "appPackage");
const outputDir = appPackageDir;
const tempDir = path.join(appPackageDir, "_temp");

// Crear directorio temporal
if (fs.existsSync(tempDir)) {
  fs.rmSync(tempDir, { recursive: true });
}
fs.mkdirSync(tempDir, { recursive: true });

// 1. Procesar manifest.json — reemplazar {{BOT_ID}}
const manifestPath = path.join(appPackageDir, "manifest.json");
let manifest = fs.readFileSync(manifestPath, "utf-8");
manifest = manifest.replace(/\{\{BOT_ID\}\}/g, botId);
fs.writeFileSync(path.join(tempDir, "manifest.json"), manifest);
console.log("   ✅ manifest.json procesado");

// 2. Generar iconos placeholder si no existen
const colorIconPath = path.join(appPackageDir, "color.png");
const outlineIconPath = path.join(appPackageDir, "outline.png");

if (!fs.existsSync(colorIconPath)) {
  // Crear un PNG mínimo de 192x192 (color icon)
  createPlaceholderPng(colorIconPath, "color");
  console.log("   ✅ color.png generado (placeholder)");
}
fs.copyFileSync(
  fs.existsSync(colorIconPath) ? colorIconPath : path.join(tempDir, "color.png"),
  path.join(tempDir, "color.png")
);

if (!fs.existsSync(outlineIconPath)) {
  // Crear un PNG mínimo de 32x32 (outline icon)
  createPlaceholderPng(outlineIconPath, "outline");
  console.log("   ✅ outline.png generado (placeholder)");
}
fs.copyFileSync(
  fs.existsSync(outlineIconPath) ? outlineIconPath : path.join(tempDir, "outline.png"),
  path.join(tempDir, "outline.png")
);

// 3. Crear el .zip
const zipPath = path.join(outputDir, "teams-event-notifier.zip");
if (fs.existsSync(zipPath)) {
  fs.unlinkSync(zipPath);
}

try {
  execSync(`cd "${tempDir}" && zip -r "${zipPath}" manifest.json color.png outline.png`, {
    stdio: "inherit",
  });
  console.log(`\n🎉 Paquete creado: appPackage/teams-event-notifier.zip`);
} catch (e) {
  console.error("❌ Error al crear el .zip. Asegúrate de tener 'zip' instalado.");
  process.exit(1);
}

// Limpiar temp
fs.rmSync(tempDir, { recursive: true });

/**
 * Crea un PNG placeholder mínimo válido.
 * Son iconos de 1x1 pixel, Teams los acepta para desarrollo.
 * Para producción, reemplázalos por iconos reales.
 */
function createPlaceholderPng(filePath, type) {
  // PNG mínimo 1x1 pixel (transparente)
  // En producción, reemplazar con iconos reales:
  //   color.png: 192x192px
  //   outline.png: 32x32px (transparente con contorno)
  const pngHeader = Buffer.from([
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, // PNG signature
    0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52, // IHDR chunk
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, // 1x1
    0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4, // 8-bit RGBA
    0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, // IDAT chunk
    0x54, 0x78, 0x9c, 0x62, 0x00, 0x00, 0x00, 0x02,
    0x00, 0x01, 0xe5, 0x27, 0xde, 0xfc, 0x00, 0x00,
    0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, // IEND chunk
    0x60, 0x82,
  ]);
  fs.writeFileSync(filePath, pngHeader);
}
