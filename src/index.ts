import * as dotenv from "dotenv";
dotenv.config();

import express from "express";
import {
  CloudAdapter,
  ConfigurationBotFrameworkAuthentication,
  ConfigurationBotFrameworkAuthenticationOptions,
} from "botbuilder";
import { TeamsEventBot } from "./bot";
import { tenantStore } from "./store";
import {
  getConversationRef,
  getTeamMembers,
  findMemberByEmail,
  sendPrivateMessage,
  broadcastPrivateMessage,
} from "./proactiveMessaging";

// ═══════════════════════════════════════════════════════════════
// Configuración del Bot Framework
// ═══════════════════════════════════════════════════════════════

const botFrameworkAuth = new ConfigurationBotFrameworkAuthentication({
  MicrosoftAppId: process.env.BOT_ID || "",
  MicrosoftAppPassword: process.env.BOT_PASSWORD || "",
  MicrosoftAppType: "SingleTenant",
  MicrosoftAppTenantId: process.env.BOT_TENANT_ID || "",
} as ConfigurationBotFrameworkAuthenticationOptions);

const adapter = new CloudAdapter(botFrameworkAuth);

// Error handler global
adapter.onTurnError = async (context, error) => {
  console.error(`[Bot] ❌ Error no manejado:`, error);

  // Enviar mensaje de error al usuario
  await context.sendActivity("⚠️ Ocurrió un error procesando el evento. Revisa los logs.");

  // Log del trace de error (visible en Bot Framework Emulator)
  await context.sendTraceActivity(
    "OnTurnError Trace",
    `${error}`,
    "https://www.botframework.com/schemas/error",
    "TurnError"
  );
};

// ═══════════════════════════════════════════════════════════════
// Bot instance
// ═══════════════════════════════════════════════════════════════

const bot = new TeamsEventBot();

// ═══════════════════════════════════════════════════════════════
// Express Server
// ═══════════════════════════════════════════════════════════════

const app = express();
app.use(express.json());

const PORT = process.env.PORT || 3978;

/**
 * POST /api/messages
 * Endpoint principal del Bot Framework.
 * Todas las actividades de Teams llegan aquí.
 */
app.post("/api/messages", async (req, res) => {
  await adapter.process(req, res, (context) => bot.run(context));
});

/**
 * GET /api/health
 * Health check endpoint.
 */
app.get("/api/health", (_req, res) => {
  res.json({
    status: "ok",
    timestamp: new Date().toISOString(),
    lambdaUrl: process.env.LAMBDA_URL || "(no configurada)",
    tenants: tenantStore.list().length,
  });
});

/**
 * GET /api/tenants
 * Lista todos los tenants registrados (solo para debug/admin).
 */
app.get("/api/tenants", (_req, res) => {
  const tenants = tenantStore.list();
  res.json({ count: tenants.length, tenants });
});

/**
 * PUT /api/tenants/:tenantId
 * Configura el customerHost de un tenant via API REST.
 * Body: { "customerHost": "empresa.buk.cl" }
 *
 * Útil para configurar tenants de forma programática
 * sin tener que usar el comando del bot.
 */
app.put("/api/tenants/:tenantId", (req, res) => {
  const { tenantId } = req.params;
  const { customerHost, metadata } = req.body;

  if (!customerHost || typeof customerHost !== "string" || !customerHost.trim()) {
    res.status(400).json({
      error: "El campo 'customerHost' es requerido y debe ser un string no vacío.",
    });
    return;
  }

  tenantStore.set(tenantId, {
    customerHost: customerHost.trim(),
    installedAt: new Date().toISOString(),
    metadata: metadata || {},
  });

  res.json({
    message: `Tenant "${tenantId}" configurado correctamente.`,
    config: tenantStore.get(tenantId),
  });
});

/**
 * DELETE /api/tenants/:tenantId
 * Elimina la configuración de un tenant.
 */
app.delete("/api/tenants/:tenantId", (req, res) => {
  const { tenantId } = req.params;
  const deleted = tenantStore.delete(tenantId);

  if (deleted) {
    res.json({ message: `Tenant "${tenantId}" eliminado.` });
  } else {
    res.status(404).json({ error: `Tenant "${tenantId}" no encontrado.` });
  }
});

// ═══════════════════════════════════════════════════════════════
// Proactive Messaging API
// ═══════════════════════════════════════════════════════════════

const appId = process.env.BOT_ID || "";

/**
 * GET /api/tenants/:tenantId/members
 * Lista los miembros del equipo de un tenant (incluye email).
 */
app.get("/api/tenants/:tenantId/members", async (req, res) => {
  const { tenantId } = req.params;
  const convRef = getConversationRef(tenantId);

  if (!convRef) {
    res.status(404).json({
      error: `No hay conversation reference para el tenant "${tenantId}". ` +
        `El bot debe haber recibido al menos un mensaje de este tenant.`,
    });
    return;
  }

  try {
    const members = await getTeamMembers(adapter, convRef, appId);
    res.json({ count: members.length, members });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

/**
 * POST /api/tenants/:tenantId/notify
 * Envía un mensaje privado a todos los miembros del equipo.
 * Body: { "message": "Hola a todos!" }
 */
app.post("/api/tenants/:tenantId/notify", async (req, res) => {
  const { tenantId } = req.params;
  const { message } = req.body;

  if (!message) {
    res.status(400).json({ error: "El campo 'message' es requerido." });
    return;
  }

  const convRef = getConversationRef(tenantId);
  if (!convRef) {
    res.status(404).json({
      error: `No hay conversation reference para el tenant "${tenantId}". ` +
        `El bot debe haber recibido al menos un mensaje de este tenant.`,
    });
    return;
  }

  try {
    const result = await broadcastPrivateMessage(adapter, convRef, appId, message);
    res.json({
      message: `Broadcast completado.`,
      sent: result.sent,
      failed: result.failed,
      totalMembers: result.members.length,
    });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

/**
 * POST /api/tenants/:tenantId/notify/email
 * Envía un mensaje privado a un usuario por email.
 * Body: { "email": "usuario@empresa.com", "message": "Hola!" }
 */
app.post("/api/tenants/:tenantId/notify/email", async (req, res) => {
  const { tenantId } = req.params;
  const { email, message } = req.body;

  if (!email || !message) {
    res.status(400).json({ error: "Los campos 'email' y 'message' son requeridos." });
    return;
  }

  const convRef = getConversationRef(tenantId);
  if (!convRef) {
    res.status(404).json({
      error: `No hay conversation reference para el tenant "${tenantId}".`,
    });
    return;
  }

  try {
    const member = await findMemberByEmail(adapter, convRef, appId, email);
    if (!member) {
      res.status(404).json({
        error: `No se encontró un miembro con email "${email}" en el equipo.`,
      });
      return;
    }

    const success = await sendPrivateMessage(adapter, convRef, appId, member.id, message);
    if (success) {
      res.json({
        message: `Mensaje enviado a ${member.name} (${email}).`,
        member,
      });
    } else {
      res.status(500).json({
        error: `Error al enviar mensaje a ${member.name} (${email}).`,
      });
    }
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

/**
 * POST /api/tenants/:tenantId/notify/user
 * Envía un mensaje privado a un usuario por su ID de Teams.
 * Body: { "userId": "29:xxxx", "message": "Hola!" }
 */
app.post("/api/tenants/:tenantId/notify/user", async (req, res) => {
  const { tenantId } = req.params;
  const { userId, message } = req.body;

  if (!userId || !message) {
    res.status(400).json({ error: "Los campos 'userId' y 'message' son requeridos." });
    return;
  }

  const convRef = getConversationRef(tenantId);
  if (!convRef) {
    res.status(404).json({
      error: `No hay conversation reference para el tenant "${tenantId}".`,
    });
    return;
  }

  try {
    const success = await sendPrivateMessage(adapter, convRef, appId, userId, message);
    if (success) {
      res.json({ message: `Mensaje enviado al usuario ${userId}.` });
    } else {
      res.status(500).json({ error: `Error al enviar mensaje al usuario ${userId}.` });
    }
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// ═══════════════════════════════════════════════════════════════
// Start server
// ═══════════════════════════════════════════════════════════════

app.listen(PORT, () => {
  console.log(`\n🚀 Teams Event Notifier Bot corriendo en http://localhost:${PORT}`);
  console.log(`   📡 Bot endpoint:  http://localhost:${PORT}/api/messages`);
  console.log(`   ❤️  Health check:  http://localhost:${PORT}/api/health`);
  console.log(`   👥 Tenants API:   http://localhost:${PORT}/api/tenants`);
  console.log(`\n   Tenants registrados: ${tenantStore.list().length}`);
  console.log(`   Lambda URL: ${process.env.LAMBDA_URL || "(no configurada)"}\n`);
});
