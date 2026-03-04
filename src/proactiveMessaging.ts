import {
  CloudAdapter,
  TurnContext,
  TeamsInfo,
  ConversationReference,
  ConversationParameters,
  TeamsChannelAccount,
  MessageFactory,
  CardFactory,
} from "botbuilder";

/**
 * Referencia de conversación almacenada por tenant.
 * Necesaria para enviar mensajes proactivos.
 */
export interface StoredConversationRef {
  serviceUrl: string;
  conversationId: string;
  channelId: string;
  tenantId: string;
  teamId?: string;
  botId: string;
}

/**
 * Info de un miembro del equipo.
 */
export interface TeamMemberInfo {
  id: string;
  name: string;
  email?: string;
  userPrincipalName?: string;
}

// Almacén de conversation references por tenant
const conversationRefs = new Map<string, StoredConversationRef>();

/**
 * Guarda la referencia de conversación de un tenant.
 * Se llama cada vez que el bot recibe una actividad.
 */
export function saveConversationReference(context: TurnContext): void {
  const tenantId =
    context.activity.channelData?.tenant?.id ||
    context.activity.conversation?.tenantId;

  if (!tenantId) return;

  const ref: StoredConversationRef = {
    serviceUrl: context.activity.serviceUrl,
    conversationId: context.activity.conversation.id,
    channelId: context.activity.channelId,
    tenantId,
    teamId: context.activity.channelData?.team?.id,
    botId: context.activity.recipient.id,
  };

  conversationRefs.set(tenantId, ref);
  console.log(`[Proactive] Conversation ref guardada para tenant "${tenantId}"`);
}

/**
 * Obtiene la referencia de conversación de un tenant.
 */
export function getConversationRef(tenantId: string): StoredConversationRef | undefined {
  return conversationRefs.get(tenantId);
}

/**
 * Obtiene la lista de miembros de un equipo (incluye email).
 */
export async function getTeamMembers(
  adapter: CloudAdapter,
  convRef: StoredConversationRef,
  appId: string
): Promise<TeamMemberInfo[]> {
  let members: TeamMemberInfo[] = [];

  const conversationRef: Partial<ConversationReference> = {
    serviceUrl: convRef.serviceUrl,
    channelId: convRef.channelId,
    conversation: {
      id: convRef.conversationId,
      isGroup: true,
      conversationType: "channel",
      tenantId: convRef.tenantId,
      name: "",
    },
    bot: {
      id: convRef.botId,
      name: "bot",
    },
  };

  await adapter.continueConversationAsync(
    appId,
    conversationRef as ConversationReference,
    async (context: TurnContext) => {
      try {
        // Obtener miembros del equipo (incluye email)
        const teamMembers = await TeamsInfo.getTeamMembers(context);
        members = teamMembers.map((m) => ({
          id: m.id,
          name: m.name || "Sin nombre",
          email: m.email,
          userPrincipalName: m.userPrincipalName,
        }));
      } catch (error) {
        console.error("[Proactive] Error obteniendo miembros:", error);
        // Fallback: intentar con getMembers de la conversación
        try {
          const convMembers = await TeamsInfo.getMembers(context);
          members = convMembers.map((m) => ({
            id: m.id,
            name: m.name || "Sin nombre",
            email: m.email,
            userPrincipalName: m.userPrincipalName,
          }));
        } catch (err2) {
          console.error("[Proactive] Error fallback getMembers:", err2);
        }
      }
    }
  );

  return members;
}

/**
 * Busca un miembro por email en el equipo.
 */
export async function findMemberByEmail(
  adapter: CloudAdapter,
  convRef: StoredConversationRef,
  appId: string,
  email: string
): Promise<TeamMemberInfo | undefined> {
  const members = await getTeamMembers(adapter, convRef, appId);
  const normalizedEmail = email.toLowerCase().trim();

  return members.find(
    (m) =>
      m.email?.toLowerCase() === normalizedEmail ||
      m.userPrincipalName?.toLowerCase() === normalizedEmail
  );
}

/**
 * Envía un mensaje privado (1:1) a un usuario específico.
 */
export async function sendPrivateMessage(
  adapter: CloudAdapter,
  convRef: StoredConversationRef,
  appId: string,
  userId: string,
  message: string
): Promise<boolean> {
  let success = false;

  const conversationRef: Partial<ConversationReference> = {
    serviceUrl: convRef.serviceUrl,
    channelId: convRef.channelId,
    conversation: {
      id: convRef.conversationId,
      isGroup: true,
      conversationType: "channel",
      tenantId: convRef.tenantId,
      name: "",
    },
    bot: {
      id: convRef.botId,
      name: "bot",
    },
  };

  await adapter.continueConversationAsync(
    appId,
    conversationRef as ConversationReference,
    async (turnContext: TurnContext) => {
      try {
        // Crear conversación 1:1 con el usuario
        const convParams: ConversationParameters = {
          isGroup: false,
          channelData: {
            tenant: { id: convRef.tenantId },
          },
          bot: turnContext.activity.recipient,
          members: [{ id: userId, name: "" }],
          activity: undefined as any,
        };

        await (turnContext.adapter as CloudAdapter).createConversationAsync(
          "",
          convRef.channelId,
          convRef.serviceUrl,
          "",
          convParams,
          async (newContext: TurnContext) => {
            await newContext.sendActivity(MessageFactory.text(message));
            success = true;
            console.log(`[Proactive] ✅ Mensaje privado enviado a usuario ${userId}`);
          }
        );
      } catch (error) {
        console.error(`[Proactive] ❌ Error enviando mensaje a ${userId}:`, error);
      }
    }
  );

  return success;
}

/**
 * Envía un mensaje privado a todos los miembros de un equipo.
 */
export async function broadcastPrivateMessage(
  adapter: CloudAdapter,
  convRef: StoredConversationRef,
  appId: string,
  message: string
): Promise<{ sent: number; failed: number; members: TeamMemberInfo[] }> {
  const members = await getTeamMembers(adapter, convRef, appId);
  let sent = 0;
  let failed = 0;

  console.log(`[Proactive] Enviando mensaje a ${members.length} miembros...`);

  for (const member of members) {
    const success = await sendPrivateMessage(adapter, convRef, appId, member.id, message);
    if (success) {
      sent++;
    } else {
      failed++;
    }
  }

  console.log(`[Proactive] Broadcast completado: ${sent} enviados, ${failed} fallidos`);
  return { sent, failed, members };
}
