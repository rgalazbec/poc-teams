import {
  TeamsActivityHandler,
  TurnContext,
  MessageFactory,
  TeamsInfo,
  ChannelInfo,
  TeamInfo,
  TeamsChannelAccount,
  InvokeResponse,
  StatusCodes,
  AdaptiveCardInvokeResponse,
  AdaptiveCardInvokeValue,
} from "botbuilder";
import { tenantStore, TenantConfig } from "./store";
import { notifyLambda, TeamsEventPayload } from "./notifier";
import {
  createWelcomeCard,
  createConfigCard,
  createConfigSuccessCard,
  createStatusCard,
} from "./adaptiveCards";
import { saveConversationReference } from "./proactiveMessaging";

/**
 * TeamsEventBot: Bot que captura eventos de Microsoft Teams
 * y los reenvía a un AWS Lambda (URL única) con el customerHost
 * del tenant como parámetro en cada request.
 *
 * Al instalar la app, se muestra una Adaptive Card para que el
 * usuario ingrese su customerHost (ej: "empresa.buk.cl").
 *
 * Eventos soportados:
 * - Mensajes (onMessage)
 * - Miembros añadidos/eliminados
 * - Canal creado/eliminado/renombrado
 * - Equipo renombrado/eliminado
 * - Reacciones añadidas/eliminadas
 * - Instalación/desinstalación de la app
 *
 * Comandos del bot:
 * - "configurar"        → Muestra formulario para ingresar customerHost
 * - "configurar <valor>" → Guarda el customerHost directamente
 * - "estado"            → Muestra la configuración actual del tenant
 * - "ayuda"             → Lista de comandos disponibles
 */
export class TeamsEventBot extends TeamsActivityHandler {
  constructor() {
    super();

    // ─── Guardar conversation ref en cada actividad ─────────
    this.onTurn(async (context: TurnContext, next) => {
      saveConversationReference(context);
      await next();
    });

    // ─── Mensajes ─────────────────────────────────────────────
    this.onMessage(async (context: TurnContext, next) => {
      const tenantId = this.getTenantId(context);

      // ── Adaptive Card Submit (Action.Submit llega como message con value) ──
      const cardAction = context.activity.value;
      if (cardAction && cardAction.action) {
        await this.handleCardSubmit(context, tenantId, cardAction);
        await next();
        return;
      }

      // Remover la mención del bot del texto (Teams agrega <at>BotName</at>)
      const text = this.removeBotMention(context);

      // Procesar comandos del bot
      if (text.startsWith("configurar")) {
        await this.handleConfigureCommand(context, tenantId);
      } else if (text === "estado" || text === "status") {
        await this.handleStatusCommand(context, tenantId);
      } else if (text === "ayuda" || text === "help") {
        await this.handleHelpCommand(context);
      } else {
        // Evento normal de mensaje → notificar al Lambda
        await this.forwardEvent(context, tenantId, "message", {
          text: context.activity.text,
          from: {
            id: context.activity.from.id,
            name: context.activity.from.name,
          },
          conversation: {
            id: context.activity.conversation.id,
            name: (context.activity.conversation as any).name,
          },
          channelId: context.activity.channelData?.channel?.id,
          teamId: context.activity.channelData?.team?.id,
        });
      }

      await next();
    });

    // ─── Miembros añadidos ────────────────────────────────────
    this.onTeamsMembersAddedEvent(
      async (
        membersAdded: TeamsChannelAccount[],
        teamInfo: TeamInfo,
        context: TurnContext,
        next
      ) => {
        const tenantId = this.getTenantId(context);

        for (const member of membersAdded) {
          // Si el bot fue añadido → enviar Adaptive Card de bienvenida
          if (member.id === context.activity.recipient.id) {
            const welcomeCard = createWelcomeCard();
            await context.sendActivity({
              attachments: [welcomeCard],
            });
          } else {
            // Un usuario fue añadido al equipo
            await this.forwardEvent(context, tenantId, "memberAdded", {
              member: { id: member.id, name: member.name },
              team: { id: teamInfo?.id, name: teamInfo?.name },
            });
          }
        }

        await next();
      }
    );

    // ─── Miembros eliminados ──────────────────────────────────
    this.onTeamsMembersRemovedEvent(
      async (
        membersRemoved: TeamsChannelAccount[],
        teamInfo: TeamInfo,
        context: TurnContext,
        next
      ) => {
        const tenantId = this.getTenantId(context);

        for (const member of membersRemoved) {
          await this.forwardEvent(context, tenantId, "memberRemoved", {
            member: { id: member.id, name: member.name },
            team: { id: teamInfo?.id, name: teamInfo?.name },
          });
        }

        await next();
      }
    );

    // ─── Canal creado ─────────────────────────────────────────
    this.onTeamsChannelCreatedEvent(
      async (
        channelInfo: ChannelInfo,
        teamInfo: TeamInfo,
        context: TurnContext,
        next
      ) => {
        const tenantId = this.getTenantId(context);
        await this.forwardEvent(context, tenantId, "channelCreated", {
          channel: { id: channelInfo.id, name: channelInfo.name },
          team: { id: teamInfo?.id, name: teamInfo?.name },
        });
        await next();
      }
    );

    // ─── Canal eliminado ──────────────────────────────────────
    this.onTeamsChannelDeletedEvent(
      async (
        channelInfo: ChannelInfo,
        teamInfo: TeamInfo,
        context: TurnContext,
        next
      ) => {
        const tenantId = this.getTenantId(context);
        await this.forwardEvent(context, tenantId, "channelDeleted", {
          channel: { id: channelInfo.id, name: channelInfo.name },
          team: { id: teamInfo?.id, name: teamInfo?.name },
        });
        await next();
      }
    );

    // ─── Canal renombrado ─────────────────────────────────────
    this.onTeamsChannelRenamedEvent(
      async (
        channelInfo: ChannelInfo,
        teamInfo: TeamInfo,
        context: TurnContext,
        next
      ) => {
        const tenantId = this.getTenantId(context);
        await this.forwardEvent(context, tenantId, "channelRenamed", {
          channel: { id: channelInfo.id, name: channelInfo.name },
          team: { id: teamInfo?.id, name: teamInfo?.name },
        });
        await next();
      }
    );

    // ─── Equipo renombrado ────────────────────────────────────
    this.onTeamsTeamRenamedEvent(
      async (teamInfo: TeamInfo, context: TurnContext, next) => {
        const tenantId = this.getTenantId(context);
        await this.forwardEvent(context, tenantId, "teamRenamed", {
          team: { id: teamInfo?.id, name: teamInfo?.name },
        });
        await next();
      }
    );

    // ─── Equipo eliminado ─────────────────────────────────────
    this.onTeamsTeamDeletedEvent(
      async (teamInfo: TeamInfo, context: TurnContext, next) => {
        const tenantId = this.getTenantId(context);
        await this.forwardEvent(context, tenantId, "teamDeleted", {
          team: { id: teamInfo?.id, name: teamInfo?.name },
        });
        tenantStore.delete(tenantId);
        await next();
      }
    );

    // ─── Reacción añadida ─────────────────────────────────────
    this.onReactionsAdded(async (context: TurnContext, next) => {
      const tenantId = this.getTenantId(context);
      const reactions = context.activity.reactionsAdded || [];

      for (const reaction of reactions) {
        await this.forwardEvent(context, tenantId, "reactionAdded", {
          reaction: reaction.type,
          from: {
            id: context.activity.from.id,
            name: context.activity.from.name,
          },
          messageId: context.activity.replyToId,
        });
      }

      await next();
    });

    // ─── Reacción eliminada ───────────────────────────────────
    this.onReactionsRemoved(async (context: TurnContext, next) => {
      const tenantId = this.getTenantId(context);
      const reactions = context.activity.reactionsRemoved || [];

      for (const reaction of reactions) {
        await this.forwardEvent(context, tenantId, "reactionRemoved", {
          reaction: reaction.type,
          from: {
            id: context.activity.from.id,
            name: context.activity.from.name,
          },
          messageId: context.activity.replyToId,
        });
      }

      await next();
    });

    // ─── App instalada ────────────────────────────────────────
    this.onInstallationUpdate(async (context: TurnContext, next) => {
      const tenantId = this.getTenantId(context);
      const action = context.activity.action;

      if (action === "add") {
        // Enviar Adaptive Card de bienvenida con formulario
        const welcomeCard = createWelcomeCard();
        await context.sendActivity({
          attachments: [welcomeCard],
        });

        await this.forwardEvent(context, tenantId, "appInstalled", {
          installedBy: {
            id: context.activity.from.id,
            name: context.activity.from.name,
          },
        });
      } else if (action === "remove") {
        await this.forwardEvent(context, tenantId, "appUninstalled", {
          removedBy: {
            id: context.activity.from.id,
            name: context.activity.from.name,
          },
        });
        tenantStore.delete(tenantId);
      }

      await next();
    });
  }

  // ═══════════════════════════════════════════════════════════
  // Card Submit Handler (Action.Submit llega como message)
  // ═══════════════════════════════════════════════════════════

  /**
   * Maneja los submits de las Adaptive Cards que llegan como mensajes.
   * En Teams, Action.Submit envía los datos en activity.value.
   */
  private async handleCardSubmit(
    context: TurnContext,
    tenantId: string,
    cardData: any
  ): Promise<void> {
    const action = cardData.action as string;
    console.log(`[Bot] Card submit: action="${action}", tenant="${tenantId}", data=`, cardData);

    switch (action) {
      case "configureCustomerHost": {
        const customerHost = (cardData.customerHost as string || "").trim();

        if (!customerHost) {
          const configCard = createConfigCard();
          await context.sendActivity({ attachments: [configCard] });
          return;
        }

        const config: TenantConfig = {
          customerHost,
          installedAt: new Date().toISOString(),
          metadata: {
            configuredBy: context.activity.from.name,
            configuredById: context.activity.from.id,
          },
        };
        tenantStore.set(tenantId, config);

        console.log(`[Bot] ✅ Tenant "${tenantId}" configurado con customerHost: "${customerHost}"`);

        const successCard = createConfigSuccessCard(
          tenantId,
          customerHost,
          context.activity.from.name
        );
        await context.sendActivity({ attachments: [successCard] });
        return;
      }

      case "showConfigForm": {
        const currentHost = tenantStore.getCustomerHost(tenantId);
        const configCard = createConfigCard(currentHost);
        await context.sendActivity({ attachments: [configCard] });
        return;
      }

      default:
        await context.sendActivity(
          MessageFactory.text(`⚠️ Acción desconocida: ${action}`)
        );
    }
  }

  // ═══════════════════════════════════════════════════════════
  // Adaptive Card Invoke Handler (backup)
  // ═══════════════════════════════════════════════════════════

  /**
   * Maneja invokes de Adaptive Cards (Action.Execute).
   * Backup por si algún cliente envía como invoke en vez de message.
   */
  protected async onAdaptiveCardInvoke(
    context: TurnContext,
    invokeValue: AdaptiveCardInvokeValue
  ): Promise<AdaptiveCardInvokeResponse> {
    const tenantId = this.getTenantId(context);
    const action = invokeValue.action?.data?.action as string;

    console.log(`[Bot] Adaptive Card invoke: action="${action}", tenant="${tenantId}"`);

    switch (action) {
      case "configureCustomerHost": {
        const customerHost = (invokeValue.action?.data?.customerHost as string || "").trim();

        if (!customerHost) {
          // Reenviar el formulario si no se ingresó nada
          return {
            statusCode: StatusCodes.OK,
            type: "application/vnd.microsoft.card.adaptive",
            value: createConfigCard().content,
          };
        }

        // Guardar la configuración del tenant
        const config: TenantConfig = {
          customerHost,
          installedAt: new Date().toISOString(),
          metadata: {
            configuredBy: context.activity.from.name,
            configuredById: context.activity.from.id,
          },
        };
        tenantStore.set(tenantId, config);

        console.log(`[Bot] ✅ Tenant "${tenantId}" configurado con customerHost: "${customerHost}"`);

        // Responder reemplazando la card con la confirmación
        const successCard = createConfigSuccessCard(
          tenantId,
          customerHost,
          context.activity.from.name
        );

        return {
          statusCode: StatusCodes.OK,
          type: "application/vnd.microsoft.card.adaptive",
          value: successCard.content,
        };
      }

      case "showConfigForm": {
        const currentHost = tenantStore.getCustomerHost(tenantId);
        const configCard = createConfigCard(currentHost);

        return {
          statusCode: StatusCodes.OK,
          type: "application/vnd.microsoft.card.adaptive",
          value: configCard.content,
        };
      }

      default:
        return {
          statusCode: StatusCodes.OK,
          type: "application/vnd.microsoft.error",
          value: {
            code: "BadRequest",
            message: `Acción desconocida: ${action}`,
          },
        };
    }
  }

  // ═══════════════════════════════════════════════════════════
  // Métodos auxiliares
  // ═══════════════════════════════════════════════════════════

  /**
   * Extrae el tenant ID del contexto de la actividad.
   */
  private getTenantId(context: TurnContext): string {
    return (
      context.activity.channelData?.tenant?.id ||
      context.activity.conversation?.tenantId ||
      "unknown-tenant"
    );
  }

  /**
   * Remueve la mención del bot del texto del mensaje.
   * En Teams, cuando mencionas al bot el texto incluye <at>BotName</at>.
   */
  private removeBotMention(context: TurnContext): string {
    let text = (context.activity.text || "").trim();

    // Remover menciones HTML del bot
    if (context.activity.entities) {
      for (const entity of context.activity.entities) {
        if (
          entity.type === "mention" &&
          (entity as any).mentioned?.id === context.activity.recipient.id
        ) {
          text = text.replace((entity as any).text || "", "").trim();
        }
      }
    }

    // Limpiar tags HTML residuales
    text = text.replace(/<[^>]*>/g, "").trim();

    return text.toLowerCase();
  }

  /**
   * Reenvía un evento al AWS Lambda.
   * El customerHost del tenant se incluye como parámetro en el payload.
   */
  private async forwardEvent(
    context: TurnContext,
    tenantId: string,
    eventType: string,
    data: Record<string, unknown>
  ): Promise<void> {
    const customerHost = tenantStore.getCustomerHost(tenantId);

    if (!customerHost) {
      console.warn(
        `[Bot] ⚠️ No hay customerHost configurado para tenant "${tenantId}". ` +
          `Evento "${eventType}" no fue enviado.`
      );
      return;
    }

    const payload: TeamsEventPayload = {
      eventType,
      tenantId,
      customerHost,
      timestamp: new Date().toISOString(),
      data,
    };

    await notifyLambda(payload);
  }

  /**
   * Comando: configurar
   * Muestra la Adaptive Card o guarda el valor directamente.
   */
  private async handleConfigureCommand(
    context: TurnContext,
    tenantId: string
  ): Promise<void> {
    const text = this.removeBotMention(context);
    const value = text.replace("configurar", "").trim();

    if (!value) {
      // Solo "configurar" → mostrar formulario
      const currentHost = tenantStore.getCustomerHost(tenantId);
      const configCard = createConfigCard(currentHost);
      await context.sendActivity({
        attachments: [configCard],
      });
      return;
    }

    // Incluye valor directo → guardarlo
    const config: TenantConfig = {
      customerHost: value,
      installedAt: new Date().toISOString(),
      metadata: {
        configuredBy: context.activity.from.name,
      },
    };
    tenantStore.set(tenantId, config);

    const successCard = createConfigSuccessCard(
      tenantId,
      value,
      context.activity.from.name
    );
    await context.sendActivity({
      attachments: [successCard],
    });
  }

  /**
   * Comando: estado
   * Muestra la configuración actual del tenant como Adaptive Card.
   */
  private async handleStatusCommand(
    context: TurnContext,
    tenantId: string
  ): Promise<void> {
    const config = tenantStore.get(tenantId);

    const statusCard = createStatusCard(
      tenantId,
      config?.customerHost,
      config?.installedAt,
      config?.metadata as Record<string, unknown> | undefined
    );

    await context.sendActivity({
      attachments: [statusCard],
    });
  }

  /**
   * Comando: ayuda
   * Lista los comandos disponibles.
   */
  private async handleHelpCommand(context: TurnContext): Promise<void> {
    await context.sendActivity(
      MessageFactory.text(
        `🤖 **Teams Event Notifier - Comandos**\n\n` +
          `| Comando | Descripción |\n` +
          `|---------|-------------|\n` +
          `| \`configurar\` | Abre el formulario para ingresar el host de tu organización |\n` +
          `| \`configurar <valor>\` | Configura el host directamente |\n` +
          `| \`estado\` | Muestra la configuración actual del tenant |\n` +
          `| \`ayuda\` | Muestra esta lista de comandos |\n\n` +
          `**Eventos capturados:**\n` +
          `- 💬 Mensajes\n` +
          `- 👥 Miembros añadidos/eliminados\n` +
          `- 📢 Canales creados/eliminados/renombrados\n` +
          `- 🏢 Equipo renombrado/eliminado\n` +
          `- 👍 Reacciones añadidas/eliminadas\n` +
          `- 📦 Instalación/desinstalación de la app`
      )
    );
  }
}
