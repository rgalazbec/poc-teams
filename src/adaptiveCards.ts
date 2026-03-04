import { CardFactory, Attachment } from "botbuilder";

/**
 * Crea la Adaptive Card de configuración del customerHost.
 * Se muestra automáticamente al instalar la app o con el comando "configurar".
 *
 * El usuario ingresa su string personalizado (ej: "empresa.buk.cl")
 * y al hacer submit, se guarda en el store del tenant.
 */
export function createConfigCard(currentCustomerHost?: string): Attachment {
  const card = {
    $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
    type: "AdaptiveCard",
    version: "1.5",
    body: [
      {
        type: "Container",
        style: "emphasis",
        items: [
          {
            type: "ColumnSet",
            columns: [
              {
                type: "Column",
                width: "auto",
                items: [
                  {
                    type: "Image",
                    url: "https://img.icons8.com/fluency/48/settings.png",
                    size: "Small",
                  },
                ],
              },
              {
                type: "Column",
                width: "stretch",
                verticalContentAlignment: "Center",
                items: [
                  {
                    type: "TextBlock",
                    text: "Teams Event Notifier",
                    weight: "Bolder",
                    size: "Large",
                    color: "Accent",
                  },
                ],
              },
            ],
          },
        ],
      },
      {
        type: "TextBlock",
        text: "Ingresa el identificador de tu organización. Este valor se enviará como parámetro en cada notificación de evento al servidor.",
        wrap: true,
        spacing: "Medium",
      },
      {
        type: "TextBlock",
        text: "Host de tu organización",
        weight: "Bolder",
        spacing: "Medium",
      },
      {
        type: "Input.Text",
        id: "customerHost",
        placeholder: "ej: mi-empresa.buk.cl",
        value: currentCustomerHost || "",
        isRequired: true,
        errorMessage: "Este campo es obligatorio",
        label: "Customer Host",
      },
      {
        type: "TextBlock",
        text: "Este valor será incluido en cada evento enviado al servidor, permitiendo identificar a tu organización.",
        wrap: true,
        size: "Small",
        isSubtle: true,
        spacing: "Small",
      },
    ],
    actions: [
      {
        type: "Action.Submit",
        title: "💾 Guardar Configuración",
        data: {
          action: "configureCustomerHost",
        },
        style: "positive",
      },
    ],
  };

  return CardFactory.adaptiveCard(card);
}

/**
 * Crea la Adaptive Card de confirmación después de guardar.
 */
export function createConfigSuccessCard(
  tenantId: string,
  customerHost: string,
  configuredBy: string
): Attachment {
  const card = {
    $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
    type: "AdaptiveCard",
    version: "1.5",
    body: [
      {
        type: "Container",
        style: "good",
        items: [
          {
            type: "TextBlock",
            text: "✅ ¡Configuración guardada!",
            weight: "Bolder",
            size: "Large",
            color: "Good",
          },
        ],
      },
      {
        type: "FactSet",
        facts: [
          { title: "Tenant ID:", value: tenantId },
          { title: "Customer Host:", value: customerHost },
          { title: "Configurado por:", value: configuredBy },
          { title: "Fecha:", value: new Date().toLocaleString() },
        ],
        spacing: "Medium",
      },
      {
        type: "TextBlock",
        text: "Todos los eventos de este equipo incluirán este identificador en las notificaciones al servidor.",
        wrap: true,
        spacing: "Medium",
        isSubtle: true,
      },
    ],
    actions: [
      {
        type: "Action.Submit",
        title: "🔄 Cambiar Configuración",
        data: {
          action: "showConfigForm",
        },
      },
    ],
  };

  return CardFactory.adaptiveCard(card);
}

/**
 * Crea la Adaptive Card de bienvenida al instalar la app.
 * Incluye explicación + formulario para ingresar el customerHost.
 */
export function createWelcomeCard(): Attachment {
  const card = {
    $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
    type: "AdaptiveCard",
    version: "1.5",
    body: [
      {
        type: "Container",
        style: "emphasis",
        items: [
          {
            type: "TextBlock",
            text: "👋 ¡Bienvenido a Teams Event Notifier!",
            weight: "Bolder",
            size: "Large",
          },
        ],
      },
      {
        type: "TextBlock",
        text: "Esta aplicación captura eventos de Microsoft Teams y los envía como notificaciones a nuestro servidor en tiempo real.",
        wrap: true,
        spacing: "Medium",
      },
      {
        type: "TextBlock",
        text: "**Eventos que se notifican:**",
        spacing: "Medium",
      },
      {
        type: "ColumnSet",
        columns: [
          {
            type: "Column",
            width: "stretch",
            items: [
              { type: "TextBlock", text: "💬 Mensajes", spacing: "Small" },
              { type: "TextBlock", text: "👥 Miembros", spacing: "Small" },
              { type: "TextBlock", text: "📢 Canales", spacing: "Small" },
            ],
          },
          {
            type: "Column",
            width: "stretch",
            items: [
              { type: "TextBlock", text: "🏢 Equipos", spacing: "Small" },
              { type: "TextBlock", text: "👍 Reacciones", spacing: "Small" },
              { type: "TextBlock", text: "📦 Instalación", spacing: "Small" },
            ],
          },
        ],
      },
      {
        type: "TextBlock",
        text: "Para empezar, ingresa el identificador de tu organización:",
        weight: "Bolder",
        spacing: "Large",
        color: "Accent",
      },
      {
        type: "Input.Text",
        id: "customerHost",
        placeholder: "ej: mi-empresa.buk.cl",
        isRequired: true,
        errorMessage: "Este campo es obligatorio",
        label: "Host de tu organización",
      },
    ],
    actions: [
      {
        type: "Action.Submit",
        title: "🚀 Configurar y Empezar",
        data: {
          action: "configureCustomerHost",
        },
        style: "positive",
      },
    ],
  };

  return CardFactory.adaptiveCard(card);
}

/**
 * Crea la Adaptive Card de estado del tenant.
 */
export function createStatusCard(
  tenantId: string,
  customerHost: string | undefined,
  installedAt: string | undefined,
  metadata: Record<string, unknown> | undefined
): Attachment {
  const isConfigured = !!customerHost;

  const facts = [
    { title: "Tenant ID:", value: tenantId },
    { title: "Estado:", value: isConfigured ? "✅ Configurado" : "⚠️ Sin configurar" },
  ];

  if (customerHost) {
    facts.push({ title: "Customer Host:", value: customerHost });
  }
  if (installedAt) {
    facts.push({ title: "Instalado:", value: installedAt });
  }
  if (metadata?.configuredBy) {
    facts.push({ title: "Configurado por:", value: String(metadata.configuredBy) });
  }

  const card = {
    $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
    type: "AdaptiveCard",
    version: "1.5",
    body: [
      {
        type: "Container",
        style: isConfigured ? "good" : "warning",
        items: [
          {
            type: "TextBlock",
            text: "📊 Estado del Tenant",
            weight: "Bolder",
            size: "Large",
          },
        ],
      },
      {
        type: "FactSet",
        facts,
        spacing: "Medium",
      },
    ],
    actions: [
      {
        type: "Action.Submit",
        title: isConfigured ? "🔄 Cambiar Configuración" : "⚙️ Configurar Ahora",
        data: {
          action: "showConfigForm",
        },
      },
    ],
  };

  return CardFactory.adaptiveCard(card);
}
