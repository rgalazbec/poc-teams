import axios from "axios";

/**
 * Payload que se envía al AWS Lambda por cada evento de Teams.
 */
export interface TeamsEventPayload {
  /** Tipo de evento (message, memberAdded, channelCreated, etc.) */
  eventType: string;
  /** ID del tenant (organización) donde ocurrió el evento */
  tenantId: string;
  /** String personalizado del tenant (ej: "empresa.buk.cl") */
  customerHost: string;
  /** Timestamp ISO del evento */
  timestamp: string;
  /** Datos del evento (varía según el tipo) */
  data: Record<string, unknown>;
}

/**
 * Obtiene la URL base del Lambda desde las variables de entorno.
 */
function getLambdaUrl(): string | undefined {
  return process.env.LAMBDA_URL;
}

/**
 * Envía una notificación de evento de Teams al AWS Lambda.
 * La URL del Lambda es única (env var), el customerHost viaja como parámetro.
 *
 * @param payload - Datos del evento (incluye customerHost del tenant)
 * @returns true si se envió correctamente, false si hubo error
 */
export async function notifyLambda(payload: TeamsEventPayload): Promise<boolean> {
  const baseUrl = getLambdaUrl();

  if (!baseUrl) {
    console.error("[Notifier] ❌ LAMBDA_URL no está configurada en las variables de entorno.");
    return false;
  }

  // Usar la URL tal cual viene de la env var (ya incluye el path completo)
  const url = baseUrl.replace(/\/+$/, "");

  console.log(`[Notifier] Enviando evento "${payload.eventType}" a ${url}`);
  console.log(`[Notifier] customerHost: "${payload.customerHost}"`);
  console.log(`[Notifier] Payload:`, JSON.stringify(payload, null, 2));

  try {
    const response = await axios.post(url, payload, {
      headers: {
        "Content-Type": "application/json",
        "X-Teams-Tenant-Id": payload.tenantId,
        "X-Teams-Event-Type": payload.eventType,
        "X-Customer-Host": payload.customerHost,
      },
      timeout: 10000, // 10 seconds timeout
    });

    console.log(`[Notifier] ✅ Respuesta de Lambda: ${response.status} ${response.statusText}`);
    return true;
  } catch (error: unknown) {
    if (axios.isAxiosError(error)) {
      console.error(
        `[Notifier] ❌ Error al enviar a Lambda: ${error.message}`,
        error.response?.status,
        error.response?.data
      );
    } else {
      console.error(`[Notifier] ❌ Error desconocido:`, error);
    }
    return false;
  }
}
