# Bitácora: POC Teams Event Notifier Bot

> **Fecha**: 9 de febrero de 2026
> **Proyecto**: poc-teams
> **Objetivo**: Crear una aplicación de Microsoft Teams capaz de capturar eventos y enviarlos a un AWS Lambda, con soporte multi-tenant donde cada instancia guarda un identificador (`customerHost`) que se incluye en cada request.

---

## 1. Resumen de la Arquitectura

```
┌─────────────────────┐
│   Microsoft Teams    │
│   (eventos/mensajes) │
└──────────┬──────────┘
           │ HTTPS
           ▼
┌─────────────────────┐
│   ngrok tunnel       │
│   (dominio fijo)     │
└──────────┬──────────┘
           │
           ▼
┌─────────────────────────────────────────────┐
│   Bot (Node.js + Express)                    │
│   Puerto: 3978                               │
│                                              │
│   - Recibe eventos de Teams                  │
│   - Guarda customerHost por tenant           │
│   - Reenvía eventos al Lambda                │
│   - Envía mensajes proactivos (1:1)          │
│   - Busca usuarios por email                 │
└──────────┬──────────────────────────────────┘
           │ HTTP POST
           ▼
┌─────────────────────┐
│   AWS Lambda         │
│   (webhook)          │
└─────────────────────┘
```

### Decisiones de diseño

| Decisión | Detalle |
|----------|---------|
| **URL del Lambda** | Una sola URL para todos los tenants (variable de entorno `LAMBDA_URL`) |
| **Variable por tenant** | Cada tenant guarda un `customerHost` (string libre) que viaja en cada request |
| **Store** | Archivo JSON local (`tenant-store.json`) — en producción debería ser una BD |
| **Autenticación** | Single Tenant en Azure Bot + App Registration Multi Tenant |

---

## 2. Componentes del Proyecto

El proyecto se construyó en **TypeScript** sobre **Node.js** con las siguientes piezas:

- **Servidor Express** (`index.ts`): Punto de entrada de la aplicación. Expone el endpoint `/api/messages` que recibe las peticiones de Teams vía Bot Framework, además de endpoints REST para gestión de tenants y envío de mensajes proactivos.
- **Bot handler** (`bot.ts`): Extiende `TeamsActivityHandler` del SDK de Bot Framework. Captura todos los eventos de Teams (mensajes, miembros añadidos/eliminados, canales creados, reacciones, etc.) y los reenvía al Lambda.
- **Store multi-tenant** (`store.ts`): Almacena la configuración de cada tenant (su `customerHost` y conversation reference) en un `Map` persistido a un archivo JSON local.
- **Notifier** (`notifier.ts`): Función que envía los eventos capturados al Lambda mediante HTTP POST usando Axios, incluyendo el `customerHost` del tenant en el payload y en un header.
- **Adaptive Cards** (`adaptiveCards.ts`): Define los formularios visuales (tarjetas interactivas de Teams) para la configuración del `customerHost` al instalar la app o con el comando `configurar`.
- **Mensajería proactiva** (`proactiveMessaging.ts`): Funciones para enviar mensajes privados (1:1) a usuarios del equipo, con capacidad de buscar por email, enviar a un usuario específico o a todos los miembros.
- **App Manifest y empaquetado**: El manifest de Teams define los scopes y comandos del bot. Un script de empaquetado genera el `.zip` necesario para subir la app a Teams.

---

## 3. Configuración de Azure

### 3.1 Crear App Registration (Multi Tenant)

1. Azure Portal → buscar **"App registrations"** → **New registration**
2. Nombre: `Teams Event Notifier`
3. Supported account types: **"Accounts in any organizational directory (Any Azure AD directory - Multitenant)"**
4. Click **Register**
5. Anotar el **Application (client) ID** y el **Directory (tenant) ID**

### 3.2 Crear Client Secret

1. En la App Registration → menú lateral → **Manage** → **Certificates & secrets**
2. Pestaña **Client secrets** → **New client secret**
3. Descripción: `poc` → Expiración: 6 meses → **Add**
4. Copiar el **Value** inmediatamente (solo se muestra una vez)

> ⚠️ El client secret (password) es obligatorio para Teams. Sin él, el bot no puede autenticarse bidireccionalmente (Teams → Bot y Bot → Teams).

### 3.3 Crear Azure Bot

1. Azure Portal → buscar **"Azure Bot"** → **Create**
2. Configuración:
   - **Bot handle**: nombre del bot
   - **Pricing tier**: F0 (Free) para desarrollo
   - **Type of App**: Single Tenant (o Multi Tenant si está disponible)
   - **Creation type**: **Use existing app registration**
   - **App ID**: el Application (client) ID del paso 3.1
   - **App tenant ID**: el Directory (tenant) ID del paso 3.1
3. Click **Create**

> **Nota**: Si la suscripción Azure no ofrece la opción "Multi Tenant" al crear el Azure Bot, usar "Single Tenant" con una App Registration Multi Tenant. Lo que controla si otras organizaciones pueden usar el bot es el tipo de la App Registration, no el Azure Bot.

### 3.4 Configurar Messaging Endpoint

1. Azure Bot → **Configuration**
2. Messaging endpoint: `https://<tu-dominio-ngrok>/api/messages`
3. **Streaming Endpoint**: desactivado (no se necesita para esta POC)
4. Click **Apply**

### 3.5 Habilitar Canal de Microsoft Teams

1. Azure Bot → **Channels**
2. Click en **Microsoft Teams** → aceptar términos → **Apply**

---

## 4. Configuración Local

### 4.1 Variables de entorno

Copiar `env.sample` a `.env` y completar:

```env
BOT_ID=<Application (client) ID de la App Registration>
BOT_PASSWORD=<Client Secret Value>
BOT_TENANT_ID=<Directory (tenant) ID>
PORT=3978
LAMBDA_URL=<URL del webhook Lambda>
```

> **Nota**: Si el Lambda corre localmente, usar `http://localhost:<puerto>/webhook` como `LAMBDA_URL`. No necesita pasar por ngrok porque el bot lo llama directo.

### 4.2 Instalar dependencias

```bash
npm install
```

### 4.3 Ngrok

Solo se necesita un túnel para exponer el bot a internet (Teams necesita alcanzarlo):

```bash
ngrok http 3978 --domain=<tu-dominio-fijo-ngrok>
```

O sin dominio fijo:

```bash
ngrok http 3978
```

La URL generada debe coincidir con la configurada en Azure Bot → Messaging endpoint.

---

## 5. Instalación en Teams

### 5.1 Habilitar Sideloading de Apps

1. Ir a [Teams Admin Center](https://admin.teams.microsoft.com)
2. Menú lateral: **Aplicaciones de Teams** → **Directivas de configuración**
3. Click en **Global (predeterminada para toda la organización)**
4. **Cargar aplicaciones personalizadas** → **Activado**
5. **Guardar**

> El cambio puede tardar entre 5 minutos y 24 horas en aplicarse.

**Alternativa (policy solo para desarrolladores)**:
1. **Directivas de configuración** → **Agregar**
2. Nombre: `Desarrolladores`
3. **Cargar aplicaciones personalizadas** → **Activado**
4. **Guardar** → asignar la directiva al usuario desarrollador

### 5.2 Generar el paquete de la app

```bash
BOT_ID=<tu-app-id> npm run package
```

Genera: `appPackage/teams-event-notifier.zip`

### 5.3 Subir la app a Teams

1. Abrir Microsoft Teams (desktop o web)
2. Barra lateral → **Apps** (Aplicaciones)
3. Abajo: **Manage your apps** (Administrar tus aplicaciones)
4. **Upload an app** → **Upload a custom app**
5. Seleccionar `appPackage/teams-event-notifier.zip`
6. Click **Add** → elegir equipo o chat

---

## 6. Eventos Capturados

| Evento | Descripción | `eventType` | Alcance |
|--------|-------------|-------------|---------|
| 💬 Mensaje | Cualquier mensaje en el chat/canal | `message` | Personal, equipo, grupo |
| 👤 Miembro añadido | Alguien se une al equipo | `memberAdded` | Equipo |
| 👤 Miembro eliminado | Alguien sale del equipo | `memberRemoved` | Equipo |
| 📢 Canal creado | Se crea un canal | `channelCreated` | Equipo |
| 📢 Canal eliminado | Se elimina un canal | `channelDeleted` | Equipo |
| 📢 Canal renombrado | Se renombra un canal | `channelRenamed` | Equipo |
| 🏢 Equipo renombrado | Se renombra el equipo | `teamRenamed` | Equipo |
| 🏢 Equipo eliminado | Se elimina el equipo | `teamDeleted` | Equipo |
| 👍 Reacción añadida | Alguien reacciona a un mensaje | `reactionAdded` | Personal, equipo, grupo |
| 👍 Reacción eliminada | Alguien quita una reacción | `reactionRemoved` | Personal, equipo, grupo |
| 📦 App instalada | La app se instala | `appInstalled` | Todos |
| 📦 App desinstalada | La app se desinstala | `appUninstalled` | Todos |

> **Nota sobre alcance**: Para escuchar eventos de canales, miembros y equipo, la app debe estar instalada **en un equipo**. En chat personal solo se reciben mensajes y reacciones.

### Formato del payload enviado al Lambda

```json
{
  "eventType": "message",
  "tenantId": "<id-del-tenant>",
  "customerHost": "<valor-ingresado-por-el-usuario>",
  "timestamp": "2026-02-09T15:30:00.000Z",
  "data": {
    "text": "Hola equipo",
    "from": { "id": "user-id", "name": "Juan Pérez" },
    "conversation": { "id": "conv-id", "name": "General" }
  }
}
```

Headers incluidos en cada request:
- `Content-Type: application/json`
- `X-Teams-Tenant-Id: <tenantId>`
- `X-Teams-Event-Type: <eventType>`
- `X-Customer-Host: <customerHost>`

---

## 7. Multi-Tenancy

Cada organización que instala la app configura su propio `customerHost`:

1. Al instalar → el bot muestra una **Adaptive Card** con formulario
2. El usuario ingresa su identificador (ej: `empresa-a.buk.cl`)
3. Se guarda en el store asociado al `tenantId` de la organización
4. Cada evento desde esa organización viaja al Lambda con ese `customerHost`

```
Empresa A (tenant: abc) → customerHost: "empresa-a.buk.cl"
Empresa B (tenant: def) → customerHost: "empresa-b.buk.cl"
Empresa C (tenant: ghi) → customerHost: "empresa-c.buk.cl"
          ↓
     Mismo Lambda, mismo bot
     Cada request lleva su customerHost
```

### Formas de configurar el customerHost

| Método | Descripción |
|--------|-------------|
| Adaptive Card | Formulario visual al instalar o con comando `configurar` |
| Comando de texto | Escribir `configurar mi-empresa.buk.cl` al bot |
| API REST | `PUT /api/tenants/:tenantId` con body `{"customerHost": "..."}` |

---

## 8. API REST

### Endpoints de gestión

| Método | Endpoint | Descripción |
|--------|----------|-------------|
| GET | `/api/health` | Health check |
| GET | `/api/tenants` | Lista todos los tenants |
| PUT | `/api/tenants/:tenantId` | Configura customerHost de un tenant |
| DELETE | `/api/tenants/:tenantId` | Elimina un tenant |
| POST | `/api/messages` | Endpoint del Bot Framework (Teams) |

### Endpoints de mensajes proactivos

| Método | Endpoint | Descripción |
|--------|----------|-------------|
| GET | `/api/tenants/:tenantId/members` | Lista miembros del equipo (con email) |
| POST | `/api/tenants/:tenantId/notify` | Mensaje privado a todos los miembros |
| POST | `/api/tenants/:tenantId/notify/email` | Mensaje privado buscando por email |
| POST | `/api/tenants/:tenantId/notify/user` | Mensaje privado por user ID de Teams |

### Ejemplos de uso

```bash
# Listar miembros del equipo
curl http://localhost:3978/api/tenants/<tenantId>/members

# Enviar mensaje a todos
curl -X POST http://localhost:3978/api/tenants/<tenantId>/notify \
  -H "Content-Type: application/json" \
  -d '{"message": "📢 Recordatorio: reunión a las 15:00"}'

# Enviar mensaje por email
curl -X POST http://localhost:3978/api/tenants/<tenantId>/notify/email \
  -H "Content-Type: application/json" \
  -d '{"email": "usuario@empresa.com", "message": "Hola!"}'

# Enviar mensaje por user ID
curl -X POST http://localhost:3978/api/tenants/<tenantId>/notify/user \
  -H "Content-Type: application/json" \
  -d '{"userId": "29:xxxx", "message": "Hola!"}'
```

> **Requisito para mensajes proactivos**: El bot debe haber recibido al menos un mensaje del tenant para tener la conversation reference guardada. La app debe estar instalada en un equipo para listar miembros.

---

## 9. Comandos del Bot en Teams

| Comando | Descripción |
|---------|-------------|
| `configurar` | Muestra formulario (Adaptive Card) para ingresar customerHost |
| `configurar <valor>` | Configura el customerHost directamente |
| `estado` | Muestra la configuración actual del tenant |
| `ayuda` | Lista todos los comandos disponibles |

---

## 10. Problemas Encontrados y Soluciones

### Puerto ocupado (EADDRINUSE)

**Problema**: Al reiniciar el bot, el puerto 3978 queda ocupado por el proceso anterior.

**Solución**:
```bash
kill -9 $(lsof -ti:3978)
npm run dev
```

### Ngrok con dos túneles

**Problema**: Se necesitaban dos túneles (bot + lambda local) pero el plan gratuito/Hobbyist de ngrok solo permite un dominio fijo.

**Solución**: Usar ngrok solo para el bot. El Lambda local se llama directo por `localhost` desde el bot, sin pasar por ngrok.

### Azure Bot sin opción Multi Tenant

**Problema**: La suscripción Azure no ofrecía la opción "Multi Tenant" al crear el Azure Bot.

**Solución**: Crear la App Registration manualmente como Multi Tenant (Accounts in any organizational directory), y al crear el Azure Bot usar "Use existing app registration" con tipo Single Tenant. Lo que controla el alcance multi-org es la App Registration.

### Adaptive Card Action.Submit llega como mensaje

**Problema**: Los botones `Action.Submit` de las Adaptive Cards no disparaban `onAdaptiveCardInvoke`, sino que llegaban como mensajes normales con los datos en `activity.value`.

**Solución**: Agregar detección de `activity.value` al inicio del handler de mensajes. Si tiene un campo `action`, se procesa como submit de card; si no, se procesa como mensaje normal.

### Sideloading deshabilitado en Teams

**Problema**: No aparecía el botón "Upload a custom app" en Microsoft Teams.

**Solución**: Habilitar en Teams Admin Center → Aplicaciones de Teams → Directivas de configuración → "Cargar aplicaciones personalizadas" → Activado.

### Bot sin password

**Problema**: Se intentó usar el bot sin client secret para simplificar la POC.

**Conclusión**: No es posible para Teams. El protocolo Bot Framework requiere autenticación bidireccional:
- **Teams → Bot**: envía un token JWT que se valida con App ID + Password
- **Bot → Teams**: necesita obtener un token OAuth con App ID + Password para enviar respuestas

---

## 11. Consideraciones para Producción

| Aspecto | POC (actual) | Producción |
|---------|-------------|------------|
| Store de tenants | Archivo JSON local | DynamoDB / PostgreSQL / CosmosDB |
| Conversation refs | En memoria (Map) | Base de datos persistente |
| Hosting del bot | Local + ngrok | Azure App Service / Container Apps |
| Lambda URL | localhost | URL real de AWS API Gateway |
| Iconos | Placeholder 1x1 px | Iconos reales (color: 192x192, outline: 32x32) |
| Infraestructura | Manual | Automatizada con Terraform/Bicep |
| Distribución | Sideloading manual | Teams App Store o Teams Admin Center |
| Seguridad API | Sin autenticación | API Key o JWT para endpoints REST |
| Monitoreo | Console.log | Application Insights / CloudWatch |
| Secretos | .env local | Azure Key Vault / AWS Secrets Manager |

---

## 12. Stack Tecnológico

| Tecnología | Uso |
|------------|-----|
| Node.js | Runtime |
| TypeScript | Lenguaje |
| Bot Framework SDK (botbuilder) | SDK de bots de Microsoft |
| Express | Servidor HTTP |
| Axios | Cliente HTTP (envío al Lambda) |
| ngrok | Túnel para desarrollo local |
| Azure Bot Service | Registro y canales del bot |
| Adaptive Cards | UI de formularios dentro de Teams |
