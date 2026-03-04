import * as fs from "fs";
import * as path from "path";

/**
 * TenantConfig: configuración almacenada por cada tenant (organización).
 * - customerHost: string personalizado que el usuario ingresa al instalar la app.
 *   Se envía como parámetro en cada request al Lambda (ej: "empresa.buk.cl").
 * - installedAt: fecha de instalación de la app en ese tenant.
 * - metadata: datos extra opcionales (nombre de org, etc).
 */
export interface TenantConfig {
  customerHost: string;
  installedAt: string;
  metadata?: Record<string, unknown>;
}

const STORE_FILE = path.join(process.cwd(), "tenant-store.json");

/**
 * TenantStore: almacén en memoria + persistencia en archivo JSON
 * para la configuración de cada tenant.
 *
 * En producción esto debería ser reemplazado por una base de datos
 * (DynamoDB, PostgreSQL, etc.), pero para el POC un archivo JSON
 * es suficiente.
 */
export class TenantStore {
  private store: Map<string, TenantConfig> = new Map();

  constructor() {
    this.load();
  }

  /**
   * Registra o actualiza la configuración de un tenant.
   */
  set(tenantId: string, config: TenantConfig): void {
    this.store.set(tenantId, config);
    this.persist();
    console.log(
      `[TenantStore] Tenant "${tenantId}" configurado con customerHost: "${config.customerHost}"`
    );
  }

  /**
   * Obtiene la configuración de un tenant.
   * Si no existe, retorna undefined.
   */
  get(tenantId: string): TenantConfig | undefined {
    return this.store.get(tenantId);
  }

  /**
   * Obtiene el customerHost configurado para un tenant.
   */
  getCustomerHost(tenantId: string): string | undefined {
    const config = this.store.get(tenantId);
    return config?.customerHost;
  }

  /**
   * Elimina la configuración de un tenant (ej: al desinstalar la app).
   */
  delete(tenantId: string): boolean {
    const result = this.store.delete(tenantId);
    if (result) {
      this.persist();
      console.log(`[TenantStore] Tenant "${tenantId}" eliminado.`);
    }
    return result;
  }

  /**
   * Lista todos los tenants registrados.
   */
  list(): Array<{ tenantId: string; config: TenantConfig }> {
    const entries: Array<{ tenantId: string; config: TenantConfig }> = [];
    this.store.forEach((config, tenantId) => {
      entries.push({ tenantId, config });
    });
    return entries;
  }

  /**
   * Carga el store desde el archivo JSON (si existe).
   */
  private load(): void {
    try {
      if (fs.existsSync(STORE_FILE)) {
        const data = fs.readFileSync(STORE_FILE, "utf-8");
        const parsed = JSON.parse(data) as Record<string, TenantConfig>;
        for (const [tenantId, config] of Object.entries(parsed)) {
          this.store.set(tenantId, config);
        }
        console.log(`[TenantStore] Cargados ${this.store.size} tenants desde archivo.`);
      }
    } catch (err) {
      console.error("[TenantStore] Error al cargar store:", err);
    }
  }

  /**
   * Persiste el store a un archivo JSON.
   */
  private persist(): void {
    try {
      const obj: Record<string, TenantConfig> = {};
      this.store.forEach((config, tenantId) => {
        obj[tenantId] = config;
      });
      fs.writeFileSync(STORE_FILE, JSON.stringify(obj, null, 2), "utf-8");
    } catch (err) {
      console.error("[TenantStore] Error al persistir store:", err);
    }
  }
}

// Singleton
export const tenantStore = new TenantStore();
