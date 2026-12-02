import type { VercelRequest, VercelResponse } from "@vercel/node";
import {
  extractRequestParams,
  getDriverPerformanceData,
  getDriversData,
  getMasterMoboActivityData,
  getMasterPerformanceDriverData,
  getMoboActivityData,
  getMoboSummaryData,
  getSheetHelperData,
  sendJsonResponse
} from "../server/hseSheets.js";
import { getPaIkppServerData } from "../server/paIkpp.js";
import { getTikProMirrorData } from "../server/tikpro.js";
import {
  SPREADSHEET_ID,
  GID_POOLING,
  GID_EXECUTED,
  fetchSheetData,
  getExecutedLookupMap,
  enrichAndDeduplicateOrders,
  parseCSVRecords,
  resolveCSStatus,
  cleanVehiclePlate,
  cleanDriver,
  parseSpreadsheetInfo,
  parseCSV
} from "../src/lib/sheetsEngine.js";

let cachedOrdersResult: { timestamp: number; payload: any } | null = null;
const ORDERS_CACHE_TTL = 30000;

let cachedExecutedResult: { timestamp: number; payload: any } | null = null;
const EXECUTED_CACHE_TTL = 30000;

function resolveApiPath(req: VercelRequest): string {
  const qRoute = req?.query?.__route;
  if (typeof qRoute === "string" && qRoute.trim()) {
    return `/api/${qRoute.replace(/^\/+/, "").replace(/\/+$/, "")}`;
  }
  if (Array.isArray(qRoute) && qRoute.length > 0) {
    return `/api/${qRoute.join("/").replace(/^\/+/, "").replace(/\/+$/, "")}`;
  }
  try {
    const pathname = new URL(req?.url || "/", "http://localhost").pathname;
    return pathname.replace(/\/+$/, "") || "/";
  } catch {
    return "/";
  }
}

async function handleOrdersRoute(req: VercelRequest, res: VercelResponse, params: Record<string, any>) {
  try {
    if (req.method === "POST") {
      const sheets = params.sheets;

      if (!Array.isArray(sheets) || sheets.length === 0) {
        if (cachedOrdersResult && Date.now() - cachedOrdersResult.timestamp < ORDERS_CACHE_TTL) {
          return sendJsonResponse(res, 200, cachedOrdersResult.payload);
        }

        const defaultSheet = await fetchSheetData({
          name: "POOLING SINARMAS",
          url: `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit?gid=${GID_POOLING}`
        });
        const executedMap = await getExecutedLookupMap();
        const enrichedOrders = enrichAndDeduplicateOrders(defaultSheet.orders, executedMap);

        const payload = {
          success: true,
          totalOrders: enrichedOrders.length,
          orders: enrichedOrders,
          sheetResults: [{
            name: "POOLING SINARMAS",
            status: "success",
            rowCount: enrichedOrders.length
          }],
          fetchedAt: new Date().toISOString()
        };
        cachedOrdersResult = { timestamp: Date.now(), payload };
        return sendJsonResponse(res, 200, payload);
      }

      const enabledSheets = sheets.filter((s: any) => s.enabled !== false && s.url && s.url.trim().length > 0);
      if (enabledSheets.length === 0) {
        return sendJsonResponse(res, 200, {
          success: true,
          totalOrders: 0,
          orders: [],
          sheetResults: [],
          message: "Tidak ada sheet aktif yang dikirim.",
          fetchedAt: new Date().toISOString()
        });
      }

      const results = await Promise.allSettled(
        enabledSheets.map((s: any) =>
          fetchSheetData({
            id: s.id,
            url: s.url,
            name: s.name || "Google Sheet",
            headerRowIndex: s.headerRowIndex ?? s.columnMapping?.headerRowIndex,
            columnMapping: s.columnMapping,
            formulaRules: s.formulaRules
          })
        )
      );

      const allOrders: any[] = [];
      const sheetResults: any[] = [];

      results.forEach((r, index) => {
        const sheetMeta = enabledSheets[index];
        if (r.status === "fulfilled") {
          allOrders.push(...r.value.orders);
          sheetResults.push({
            id: sheetMeta.id,
            name: r.value.sheetName,
            status: "success",
            rowCount: r.value.rowCount,
            spreadsheetId: r.value.spreadsheetId,
            gid: r.value.gid
          });
        } else {
          sheetResults.push({
            id: sheetMeta.id,
            name: sheetMeta.name,
            status: "error",
            rowCount: 0,
            errorMessage: r.reason?.message || "Gagal mengunduh sheet"
          });
        }
      });

      const executedMap = await getExecutedLookupMap();
      const finalOrders = enrichAndDeduplicateOrders(allOrders, executedMap);

      return sendJsonResponse(res, 200, {
        success: true,
        totalOrders: finalOrders.length,
        orders: finalOrders,
        sheetResults,
        fetchedAt: new Date().toISOString()
      });
    }

    const customUrl = (params.url || "").toString();
    const customName = (params.name || "POOLING SINARMAS").toString();

    if (!customUrl && cachedOrdersResult && Date.now() - cachedOrdersResult.timestamp < ORDERS_CACHE_TTL) {
      return sendJsonResponse(res, 200, cachedOrdersResult.payload);
    }

    const sourceUrl = customUrl || `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit?gid=${GID_POOLING}`;
    const sheetResult = await fetchSheetData({ url: sourceUrl, name: customName });
    const executedMap = await getExecutedLookupMap();
    const enrichedOrders = enrichAndDeduplicateOrders(sheetResult.orders, executedMap);

    const payload = {
      success: true,
      spreadsheetId: sheetResult.spreadsheetId,
      gid: sheetResult.gid,
      totalRows: enrichedOrders.length,
      orders: enrichedOrders,
      fetchedAt: new Date().toISOString()
    };

    if (!customUrl && enrichedOrders.length > 0) {
      cachedOrdersResult = { timestamp: Date.now(), payload };
    }

    return sendJsonResponse(res, 200, payload);
  } catch (error: any) {
    if (cachedOrdersResult?.payload) {
      return sendJsonResponse(res, 200, cachedOrdersResult.payload);
    }
    return sendJsonResponse(res, 500, {
      success: false,
      message: error?.message || "Gagal memuat data dari Google Spreadsheet",
      error: error?.message || String(error)
    });
  }
}

async function handleExecutedRoute(res: VercelResponse) {
  try {
    if (cachedExecutedResult && Date.now() - cachedExecutedResult.timestamp < EXECUTED_CACHE_TTL) {
      return sendJsonResponse(res, 200, cachedExecutedResult.payload);
    }

    const executedSheet = await fetchSheetData({
      name: "EXECUTED SINARMAS",
      url: `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit?gid=${GID_EXECUTED}`
    });

    const sinarmasMap = new Map<string, { unit: string; driver: string; location: string; eta: string }>();
    try {
      const lookupUrl = "https://docs.google.com/spreadsheets/d/1UFHKYi9YaRsUbz5f87IH3TySGYC2vVdkJgZDXAR666I/export?format=csv&gid=449456534";
      const lookupRes = await fetch(lookupUrl, {
        headers: { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" }
      });
      if (lookupRes.ok) {
        const csvText = await lookupRes.text();
        const records = parseCSVRecords(csvText);

        const headers = records[0] ? records[0].map((h) => (h || "").trim().toUpperCase()) : [];
        let nopolIdx = headers.findIndex((h) => h === "NOPOL" || h === "NOPOL DEDICATED" || h === "MIRROR NOPOL");
        if (nopolIdx === -1) nopolIdx = 30;

        let driverIdx = headers.findIndex((h) => h === "ID - DRIVER NAME" || h === "DRIVER ERP");
        if (driverIdx === -1) driverIdx = 31;

        let statusRealtimeIdx = headers.findIndex((h) => h === "STATUS REALTIME" || h === "STATUS REALTIME BACKUP");
        if (statusRealtimeIdx === -1) statusRealtimeIdx = 32;

        let etaIdx = headers.findIndex((h) =>
          h === "ESTIMATE REQ DLV DATE" ||
          h === "ESTIMATE REQ" ||
          h === "DLV DATE" ||
          h === "SHIPMENT FINISH" ||
          h === "CLOSING TIME PORT (TILA / GATEPASS)" ||
          h.includes("ESTIMATE REQ") ||
          h.includes("DLV DATE")
        );
        if (etaIdx === -1) etaIdx = headers.findIndex((h) => h.includes("ETA") || h.includes("ESTIMASI") || h.includes("TANGGAL"));
        if (etaIdx === -1) etaIdx = 50;

        for (let i = 1; i < records.length; i++) {
          const r = records[i];
          const idKey = (r[0] || "").trim().toUpperCase();
          if (!idKey || idKey.includes("ID ORDER EXECUTE") || idKey.includes("JANGAN DI HAPUS")) continue;

          const sanitize = (val: string) => {
            const trimmed = (val || "").trim();
            if (!trimmed || trimmed.toUpperCase() === "#N/A" || trimmed.toUpperCase() === "N/A") return "";
            return trimmed;
          };

          const unitVal = cleanVehiclePlate(r[nopolIdx] || r[30] || r[29] || r[41] || r[61] || "");
          const driverVal = cleanDriver(r[driverIdx] || r[31] || r[60] || "");
          const locVal = sanitize(r[statusRealtimeIdx] || r[32] || r[56] || r[13] || r[10] || "");
          const etaVal = sanitize(r[etaIdx] || r[50] || r[51] || r[7] || "");

          sinarmasMap.set(idKey, {
            unit: unitVal,
            driver: driverVal,
            location: locVal,
            eta: etaVal
          });
        }
      }
    } catch (err) {
      console.warn("Error fetching Sinarmas VLOOKUP sheet:", err);
    }

    const validExecutedOrders = (executedSheet.orders || []).map((ord: any) => {
      let cleanId = (ord.id || "").trim();
      if (!cleanId || cleanId.toUpperCase().includes("JANGAN DI HAPUS")) {
        cleanId = "SM-D000001.01";
      }
      let cleanCustomer = ord.customer || "";
      if (cleanCustomer.toUpperCase().includes("JANGAN DI HAPUS") || !cleanCustomer) {
        cleanCustomer = "INDAH KIAT PULP & PAPER TBK.";
      }

      const lookup = sinarmasMap.get(cleanId.toUpperCase());

      return {
        ...ord,
        id: cleanId,
        customer: cleanCustomer,
        quantity: 1,
        status: resolveCSStatus(ord.lastUpdateCS).status,
        vehiclePlate: cleanVehiclePlate(lookup && lookup.unit ? lookup.unit : (ord.vehiclePlate || "")),
        driver: cleanDriver(lookup && lookup.driver ? lookup.driver : (ord.driver || "")),
        origin: ord.origin || "IKK Karawang",
        statusRealtime: lookup && lookup.location ? lookup.location : (ord.statusRealtime || ""),
        eta: lookup && lookup.eta ? lookup.eta : (ord.eta || "")
      };
    });

    const payload = {
      success: true,
      totalExecuted: validExecutedOrders.length,
      totalRows: validExecutedOrders.length,
      orders: validExecutedOrders,
      fetchedAt: new Date().toISOString()
    };

    if (validExecutedOrders.length > 0) {
      cachedExecutedResult = { timestamp: Date.now(), payload };
    }

    return sendJsonResponse(res, 200, payload);
  } catch (error: any) {
    if (cachedExecutedResult?.payload) {
      return sendJsonResponse(res, 200, cachedExecutedResult.payload);
    }
    return sendJsonResponse(res, 500, {
      success: false,
      message: error?.message || "Gagal memuat data dari EXECUTED SINARMAS sheet",
      error: error?.message || String(error)
    });
  }
}

async function handleInspectRoute(res: VercelResponse, params: Record<string, any>) {
  try {
    const url = params.url;
    const headerRowIndex = params.headerRowIndex;
    if (!url) {
      return sendJsonResponse(res, 400, { success: false, message: "URL spreadsheet wajib diisi" });
    }

    const { spreadsheetId, gid } = parseSpreadsheetInfo(url);
    const csvUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv&gid=${gid}`;
    const response = await fetch(csvUrl, {
      headers: { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" }
    });

    if (!response.ok) {
      return sendJsonResponse(res, 400, {
        success: false,
        message: "Gagal mengakses spreadsheet. Pastikan link dapat diakses Publik."
      });
    }

    const csvText = await response.text();
    const { headers, rows } = parseCSV(csvText, headerRowIndex);

    return sendJsonResponse(res, 200, {
      success: true,
      headers,
      sampleCount: rows.length,
      sampleRows: rows.slice(0, 5)
    });
  } catch (error: any) {
    return sendJsonResponse(res, 500, {
      success: false,
      message: error?.message || "Gagal menginspeksi spreadsheet"
    });
  }
}

export default async function handler(req: VercelRequest, res: VercelResponse) {
  try {
    const routePath = resolveApiPath(req);
    const params = await extractRequestParams(req);

    if (routePath === "/api/drivers") {
      const result = await getDriversData(params);
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/driver-performance") {
      const result = await getDriverPerformanceData(params);
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/sheet-helper") {
      const result = await getSheetHelperData();
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/mobo-activity") {
      const result = await getMoboActivityData(params);
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/mobo-summary") {
      const result = await getMoboSummaryData(params);
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/master-data/performance-driver") {
      const result = await getMasterPerformanceDriverData(params);
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/master-data/mobo-activity") {
      const result = await getMasterMoboActivityData(params);
      return sendJsonResponse(res, result.statusCode, result.payload);
    }

    if (routePath === "/api/sheets/database") {
      const sheetResult = await fetchSheetData({
        name: "DATABASE",
        url: "https://docs.google.com/spreadsheets/d/1NlUpv_imyYijuCQ2jmQbcZVZr7-H7B_zJmHPimV83Ok/edit?gid=1112335783"
      });
      return sendJsonResponse(res, 200, {
        success: true,
        orders: sheetResult.orders,
        fetchedAt: new Date().toISOString()
      });
    }

    if (routePath === "/api/sheets/orders") {
      return await handleOrdersRoute(req, res, params);
    }

    if (routePath === "/api/sheets/executed") {
      return await handleExecutedRoute(res);
    }

    if (routePath === "/api/sheets/inspect") {
      return await handleInspectRoute(res, params);
    }

    if (routePath === "/api/pa-ikpp/data") {
      const targetDate = (params.date || "").toString().trim();
      const forceRefresh = params.refresh === "true" || params.refresh === true;
      const data = await getPaIkppServerData(targetDate, forceRefresh);
      return sendJsonResponse(res, 200, data);
    }

    if (routePath === "/api/tikpro/data") {
      const email = (params.email || "pdt@ikk.com").toString();
      const password = (params.password || "pdt@ikk.com").toString();
      const vendorFilter = (params.vendorFilter || "Pancaran Darat").toString();
      const forceRefresh = params.forceRefresh === true || params.forceRefresh === "true";
      const data = await getTikProMirrorData(email, password, vendorFilter, forceRefresh);
      return sendJsonResponse(res, 200, { success: true, data });
    }

    return sendJsonResponse(res, 404, {
      success: false,
      error: `API route not found: ${routePath}`
    });
  } catch (error: any) {
    console.error("Error in unified /api/index handler:", error);
    return sendJsonResponse(res, 500, {
      success: false,
      message: error?.message || "Internal server error",
      error: String(error)
    });
  }
}
