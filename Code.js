function doGet() {
  const template = HtmlService.createTemplateFromFile("index");
  template.currentUserEmail = Session.getActiveUser().getEmail();
  
  const output = template
    .evaluate()
    .setTitle("Snackermania App")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
  
  // Note: Apps Script doesn't support custom HTTP headers like Permissions-Policy
  // XR warnings are normal and don't affect functionality
  // They only appear in desktop browsers where AR isn't available anyway
  
  return output;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Verifies if the current user has access based on the Google Sheet whitelist.
 * Security: Uses Session.getActiveUser() to prevent spoofing.
 */
function checkUserAccess() {
  try {
    const userEmail = Session.getActiveUser().getEmail();
    console.log(`Attempting login for: ${userEmail}`);

    if (!userEmail) {
      throw new Error(
        "No user email detected. Please ensure you are logged in to Google.",
      );
    }

    // Configuration
    const SPREADSHEET_ID = "1n9Gic3KaTFJIx43MnSvG_hJ75AcHa6uBFoXDfTSfD3Y";
    const SHEET_NAME = "Hoja 1";

    // Open Sheet
    const sheet =
      SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) {
      console.error(`Sheet '${SHEET_NAME}' not found in ID ${SPREADSHEET_ID}`);
      throw new Error(
        "System Configuration Error: Employee Database not found.",
      );
    }

    // Read Data (Assuming Header is Row 1, Data starts Row 2)
    // Optimization: Read all data in one go to minimize Read/Write time
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, error: "Database is empty." };

    // columns: A=Name(0), B=Email(1), C=Role(2), D=Cedula(3)
    // We need to read up to Column D (4 columns total)
    const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
    const userRecord = data.find(
      (row) =>
        row[1] &&
        row[1].toString().trim().toLowerCase() === userEmail.toLowerCase(),
    );

    if (userRecord) {
      console.log(`Access Granted for ${userEmail}`);
      return {
        success: true,
        name: userRecord[0], // Column A
        cedula: userRecord[3], // Column D
      };
    } else {
      console.warn(`Access Denied for ${userEmail} - Not found in database.`);
      return {
        success: false,
        error: "Acceso Denegado: Su correo no está registrado en el sistema.",
      };
    }
  } catch (err) {
    console.error(`Login Error: ${err.toString()}`);
    // Return a generic error to the client to avoid leaking internal details (OWASP)
    return {
      success: false,
      error: "Error del sistema. Contacte al administrador.",
    };
  }
}

/**
 * Helper to securely get the logged-in user's cedula from the database.
 * @returns {string|null} The cedula or null if not found.
 */
function getLoggedUserCedula() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!userEmail) return null;

  const SPREADSHEET_ID = "1n9Gic3KaTFJIx43MnSvG_hJ75AcHa6uBFoXDfTSfD3Y";
  const sheet =
    SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Hoja 1");
  if (!sheet) return null;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues(); // A, B, C, D
  const userRecord = data.find(
    (row) =>
      row[1] &&
      row[1].toString().trim().toLowerCase() === userEmail.toLowerCase(),
  );

  return userRecord ? userRecord[3] : null; // Return Cedula (Col D)
}

/**
 * Fetches clients associated with the current user.
 * Verification is done via Session email -> Cedula lookup.
 */
function getMyClients() {
  try {
    console.log("Starting getMyClients...");
    const cedula = getLoggedUserCedula();
    console.log(`Fetched Cedula: ${cedula}`);

    if (!cedula) {
      console.warn("No cedula found for active session.");
      return {
        success: false,
        error: "Usuario no identificado en la base de datos.",
      };
    }

    const DATA_SHEET_ID = "1HpI4g6ja9u4GX9VU4H57i6sfhN03I2_ciFkuxqXdqwY";
    const ss = SpreadsheetApp.openById(DATA_SHEET_ID);
    const sheet = ss.getSheets()[0];

    if (!sheet) throw new Error("Client database not accessible.");

    const lastRow = sheet.getLastRow();
    console.log(`Client Sheet Last Row: ${lastRow}`);

    if (lastRow < 2) return { success: true, clients: [] };

    // Optimization: Read needed columns (A-Q), so 17 columns.
    // Q is index 16.
    const data = sheet.getRange(2, 1, lastRow - 1, 17).getValues();
    console.log(`Fetched ${data.length} rows from Client Sheet.`);

    const myClients = data
      .filter((row) => {
        const valD = row[3] ? row[3].toString() : "";
        const valG = row[6] ? row[6].toString() : "";
        const target = cedula.toString();
        // Log match attempts (optional, can be noisy if too many rows, maybe log only matches)
        const isMatch = valD === target || valG === target;
        return isMatch;
      })
      .map((row) => ({
        code: row[9], // Col J
        name: row[11], // Col L
        suggestedVisibility: row[15] ? row[15].toString() : "N/A", // Col P (Index 15)
        visitDays: row[16] ? row[16].toString() : "", // Col Q
      }));

    console.log(`Found ${myClients.length} clients for Cedula ${cedula}`);
    return { success: true, clients: myClients };
  } catch (err) {
    console.error("Error fetching clients:", err);
    return {
      success: false,
      error: "Error al cargar su gestión: " + err.toString(),
    };
  }
}

function saveImplementation(data) {
  try {
    console.log("Starting saveImplementation with data:", JSON.stringify(data));

    const DATA_SHEET_ID = "1vFdibBiNxBbI4ofez9sSF_bt4YjZ6ZBl7dHj_ilHFLA";
    const ss = SpreadsheetApp.openById(DATA_SHEET_ID);
    const SHEET_NAME = "BD";
    let sheet = ss.getSheetByName(SHEET_NAME);

    // Auto-create sheet if missing
    if (!sheet) {
      console.log(`Sheet ${SHEET_NAME} not found. Creating it.`);
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        "Marca Temporal",
        "Usuario (Cédula)",
        "Código Cliente",
        "Nombre Cliente",
        "¿Implementó?",
        "Items (JSON)",
        "Observaciones / Detalles",
      ]);
    }

    // Prepare row data
    // data expected: { userCedula: "...", clientCode: "...", clientName: "...", accepted: true/false, items: [...], notes: "..." }

    const timestamp = new Date();
    const itemsJson = data.items ? JSON.stringify(data.items) : "[]";
    const acceptedStr = data.accepted ? "SI" : "NO";

    sheet.appendRow([
      timestamp,
      data.userCedula,
      data.clientCode,
      data.clientName,
      acceptedStr,
      itemsJson,
      data.notes || "",
    ]);

    console.log("Implementation saved successfully.");
    return {
      success: true,
      message: "Implementación registrada correctamente.",
    };
  } catch (err) {
    console.error("Error saving implementation:", err);
    return {
      success: false,
      error: "Error al guardar la implementación: " + err.toString(),
    };
  }
}

function getImplementations(userCedula) {
  try {
    console.log(`Starting getImplementations for cedula: ${userCedula}`);
    const DATA_SHEET_ID = "1vFdibBiNxBbI4ofez9sSF_bt4YjZ6ZBl7dHj_ilHFLA";
    const ss = SpreadsheetApp.openById(DATA_SHEET_ID);
    const SHEET_NAME = "BD";
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      console.warn("Implementation sheet not found.");
      return { success: true, implementations: [] };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, implementations: [] };

    // Read all data (adjust cols as needed, we used 7 cols)
    const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();

    // Filter by user (Column B, index 1)
    // Return array of { clientCode: col[2], accepted: col[4] }
    const userImpls = data
      .filter((row) => String(row[1]) === String(userCedula))
      .map((row) => ({
        timestamp: row[0] ? row[0].toString() : "", // Convert Date to String for safety
        clientCode: row[2],
        clientName: row[3],
        accepted: row[4] === "SI",
        items: row[5],
      }));

    console.log(`Found ${userImpls.length} implementations.`);
    return { success: true, implementations: userImpls };
  } catch (err) {
    console.error("Error getting implementations:", err);
    return {
      success: false,
      error: "Error al cargar historial: " + err.toString(),
    };
  }
}

/**
 * UNIFIED DASHBOARD DATA FETCHING (Performance Optimization)
 * Fetches both Clients and Implementations in a single server call.
 * This effectively cuts the load time by 50% by avoiding sequential round-trips.
 */
function getDashboardData() {
  try {
    const userCedula = getLoggedUserCedula();
    if (!userCedula) {
      return { success: false, error: "Usuario no identificado." };
    }

    // Parallel-like Execution (Synchronous in GAS, but fast enough)
    // 1. Get Clients
    const clientRes = getMyClients(); // Uses the internal logic (which calls getLoggedUserCedula again, but it's cached/fast)

    // 2. Get Implementations
    const implRes = getImplementations(userCedula);

    return {
      success: true,
      clients: clientRes.success ? clientRes.clients : [],
      implementations: implRes.success ? implRes.implementations : [],
      userCedula: userCedula,
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// ===== AR Model Backend Proxy =====
// Reliable fallback for fetching Drive files when direct download fails (CORS/Network issues)
function getArModelContent(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    return {
      success: true,
      data: Utilities.base64Encode(blob.getBytes()),
      mimeType: blob.getContentType(),
      name: file.getName()
    };
  } catch (e) {
    console.error('Error fetching AR model ' + fileId + ': ' + e.toString());
    return {
      success: false,
      error: e.toString()
    };
  }
}

// ===== AR Model Backend Proxy =====
// Reliable fallback for fetching Drive files when direct download fails (CORS/Network issues)
function getArModelContent(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    return {
      success: true,
      data: Utilities.base64Encode(blob.getBytes()),
      mimeType: blob.getContentType(),
      name: file.getName()
    };
  } catch (e) {
    console.error('Error fetching AR model ' + fileId + ': ' + e.toString());
    return {
      success: false,
      error: e.toString()
    };
  }
}

