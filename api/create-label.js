// /api/create-label.js
// USPS Returns (Pay-On-Use) label via Stamps.com/Endicia SERA
// Weight: from dropdown (1 lb or 2 lb)
// Battery/H flag: all return devices contain batteries,
// so all labels are submitted as hazmat

const SIGNIN_BASE =
  process.env.SERA_SIGNIN_BASE || "https://signin.stampsendicia.com";

const API_BASE =
  process.env.SERA_API_BASE || "https://api.stampsendicia.com/sera";

const CLIENT_ID = process.env.SERA_CLIENT_ID;
const CLIENT_SECRET = process.env.SERA_CLIENT_SECRET;
const REFRESH_TOKEN = process.env.SERA_REFRESH_TOKEN;

const SHEETS_WEBHOOK_URL =
  process.env.SHEETS_WEBHOOK_URL || "";

// Separate Power Automate flow for engineering inspections.
const ENGINEERING_WEBHOOK_URL =
  process.env.ENGINEERING_WEBHOOK_URL || "";

// Read instructions PDF if present in the repository
const fs = require("fs");
const path = require("path");
const { PDFDocument } = require("pdf-lib");

// Base warehouse destination.
// The customer's full name will be added dynamically later.
const RETURN_TO_BASE = {
  name: "Mike Tullo",
  company_name: "Lifeline America",
  address_line1: "200 Donald Lynch Blvd",
  address_line2: "Ste 300",
  city: "Marlborough",
  state_province: "MA",
  postal_code: "01752",
  country_code: "US",
  phone: "8002862622",
  email: "",
};

function json(res, status, obj) {
  res.statusCode = status;
  res.setHeader("Content-Type", "application/json");
  res.end(JSON.stringify(obj));
}

async function postToSheets(webhookUrl, payload) {
  if (!webhookUrl) return null;

  try {
    const response = await fetch(webhookUrl, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(payload),
    });

    return {
      ok: response.ok,
      status: response.status,
    };
  } catch (error) {
    return {
      ok: false,
      error: String(error),
    };
  }
}

// A failure here must not invalidate an already-created USPS label.
// Do not log the webhook URL, notes, or customer details.
async function postToEngineering(payload) {
  let result;
  if (!ENGINEERING_WEBHOOK_URL) {
    result = { ok: false, error: "Engineering webhook not configured" };
  } else {
    try {
      const response = await fetch(ENGINEERING_WEBHOOK_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
        signal: AbortSignal.timeout(12000),
      });
      // A 202 is accepted but not confirmed saved. Configure the flow
      // to respond 200 only after the SharePoint item exists.
      result = {
        ok: response.ok,
        status: response.status,
        confirmed: response.status === 200,
      };
    } catch (error) {
      result = {
        ok: false,
        error: error?.name === "TimeoutError" || error?.name === "AbortError"
          ? "Engineering webhook timed out; save status unknown"
          : "Engineering webhook request failed; save status unknown",
      };
    }
  }
  if (!result.ok || !result.confirmed) {
    console.warn("Engineering logging not confirmed", {
      requestId: payload.requestId,
      trackingNumber: payload.trackingNumber,
      status: result.status || null,
      error: result.error || null,
    });
  }
  return result;
}

async function getAccessToken() {
  const url =
    `${SIGNIN_BASE.replace(/\/+$/, "")}/oauth/token`;

  const response = await fetch(url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      grant_type: "refresh_token",
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
      refresh_token: REFRESH_TOKEN,
    }),
  });

  const data = await response.json().catch(() => null);

  if (!response.ok || !data?.access_token) {
    throw new Error(
      `Token refresh failed. HTTP ${response.status} ` +
      `${JSON.stringify(data)}`
    );
  }

  return data.access_token;
}

function todayYYYYMMDD() {
  return new Date().toISOString().slice(0, 10);
}

function uuidv4() {
  if (globalThis.crypto?.randomUUID) {
    return globalThis.crypto.randomUUID();
  }

  const { randomUUID } = require("crypto");
  return randomUUID();
}

// Instructions PDF loader.
// Returns an empty string when no instructions PDF is found.
function getInstructionsPdfBase64() {
  try {
    // Put the instructions PDF in one of these locations:
    // 1. Repository root: /return-instructions.pdf
    // 2. Public folder: /public/return-instructions.pdf

    const rootPath = path.join(
      process.cwd(),
      "return-instructions.pdf"
    );

    const publicPath = path.join(
      process.cwd(),
      "public",
      "return-instructions.pdf"
    );

    const pdfPath = fs.existsSync(rootPath)
      ? rootPath
      : fs.existsSync(publicPath)
      ? publicPath
      : null;

    if (!pdfPath) {
      return "";
    }

    return fs
      .readFileSync(pdfPath)
      .toString("base64");
  } catch {
    return "";
  }
}

function customerFromAddress(body) {
  // customerEmail is the newer form field.
  // email remains as a backward-compatible fallback.
  const customerEmail = String(
    body.customerEmail || body.email || ""
  ).trim();

  return {
    name: String(body.name || "").trim(),
    company_name: "",
    address_line1: String(body.address1 || "").trim(),
    address_line2: String(body.address2 || "").trim(),
    city: String(body.city || "").trim(),
    state_province: String(body.state || "").trim(),
    postal_code: String(body.zip || "").trim(),
    country_code: "US",
    phone: String(body.phone || "").trim(),
    email: customerEmail,
  };
}

function normalizeWeightOz(body) {
  // Prefer weightOz from the UI.
  // Fall back to weightLbs.
  // Default to 32 ounces.

  const oz = Number(body.weightOz);

  if (
    Number.isFinite(oz) &&
    (oz === 16 || oz === 32 || oz === 64)
  ) {
    return oz;
  }

  const lbs = Number(body.weightLbs);

  if (
    Number.isFinite(lbs) &&
    (lbs === 1 || lbs === 2 || lbs === 4)
  ) {
    return lbs * 16;
  }

  return 32;
}

// Wrap the raw 4x6 label PDF in a letter-size PDF.
// Falls back to the original label if wrapping fails.
async function wrapLabelInLetterPDF(labelBase64) {
  try {
    const labelBytes = Buffer.from(
      labelBase64,
      "base64"
    );

    const sourcePdf =
      await PDFDocument.load(labelBytes);

    const outputPdf =
      await PDFDocument.create();

    const sourcePage = sourcePdf.getPage(0);

    const embeddedPage =
      await outputPdf.embedPage(sourcePage);

    // 8.5 x 11 inches in PDF points
    const letterWidth = 612;
    const letterHeight = 792;

    const page = outputPdf.addPage([
      letterWidth,
      letterHeight,
    ]);

    // Lower number means a smaller printed label.
    const scale = 0.8;

    const scaledWidth =
      embeddedPage.width * scale;

    const scaledHeight =
      embeddedPage.height * scale;

    const x =
      (letterWidth - scaledWidth) / 2;

    const y =
      (letterHeight - scaledHeight) / 2;

    page.drawPage(embeddedPage, {
      x,
      y,
      xScale: scale,
      yScale: scale,
    });

    const finalBytes =
      await outputPdf.save();

    return Buffer.from(finalBytes)
      .toString("base64");
  } catch (error) {
    console.error(
      "wrapLabelInLetterPDF failed:",
      error
    );

    return labelBase64;
  }
}

module.exports = async (req, res) => {
  try {
    if (req.method !== "POST") {
      return json(res, 405, {
        ok: false,
        error: "Method Not Allowed",
      });
    }

    if (
      !CLIENT_ID ||
      !CLIENT_SECRET ||
      !REFRESH_TOKEN
    ) {
      return json(res, 500, {
        ok: false,
        error:
          "Missing env vars: SERA_CLIENT_ID, " +
          "SERA_CLIENT_SECRET, SERA_REFRESH_TOKEN.",
      });
    }

    const body =
      typeof req.body === "string"
        ? JSON.parse(req.body || "{}")
        : req.body || {};

    // Allows mail-label.js to call create-label.js
    // without creating a second SharePoint row.
    const skipLogging =
      body?.skipLogging === true;

    const isEngineeringReturn =
      String(body.returnPurpose || "").trim() === "Product Engineering Inspection";

    // Mirror the engineering form's shipping safety block server-side.
    // Other return workflows retain their existing behavior.
    if (isEngineeringReturn && (
      String(body.shippingSafety || "").trim() !==
        "No known hazard – suitable for approved standard return process" ||
      ["Battery overheating", "Battery swelling"].includes(
        String(body.issueSubcategory || "").trim()
      ) || String(body.troubleshootingStatus || "").trim() === "Safety escalation required"
    )) {
      return json(res, 400, {
        ok: false,
        error: "Shipping safety review required. Standard return label blocked.",
      });
    }

    if (isEngineeringReturn && ![16, 32, 64].includes(Number(body.weightOz))) {
      return json(res, 400, {
        ok: false,
        error: "Unsupported packed shipment weight. Select 16, 32 or 64 ounces.",
      });
    }

    // Agent email used for CC when an email is sent.
    const agentEmail = String(
      body.agentEmail || ""
    ).trim();

    const required = [
      "name",
      "address1",
      "city",
      "state",
      "zip",
      "phone",
      "deviceType",
    ];

    const missing = required.filter(
      (key) =>
        !String(body[key] || "").trim()
    );

    if (missing.length) {
      return json(res, 400, {
        ok: false,
        error:
          `Missing required fields: ` +
          `${missing.join(", ")}`,
      });
    }

    const from_address =
      customerFromAddress(body);

    if (
      !from_address.name ||
      !from_address.address_line1 ||
      !from_address.city ||
      !from_address.state_province ||
      !from_address.postal_code
    ) {
      return json(res, 400, {
        ok: false,
        error:
          "From address incomplete " +
          "(name, address, city, state, zip required).",
      });
    }

    /*
     * UPDATED SECTION
     *
     * Add the customer's full name to the warehouse
     * destination name on the printed USPS label.
     *
     * Example:
     * Return - John Smith
     * Lifeline America
     * 110 Southchase BLVD
     */
   const returnTo = {
  ...RETURN_TO_BASE,
  name: "Mike Tullo",
};

    // Weight comes from the Vercel dropdown.
    const weightOz =
      normalizeWeightOz(body);

    // All selected devices contain batteries.
    const containsBattery = true;
    const batteryFlag = "H";

    const hazmatType =
      "Lithium battery installed in equipment";

    const shippingRule =
      "Ground/surface only";

    const deviceSerial = String(
      body.deviceSerial || ""
    ).trim();

    const returnReason = String(
      body.returnReason || ""
    ).trim();

    // Internal reference only.
    // The official USPS hazmat marking comes from
    // advanced_options.special_handling.
    const reference1 = deviceSerial
      ? `${batteryFlag}-${deviceSerial}`
      : batteryFlag;

    const accessToken =
      await getAccessToken();

    const payload = {
      from_address,
      ship_from_address: from_address,
      sender_address: from_address,

      // Dynamic destination with customer name
      to_address: returnTo,
      return_address: returnTo,

      service_type:
        "usps_ground_advantage",

      ship_date: todayYYYYMMDD(),
      is_return_label: true,

      delivery_confirmation_type:
        "tracking",

      package: {
        packaging_type: "package",
        weight: weightOz,
        weight_unit: "ounce",
      },

      advanced_options: {
        is_pay_on_use: true,

        return_options: {
          outbound_label_id: "0",
        },

        special_handling: {
          special_contents_type:
            "hazardous_materials",

          fragile: false,
        },
      },

      label_options: {
        label_size: "4x6",
        label_format: "pdf",
        label_output_type: "base64",
      },

      references: {
        reference1,
        reference2: returnReason,

        printed_message1:
          "RESTRICTED ELECTRONIC DEVICE",

        printed_message2:
          "1 LI-ION BATTERY INSTALLED - NO LOOSE BATTERIES",
      },

      is_test_label: false,
    };

    const idempotencyKey = uuidv4();

    const labelResponse = await fetch(
      `${API_BASE.replace(/\/+$/, "")}/v1/labels`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          Authorization:
            `Bearer ${accessToken}`,
          "Idempotency-Key":
            idempotencyKey,
        },
        body: JSON.stringify(payload),
      }
    );

    const labelData =
      await labelResponse
        .json()
        .catch(() => null);

    if (!labelResponse.ok) {
      return json(
        res,
        labelResponse.status,
        {
          ok: false,
          error: "Label creation failed",
          httpStatus:
            labelResponse.status,
          details: labelData,
        }
      );
    }

    const trackingNumber =
      labelData.tracking_number || "";

    const maybeBase64 =
      labelData.labels?.[0]?.label_data ||
      labelData.label_data ||
      null;

    let finalLabelBase64 =
      maybeBase64;

    if (maybeBase64) {
      finalLabelBase64 =
        await wrapLabelInLetterPDF(
          maybeBase64
        );
    }

    if (!finalLabelBase64) {
      const labelHref =
        labelData.labels?.[0]?.href || "";

      if (labelHref) {
        const fileResponse = await fetch(
          labelHref,
          {
            headers: {
              Authorization:
                `Bearer ${accessToken}`,
            },
          }
        );

        if (!fileResponse.ok) {
          return json(res, 500, {
            ok: false,
            error:
              "Label created but fetching label PDF " +
              `failed. HTTP ${fileResponse.status}`,
          });
        }

        const buffer = Buffer.from(
          await fileResponse.arrayBuffer()
        );

        const fetchedBase64 =
          buffer.toString("base64");

        finalLabelBase64 =
          await wrapLabelInLetterPDF(
            fetchedBase64
          );
      }
    }

    // SharePoint logging is optional.
    let sheetsLogged = null;
    let engineeringLogged = null;

    if (!skipLogging) {
      // Include email attachments only when the
      // customer email is provided.
      const shouldEmail = Boolean(
        from_address.email
      );

      const instructionsBase64 =
        shouldEmail
          ? getInstructionsPdfBase64()
          : "";

      const sheetsPayload = {
        request_id: idempotencyKey,
        source: "Lifeline Email",
        created_at_iso:
          new Date().toISOString(),

        customer_name:
          from_address.name,

        customer_email:
          from_address.email,

        agent_email:
          agentEmail,

        customer_phone:
          from_address.phone,

        from_address1:
          from_address.address_line1,

        from_address2:
          from_address.address_line2,

        from_city:
          from_address.city,

        from_state:
          from_address.state_province,

        from_zip:
          from_address.postal_code,

        device_type:
          String(body.deviceType || ""),

        device_serial:
          deviceSerial,

        return_reason:
          returnReason,

        weight_oz:
          weightOz,

        // Battery and hazmat fields
        battery_flag:
          batteryFlag,

        contains_battery:
          containsBattery,

        hazmat_type:
          hazmatType,

        shipping_rule:
          shippingRule,

        // Battery configuration for audit/reporting
        battery_configuration:
          "1 lithium-ion battery installed in equipment",

        loose_batteries:
          false,

        // Audit fields showing what was sent to SERA
        sera_special_contents_type:
          "hazardous_materials",

        sera_special_handling_fragile:
          false,

        service_type:
          labelData.service_type ||
          "usps_ground_advantage",

        tracking_number:
          trackingNumber,

        label_id:
          labelData.label_id || "",

        postage_total_usd:
          labelData?.shipment_cost
            ?.total_amount ?? null,

        // Use wrapped PDF for email attachment
        label_pdf_base64:
          shouldEmail
            ? finalLabelBase64 || ""
            : "",

        label_pdf_filename:
          shouldEmail
            ? "usps-return-label-letter.pdf"
            : "",

        instructions_pdf_base64:
          shouldEmail
            ? instructionsBase64
            : "",

        instructions_pdf_filename:
          shouldEmail
            ? "Return-Instructions.pdf"
            : "",

        status: "Created",
      };

      // Keep the existing payload exactly as before. The separate engineering
      // flow receives only inspection data and shared identifiers, no customer
      // name/address/email/phone or PDF attachments.
      const engineeringPayload = isEngineeringReturn ? {
        requestId: sheetsPayload.request_id,
        trackingNumber,
        labelId: sheetsPayload.label_id,
        returnDate: sheetsPayload.created_at_iso,
        returnPurpose: String(body.returnPurpose || ""),
        agentEmail,
        caseId: String(body.caseId || ""),
        deviceType: String(body.deviceType || ""),
        deviceModel: String(body.deviceModel || ""),
        deviceSerial,
        deviceCondition: String(body.deviceCondition || ""),
        issueCategory: String(body.issueCategory || ""),
        issueSubcategory: String(body.issueSubcategory || ""),
        affectedComponent: String(body.affectedComponent || ""),
        failureFrequency: String(body.failureFrequency || ""),
        physicalCondition: String(body.physicalCondition || ""),
        failureVerification: String(body.failureVerification || ""),
        troubleshootingStatus: String(body.troubleshootingStatus || ""),
        returnContents: String(body.returnContents || ""),
        shippingSafety: String(body.shippingSafety || ""),
        weightOz,
        returnReason,
        inspectionNotes: String(body.inspectionNotes || ""),
        inspectionStatus: "Awaiting Return",
      } : null;

      // Independent calls; no duplicate label creation or automatic retries.
      [sheetsLogged, engineeringLogged] = await Promise.all([
        postToSheets(SHEETS_WEBHOOK_URL, sheetsPayload),
        engineeringPayload
          ? postToEngineering(engineeringPayload)
          : Promise.resolve(null),
      ]);
    }

    if (finalLabelBase64) {
      return json(res, 200, {
        ok: true,
        trackingNumber,

        filename:
          "usps-return-label-letter.pdf",

        mimeType:
          "application/pdf",

        labelData:
          finalLabelBase64,

        sheetsLogged,
        engineeringLogged,
        requestId: idempotencyKey,

        batteryFlag,
        containsBattery,
        hazmatType,
        shippingRule,

        batteryConfiguration:
          "1 lithium-ion battery installed in equipment",

        looseBatteries:
          false,

        seraSpecialContentsType:
          "hazardous_materials",
      });
    }

    return json(res, 500, {
      ok: false,

      error:
        "Label created but no label data returned " +
        "(unexpected response shape).",

      raw: labelData,
      sheetsLogged,
      engineeringLogged,
      requestId: idempotencyKey,
    });
  } catch (error) {
    return json(res, 500, {
      ok: false,
      error: String(error),
    });
  }
};
