import crypto from "crypto";
import { NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

const SECRET_SALT = "TN-DEV-JPG-PDF-EXCEL-2026";

const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL!,
  process.env.SUPABASE_SERVICE_ROLE_KEY!
);

function expectedKeyForMachine(machineId: string): string {
  const digest = crypto
    .createHash("sha256")
    .update(`${machineId.trim()}:${SECRET_SALT}`, "utf8")
    .digest("hex")
    .toUpperCase();
  return `TNDEV-${digest.slice(0, 4)}-${digest.slice(4, 8)}-${digest.slice(8, 12)}-${digest.slice(12, 16)}`;
}

export async function POST(req: Request) {
  try {
    const { key, machine_id } = await req.json();

    if (!key || !machine_id) {
      return NextResponse.json(
        { valid: false, error: "License key and machine ID are required." },
        { status: 400 }
      );
    }

    const normalizedKey = String(key).trim().toUpperCase();
    const expectedKey = expectedKeyForMachine(String(machine_id));

    const { data: license } = await supabase
      .from("pdf_excel_licenses")
      .select("*")
      .eq("license_key", normalizedKey)
      .maybeSingle();

    if (!license) {
      if (normalizedKey !== expectedKey) {
        return NextResponse.json(
          { valid: false, error: "Invalid license key." },
          { status: 403 }
        );
      }

      // Auto-register valid hardware-signed key in Supabase
      await supabase.from("pdf_excel_licenses").insert({
        license_key: normalizedKey,
        machine_id: String(machine_id),
        plan: "1 Year",
        is_active: true,
        activated_at: new Date().toISOString(),
      });

      return NextResponse.json({
        valid: true,
        plan: "1 Year",
        expires_at: null,
      });
    }

    if (!license.is_active) {
      return NextResponse.json(
        { valid: false, error: "This license key has been deactivated." },
        { status: 403 }
      );
    }

    if (license.expires_at && new Date(license.expires_at) < new Date()) {
      return NextResponse.json(
        { valid: false, error: "This license key has expired." },
        { status: 403 }
      );
    }

    if (license.machine_id && license.machine_id !== machine_id) {
      return NextResponse.json(
        { valid: false, error: "This key is already activated on another PC." },
        { status: 403 }
      );
    }

    if (!license.machine_id) {
      await supabase
        .from("pdf_excel_licenses")
        .update({
          machine_id,
          activated_at: new Date().toISOString(),
        })
        .eq("id", license.id);
    }

    return NextResponse.json({
      valid: true,
      plan: license.plan || "1 Year",
      expires_at: license.expires_at,
    });
  } catch {
    return NextResponse.json(
      { valid: false, error: "Server error during activation." },
      { status: 500 }
    );
  }
}
