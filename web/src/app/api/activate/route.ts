import { NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL!,
  process.env.SUPABASE_SERVICE_ROLE_KEY!
);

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

    const { data: license, error } = await supabase
      .from("pdf_excel_licenses")
      .select("*")
      .eq("license_key", normalizedKey)
      .single();

    if (error || !license) {
      return NextResponse.json(
        { valid: false, error: "Invalid license key." },
        { status: 403 }
      );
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
