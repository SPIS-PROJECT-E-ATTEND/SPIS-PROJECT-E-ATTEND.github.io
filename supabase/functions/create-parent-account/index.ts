import { createClient } from "https://esm.sh/@supabase/supabase-js@2";

const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers":
    "authorization, x-client-info, apikey, content-type",
};

Deno.serve(async (request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }

  try {
    const supabaseUrl = Deno.env.get("SUPABASE_URL");
    const serviceRoleKey = Deno.env.get(
      "SUPABASE_SERVICE_ROLE_KEY"
    );

    if (!supabaseUrl || !serviceRoleKey) {
      throw new Error("Supabase server configuration is missing.");
    }

    const authorization =
      request.headers.get("Authorization");
    if (!authorization) {
      throw new Error("Authorization required.");
    }

    const userClient = createClient(
      supabaseUrl,
      Deno.env.get("SUPABASE_ANON_KEY") || serviceRoleKey,
      {
        global: {
          headers: {
            Authorization: authorization,
          },
        },
      }
    );
    const {
      data: { user },
      error: userError,
    } = await userClient.auth.getUser();

    if (userError || !user) {
      throw new Error("Invalid administrator session.");
    }

    const body = await request.json();
    const studentLrn = String(
      body.student_lrn || ""
    ).trim();
    const parentUsername = String(
      body.parent_username || ""
    )
      .trim()
      .toLowerCase();
    const temporaryPassword = String(
      body.temporary_password || ""
    );

    if (
      !studentLrn ||
      !parentUsername ||
      temporaryPassword.length < 6
    ) {
      throw new Error("Invalid parent account details.");
    }

    const adminClient = createClient(
      supabaseUrl,
      serviceRoleKey
    );
    const { data: student, error: studentError } =
      await adminClient
        .from("students")
        .select("id")
        .eq("user_id", user.id)
        .eq("lrn", studentLrn)
        .maybeSingle();

    if (studentError || !student) {
      throw new Error(
        "The student record could not be verified."
      );
    }

    const email =
      `${parentUsername}@parent.project-e-attend.local`;
    const { data: created, error: createError } =
      await adminClient.auth.admin.createUser({
        email,
        password: temporaryPassword,
        email_confirm: true,
        app_metadata: {
          role: "parent",
        },
        user_metadata: {
          username: parentUsername,
          student_lrn: studentLrn,
        },
      });

    if (createError || !created.user) {
      throw new Error(
        createError?.message ||
          "Unable to create the parent account."
      );
    }

    const { error: updateError } = await adminClient
      .from("students")
      .update({
        parent_user_id: created.user.id,
        parent_username: parentUsername,
      })
      .eq("id", student.id);

    if (updateError) throw updateError;

    return new Response(
      JSON.stringify({
        parent_user_id: created.user.id,
        parent_username: parentUsername,
        temporary_password: temporaryPassword,
      }),
      {
        headers: {
          ...corsHeaders,
          "Content-Type": "application/json",
        },
      }
    );
  } catch (error) {
    return new Response(
      JSON.stringify({
        error:
          error instanceof Error
            ? error.message
            : "Unable to create parent account.",
      }),
      {
        status: 400,
        headers: {
          ...corsHeaders,
          "Content-Type": "application/json",
        },
      }
    );
  }
});
