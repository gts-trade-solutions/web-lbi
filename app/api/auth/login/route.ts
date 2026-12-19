import bcrypt from "bcryptjs";
import pool from "../../../../lib/db";
import { makeAuthCookieHeader, signToken } from "../../../../lib/auth";
import { logActivity } from "../../../../lib/activityLog";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

type LoginBody = {
  email?: string;
  password?: string;
};

type UserRow = {
  id: string;
  email: string;
  name: string | null;
  role: string | null;
  password_hash: string | null;
  password: string | null;
};

export async function POST(request: Request) {
  try {
    const { email: rawEmail, password } = (await request.json().catch(() => ({}))) as LoginBody;
    const email = String(rawEmail || "").trim().toLowerCase();
    const plainPassword = String(password || "");

    console.log("[auth/login] MYSQL env check:", {
      host: Boolean(process.env.MYSQL_HOST),
      port: Boolean(process.env.MYSQL_PORT),
      user: Boolean(process.env.MYSQL_USER),
      database: Boolean(process.env.MYSQL_DATABASE),
      passwordExists: Boolean(process.env.MYSQL_PASSWORD),
    });

    if (!email || !plainPassword) {
      // Name the field that is actually empty. "Email and password are
      // required" left the user guessing which one they had missed.
      const missing = !email && !plainPassword
        ? "Enter your email address and password."
        : !email
          ? "Enter your email address."
          : "Enter your password.";
      return Response.json({ error: missing }, { status: 400 });
    }

    const [columnRows] = await pool.query("SHOW COLUMNS FROM users");
    const columnSet = new Set(
      (Array.isArray(columnRows) ? columnRows : []).map((row) =>
        String((row as Record<string, unknown>)?.Field || "").toLowerCase()
      )
    );

    const hasRole = columnSet.has("role");
    const hasPasswordHash = columnSet.has("password_hash");
    const hasPassword = columnSet.has("password");

    const [rows] = await pool.query(
      `SELECT id, email, name, ${
        hasRole ? "role" : "NULL AS role"
      }, ${
        hasPasswordHash ? "password_hash" : "NULL AS password_hash"
      }, ${
        hasPassword ? "password" : "NULL AS password"
      } FROM users WHERE email = ? LIMIT 1`,
      [email]
    );

    const user = Array.isArray(rows) && rows.length > 0 ? (rows[0] as UserRow) : null;
    console.log("[auth/login] user found:", Boolean(user));

    if (!user) {
      await logActivity(request, {
        action: "login_failed",
        actorEmail: email,
        details: { reason: "unknown email" },
      });
      // Say that the EMAIL is the problem. The old message blamed the email
      // and the password together, so a user with a typo in their address
      // retyped their password over and over and never got in.
      return Response.json(
        { error: "No account found for this email address. Check the spelling, or ask your administrator." },
        { status: 401 }
      );
    }

    const hashToCompare =
      (hasPasswordHash ? user.password_hash : null) ||
      (hasPassword ? user.password : null) ||
      null;
    console.log("[auth/login] password hash exists:", Boolean(hashToCompare));

    if (!hashToCompare) {
      // The account is real but no password was ever set on it. Telling this
      // user to check their password is useless - no password can ever work.
      await logActivity(request, {
        action: "login_failed",
        actorId: user.id,
        actorEmail: user.email,
        details: { reason: "account has no password set" },
      });
      return Response.json(
        { error: "This account has no password set yet. Ask your administrator to set one for you." },
        { status: 401 }
      );
    }

    const passwordOk = await bcrypt.compare(plainPassword, hashToCompare);
    console.log("[auth/login] bcrypt compare:", passwordOk ? "passed" : "failed");

    if (!passwordOk) {
      await logActivity(request, {
        action: "login_failed",
        actorId: user.id,
        actorEmail: user.email,
        details: { reason: "wrong password" },
      });
      return Response.json(
        { error: "Wrong password. Check your password and try again." },
        { status: 401 }
      );
    }

    const safeUser = {
      id: user.id,
      email: user.email,
      name: user.name,
      role: user.role || "user",
    };

    const token = signToken(safeUser);
    const cookieHeader = makeAuthCookieHeader(token);

    // AUDIT: successful login — who opened the app, when, from which IP.
    await logActivity(request, {
      action: "login",
      actorId: user.id,
      actorEmail: user.email,
      details: { name: user.name || null, role: safeUser.role },
    });

    return new Response(
      JSON.stringify({
        user: safeUser,
        token,
      }),
      {
        status: 200,
        headers: {
          "Content-Type": "application/json",
          "Set-Cookie": cookieHeader,
        },
      }
    );
  } catch (error) {
    console.error("[auth/login] error:", error);
    return Response.json(
      { error: "The server could not sign you in. Try again, and tell your administrator if it keeps happening." },
      { status: 500 }
    );
  }
}
