"use client";

import Link from "next/link";
import { useRouter } from "next/navigation";
import { useEffect, useState, type FormEvent } from "react";

/** Two steps: send a code to the email, then enter the code and a new password. */
function ForgotPasswordForm({ onBack, onDone }: { onBack: () => void; onDone: () => void }) {
  const [step, setStep] = useState<"email" | "code">("email");
  const [email, setEmail] = useState("");
  const [message, setMessage] = useState("");
  const [notice, setNotice] = useState("");
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [isSigningIn, setIsSigningIn] = useState(false);

  async function post(url: string, body: Record<string, unknown>) {
    const response = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
    const result = (await response.json().catch(() => ({}))) as { error?: string; message?: string };
    if (!response.ok) throw new Error(result.error ?? "Something went wrong. Please try again.");
    return result;
  }

  async function sendCode(event?: FormEvent<HTMLFormElement>) {
    event?.preventDefault();
    if (event && !event.currentTarget.reportValidity()) return;
    setMessage("");
    setIsSubmitting(true);
    try {
      const result = await post("/api/auth/forgot", { email });
      setNotice(result.message ?? "Check your inbox for a 6-digit code.");
      setStep("code");
    } catch (error) {
      setMessage(error instanceof Error ? error.message : "Could not send the code.");
    } finally {
      setIsSubmitting(false);
    }
  }

  async function resetPassword(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const form = event.currentTarget;
    if (!form.reportValidity()) return;
    const data = new FormData(form);
    if (data.get("password") !== data.get("confirm")) {
      setMessage("The two passwords don't match.");
      return;
    }
    setMessage("");
    setIsSubmitting(true);
    try {
      await post("/api/auth/reset", { email, code: data.get("code"), password: data.get("password") });
      // The code is used up now: keep the form locked while the dashboard opens.
      setIsSigningIn(true);
      setNotice("Password changed. Opening your dashboard…");
      onDone();
    } catch (error) {
      setMessage(error instanceof Error ? error.message : "Could not reset the password.");
      setIsSubmitting(false);
    }
  }

  if (step === "email") {
    return (
      <form className="form" noValidate onSubmit={sendCode}>
        <div className="field">
          <label className="field-label" htmlFor="reset-email">CampnAi email</label>
          <input
            id="reset-email"
            type="email"
            autoComplete="email"
            placeholder="you@campnai.com"
            value={email}
            onChange={(event) => setEmail(event.target.value)}
            required
          />
        </div>
        <div className="form-options">
          <button type="button" className="text-link link-button" onClick={onBack}>Back to sign in</button>
        </div>
        <button className="submit-button" type="submit" disabled={isSubmitting}>
          <span>{isSubmitting ? "Sending…" : "Send code"}</span>
        </button>
        <p className="form-message" role="alert" aria-live="polite">{message}</p>
      </form>
    );
  }

  return (
    <form className="form" noValidate onSubmit={resetPassword}>
      <p className="form-notice" role="status">{notice}</p>
      <div className="field">
        <label className="field-label" htmlFor="reset-code">6-digit code</label>
        <input
          id="reset-code"
          name="code"
          inputMode="numeric"
          autoComplete="one-time-code"
          placeholder="123456"
          pattern="\s*\d{3}\s*\d{3}\s*"
          maxLength={7}
          required
        />
      </div>
      <div className="field">
        <label className="field-label" htmlFor="reset-password">New password</label>
        <div className="input-wrap">
          <input
            className="password-input"
            id="reset-password"
            name="password"
            type="password"
            autoComplete="new-password"
            placeholder="At least 12 characters"
            minLength={12}
            required
          />
          <PasswordToggle inputId="reset-password" />
        </div>
      </div>
      <div className="field">
        <label className="field-label" htmlFor="reset-confirm">Confirm new password</label>
        <input
          className="password-input"
          id="reset-confirm"
          name="confirm"
          type="password"
          autoComplete="new-password"
          placeholder="Type it again"
          minLength={12}
          required
        />
      </div>
      <div className="form-options">
        <button type="button" className="text-link link-button" onClick={() => void sendCode()} disabled={isSubmitting || isSigningIn}>
          Send a new code
        </button>
        <button type="button" className="text-link link-button" onClick={onBack}>Back to sign in</button>
      </div>
      <button className="submit-button" type="submit" disabled={isSubmitting || isSigningIn}>
        <span>{isSigningIn ? "Signing you in…" : isSubmitting ? "Checking code…" : "Reset password and sign in"}</span>
      </button>
      <p className="form-message" role="alert" aria-live="polite">{message}</p>
    </form>
  );
}

export default function Home() {
  const router = useRouter();

  // Load the dashboard in the background so it opens quickly after signing in.
  useEffect(() => {
    router.prefetch("/dashboard");
  }, [router]);
  const [message, setMessage] = useState("");
  const [authMode, setAuthMode] = useState<"signin" | "signup" | "forgot">("signin");
  const [isSubmitting, setIsSubmitting] = useState(false);

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const form = event.currentTarget;

    if (!form.reportValidity()) {
      return;
    }

    const data = new FormData(form);
    setMessage("");
    setIsSubmitting(true);

    try {
      const response = await fetch(authMode === "signin" ? "/api/auth/login" : "/api/auth/signup", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          email: data.get("email"),
          password: data.get("password"),
        }),
      });
      const result = (await response.json()) as { error?: string };

      if (!response.ok) {
        setMessage(result.error ?? "Unable to sign in. Please try again.");
        setIsSubmitting(false);
        return;
      }

      // Signed in: keep the button busy until the dashboard has opened.
      router.push("/dashboard");
    } catch {
      setMessage("Could not reach the sign-in service. Check your connection.");
      setIsSubmitting(false);
    }
  }

  return (
    <div className="page">
      <header className="topbar">
        <Link
          className="brand"
          href="/"
          aria-label="CampnAi sign-in"
        >
          <BrandMark />
          <span className="brand-name">CampnAi</span>
        </Link>
        <p className="topbar-note">Employee access · @campnai.com accounts</p>
      </header>

      <main className="main">
        <section className="intro" aria-labelledby="intro-title">
          <p className="eyebrow">Influence, intelligently amplified</p>
          <h1 id="intro-title">Make every creator collaboration count.</h1>
          <p className="intro-copy">
            Sign in to explore campaign data, upload a CSV, and find the
            information your team needs.
          </p>
          <div className="proof-card" aria-label="CampnAi campaign highlights">
            <p className="proof-label">Campaigns built to move</p>
            <div className="proof-metrics">
              <div className="metric">
                <strong>2.5L+</strong>
                <span>creators mapped</span>
              </div>
              <div className="metric">
                <strong>₹0.47</strong>
                <span>average CPV</span>
              </div>
              <div className="metric">
                <strong>25%</strong>
                <span>lower cost</span>
              </div>
            </div>
          </div>
        </section>

        <section className="auth-card" aria-labelledby="form-title">
          <h2 id="form-title">
            {authMode === "signin" ? "Welcome back" : authMode === "signup" ? "Create your account" : "Reset your password"}
          </h2>
          <p className="card-subtitle">
            {authMode === "signin"
              ? "Sign in with your account or the shared team login."
              : authMode === "signup"
                ? "Use your @campnai.com email to get your own workspace."
                : "We'll email a 6-digit code to your @campnai.com address."}
          </p>

          {authMode === "forgot" ? (
            <ForgotPasswordForm
              onBack={() => { setAuthMode("signin"); setMessage(""); }}
              onDone={() => router.push("/dashboard")}
            />
          ) : (<>

          <div className="tabs" role="tablist" aria-label="Account access">
            <button type="button" className="tab" role="tab" aria-selected={authMode === "signin"} onClick={() => { setAuthMode("signin"); setMessage(""); }}>
              Sign in
            </button>
            <button type="button" className="tab" role="tab" aria-selected={authMode === "signup"} onClick={() => { setAuthMode("signup"); setMessage(""); }}>
              Sign up
            </button>
          </div>
          <form
            className="form"
            id="auth-form"
            noValidate
            onSubmit={handleSubmit}
          >
            <div className="field">
              <label className="field-label" htmlFor="email">
                CampnAi email
              </label>
              <input
                id="email"
                name="email"
                type="email"
                autoComplete={authMode === "signin" ? "username" : "email"}
                placeholder="you@campnai.com"
                required
              />
            </div>

            <div className="field">
              <label className="field-label" htmlFor="password">
                {authMode === "signin" ? "Password" : "Create password"}
              </label>
              <div className="input-wrap">
                <input
                  className="password-input"
                  id="password"
                  name="password"
                  type="password"
                  autoComplete={authMode === "signin" ? "current-password" : "new-password"}
                  placeholder={authMode === "signin" ? "Enter your password" : "At least 12 characters"}
                  minLength={authMode === "signin" ? 8 : 12}
                  required
                />
                <PasswordToggle inputId="password" />
              </div>
            </div>

            <div className="form-options">
              {authMode === "signin" ? (
                <button type="button" className="text-link link-button" onClick={() => { setAuthMode("forgot"); setMessage(""); }}>
                  Forgot password?
                </button>
              ) : (
                <span className="remember">For CampnAi employees</span>
              )}
              {authMode === "signin" && <a
                className="text-link"
                href="mailto:hello@campnai.com?subject=Team%20account%20access"
              >
                Need access?
              </a>}
            </div>

            <button
              className="submit-button"
              type="submit"
              disabled={isSubmitting}
            >
              <span>{isSubmitting ? (authMode === "signin" ? "Signing in…" : "Creating account…") : authMode === "signin" ? "Sign in" : "Create account"}</span>
              {!isSubmitting && authMode === "signin" && <ArrowIcon />}
            </button>
            <p className="form-message" role="alert" aria-live="polite">
              {message}
            </p>
          </form>
          </>)}

          <p className="terms">
            The team login opens the shared team workspace. Accounts you create get their own private workspace.
          </p>
        </section>
      </main>

      <footer className="footer">
        <span>© 2026 CampnAi</span>
        <nav className="footer-links" aria-label="Footer">
          <a href="mailto:hello@campnai.com">Contact</a>
        </nav>
      </footer>
    </div>
  );
}

function BrandMark() {
  return (
    <svg
      className="brand-mark"
      viewBox="0 0 44 44"
      fill="none"
      aria-hidden="true"
    >
      <path d="M5 8 39 3 26 40 20 24 5 8Z" fill="#17264A" />
      <path d="m5 8 21 16-6 0L5 8Z" fill="#6577A7" />
      <path d="m26 24 13-21-19 21 6 0Z" fill="#9BA9CB" />
    </svg>
  );
}

function PasswordToggle({ inputId }: { inputId: string }) {
  const [visible, setVisible] = useState(false);

  return (
    <button
      className="password-toggle"
      type="button"
      aria-controls={inputId}
      aria-label={`${visible ? "Hide" : "Show"} password`}
      onClick={() => {
        const input = document.getElementById(inputId);
        if (input instanceof HTMLInputElement) {
          input.type = visible ? "password" : "text";
          setVisible(!visible);
        }
      }}
    >
      {visible ? "Hide" : "Show"}
    </button>
  );
}

function ArrowIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path
        d="M4.25 10h11.5m-4.5-4.5 4.5 4.5-4.5 4.5"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}
