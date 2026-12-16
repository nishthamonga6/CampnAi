"use client";

import Link from "next/link";
import { useRouter } from "next/navigation";
import { useState, type FormEvent } from "react";

export default function Home() {
  const router = useRouter();
  const [message, setMessage] = useState("");
  const [authMode, setAuthMode] = useState<"signin" | "signup">("signin");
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
      const result = (await response.json()) as { error?: string; message?: string };

      if (!response.ok) {
        setMessage(result.error ?? "Unable to sign in. Please try again.");
        return;
      }

      if (authMode === "signup") {
        setMessage(result.message ?? "Check your inbox for an email verification link.");
      } else {
        router.push("/dashboard");
      }
    } catch {
      setMessage("Could not reach the sign-in service. Check your connection.");
    } finally {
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
        <p className="topbar-note">Secure accounts for @campnai.com</p>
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
          <h2 id="form-title">{authMode === "signin" ? "Welcome back" : "Create your account"}</h2>
          <p className="card-subtitle">
            {authMode === "signin"
              ? "Sign in to your CampnAi workspace."
              : "Use your @campnai.com email. We'll send a link to verify it's yours."}
          </p>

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
              <span className="remember">{authMode === "signin" ? "For CampnAi employees" : "Email verification required"}</span>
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
              <span>{isSubmitting ? "Please wait…" : authMode === "signin" ? "Sign in" : "Create account"}</span>
              {!isSubmitting && authMode === "signin" && <ArrowIcon />}
            </button>
            <p className="form-message" role="alert" aria-live="polite">
              {message}
            </p>
          </form>

          <p className="terms">
            Your personal uploads and AI chat are private. Main shared files are available in My workspace; edits to those files update Main for everyone.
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
