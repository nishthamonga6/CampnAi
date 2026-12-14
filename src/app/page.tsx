"use client";

import { useRouter } from "next/navigation";
import { useState, type FormEvent } from "react";

export default function Home() {
  const router = useRouter();
  const [message, setMessage] = useState("");
  const [isSigningIn, setIsSigningIn] = useState(false);

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const form = event.currentTarget;

    if (!form.reportValidity()) {
      return;
    }

    const data = new FormData(form);
    setMessage("");
    setIsSigningIn(true);

    try {
      const response = await fetch("/api/auth/login", {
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
        return;
      }

      router.push("/dashboard");
    } catch {
      setMessage("Could not reach the sign-in service. Check your connection.");
    } finally {
      setIsSigningIn(false);
    }
  }

  return (
    <div className="page">
      <header className="topbar">
        <a
          className="brand"
          href="https://www.campnai.com/"
          aria-label="CampnAI home"
        >
          <BrandMark />
          <span className="brand-name">CampnAI</span>
        </a>
        <p className="topbar-note">Employee access · Shared team account</p>
      </header>

      <main className="main">
        <section className="intro" aria-labelledby="intro-title">
          <p className="eyebrow">Influence, intelligently amplified</p>
          <h1 id="intro-title">Make every creator collaboration count.</h1>
          <p className="intro-copy">
            Sign in to explore campaign data, upload a CSV, and find the
            information your team needs.
          </p>
          <div className="proof-card" aria-label="CampnAI campaign highlights">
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
          <h2 id="form-title">Welcome back</h2>
          <p className="card-subtitle">
            Sign in with the temporary credentials shared with your team.
          </p>

          <form
            className="form"
            id="auth-form"
            noValidate
            onSubmit={handleSubmit}
          >
            <div className="field">
              <label className="field-label" htmlFor="email">
                Team email
              </label>
              <input
                id="email"
                name="email"
                type="email"
                autoComplete="username"
                placeholder="team@campnai.com"
                required
              />
            </div>

            <div className="field">
              <label className="field-label" htmlFor="password">
                Password
              </label>
              <div className="input-wrap">
                <input
                  className="password-input"
                  id="password"
                  name="password"
                  type="password"
                  autoComplete="current-password"
                  placeholder="Enter your team password"
                  minLength={8}
                  required
                />
                <PasswordToggle inputId="password" />
              </div>
            </div>

            <div className="form-options">
              <span className="remember">For CampnAI employees</span>
              <a
                className="text-link"
                href="mailto:hello@campnai.com?subject=Team%20account%20access"
              >
                Need access?
              </a>
            </div>

            <button
              className="submit-button"
              type="submit"
              disabled={isSigningIn}
            >
              <span>{isSigningIn ? "Signing in…" : "Sign in"}</span>
              {!isSigningIn && <ArrowIcon />}
            </button>
            <p className="form-message" role="alert" aria-live="polite">
              {message}
            </p>
          </form>

          <p className="terms">
            This is a shared temporary team login. Don&apos;t use it for
            sensitive or personal accounts.
          </p>
        </section>
      </main>

      <footer className="footer">
        <span>© 2026 CampnAI</span>
        <nav className="footer-links" aria-label="Footer">
          <a href="mailto:hello@campnai.com">Contact</a>
          <a href="https://www.campnai.com/" target="_blank" rel="noreferrer">
            Visit campnai.com
          </a>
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
