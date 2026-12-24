
import { useState, useEffect } from "react";
import axios from "axios";
import { useIsAuthenticated, useMsal } from "@azure/msal-react";
import { InteractionRequiredAuthError } from "@azure/msal-browser";
import { loginRequest, apiRequest } from "./auth/authConfig";
import "./App.css";

// Backend API URL.
const API_URL = "https://entra-login-api-akshay-cfaed8argxepavcw.indiasouthcentral-01.azurewebsites.net";

// Chatbot configuration for local testing.
const CHATBOT_SCRIPT_URL = "https://chat-test-fawn.vercel.app/chatbot.js";
const CHATBOT_PUBLIC_ID = "ddfac0db-e2a4-4996-8773-f193edf7a07b";

function App() {
  const { instance, accounts } = useMsal();
  const isAuthenticated = useIsAuthenticated();

  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [profile, setProfile] = useState(null);

  const account = instance.getActiveAccount() || accounts[0];

  // Load the chatbot widget on the customer website.
  useEffect(() => {
    // Create the chatbot script element.
    const script = document.createElement("script");

    // Load the standalone widget from the chatbot application.
    script.src = CHATBOT_SCRIPT_URL;
    script.async = true;

    // Pass the chatbot's Public ID to the widget.
    script.dataset.chatbotId = CHATBOT_PUBLIC_ID;

    // Add the script to the website.
    document.body.appendChild(script);

    // Remove the script when this component unmounts.
    return () => {
      script.remove();
    };
  }, []);

  // 1. Microsoft Login
  const handleLogin = async () => {
    setLoading(true);
    setError("");
    setProfile(null);

    try {
      await instance.loginRedirect(loginRequest);
    } catch (err) {
      console.error("Login failed:", err);
      setError(err.message || "Microsoft login failed.");
      setLoading(false);
    }
  };

  // 2. Get API Access Token and Call Backend
  const handleGetProfile = async () => {
    if (!account) {
      setError("No Microsoft account found. Please sign in again.");
      return;
    }

    setLoading(true);
    setError("");
    setProfile(null);

    try {
      let tokenResponse;

      try {
        tokenResponse = await instance.acquireTokenSilent({
          ...apiRequest,
          account,
        });
      } catch (silentError) {
        if (silentError instanceof InteractionRequiredAuthError) {
          tokenResponse = await instance.acquireTokenPopup({
            ...apiRequest,
            account,
          });
        } else {
          throw silentError;
        }
      }

      const response = await axios.get(`${API_URL}/api/profile`, {
        headers: {
          Authorization: `Bearer ${tokenResponse.accessToken}`,
        },
      });

      setProfile(response.data);
    } catch (err) {
      console.error("API request failed:", err);

      if (err.response?.status === 401) {
        setError("Unauthorized: The API rejected your access token.");
      } else if (err.response?.status === 403) {
        setError("Forbidden: You do not have permission to access this API.");
      } else {
        setError(
          err.response?.data?.message ||
          err.message ||
          "Unable to connect to the backend."
        );
      }
    } finally {
      setLoading(false);
    }
  };

  // 3. Microsoft Logout
  const handleLogout = async () => {
    setLoading(true);
    setError("");
    setProfile(null);

    try {
      await instance.logoutRedirect({
        account,
      });
    } catch (err) {
      console.error("Logout failed:", err);
      setError(err.message || "Unable to sign out.");
      setLoading(false);
    }
  };

  // 4. Application UI
  return (
    <div className="app-container">
      <div className="login-card">

        <h1>Microsoft Entra Login</h1>

        <p>Sign in using your organization account.</p>

        {!isAuthenticated ? (
          <button onClick={handleLogin} disabled={loading}>
            {loading ? "Connecting to Microsoft..." : "Sign in with Microsoft"}
          </button>
        ) : (
          <div className="user-section">

            <h2>Welcome, {account?.name || account?.username}</h2>

            <p>
              <strong>Email:</strong> {account?.username}
            </p>

            <button onClick={handleGetProfile} disabled={loading}>
              {loading ? "Checking API..." : "Access Protected API"}
            </button>

            <button onClick={handleLogout} disabled={loading}>
              Sign Out
            </button>

          </div>
        )}

        {profile && (
          <div className="backend-response">
            <h3>Backend Response</h3>

            <p>{profile.message}</p>

            <h4>Microsoft Entra ID Claims</h4>

            <pre
              style={{
                textAlign: "left",
                background: "#f3f4f6",
                color: "#111827",
                padding: "15px",
                borderRadius: "8px",
                overflowX: "auto",
                fontSize: "12px",
                maxHeight: "400px",
                overflowY: "auto",
              }}
            >
              {JSON.stringify(profile.claims, null, 2)}
            </pre>
          </div>
        )}

        {error && (
          <div
            role="alert"
            style={{
              marginTop: "20px",
              padding: "12px",
              background: "#fee2e2",
              color: "#b91c1c",
              borderRadius: "8px",
              fontSize: "13px",
              overflowWrap: "anywhere",
            }}
          >
            {error}
          </div>
        )}

        <div className="login-footer">
          Protected by Microsoft Identity Platform
        </div>

      </div>
    </div>
  );
}

export default App;

