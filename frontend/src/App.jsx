
import { useState } from "react";
import axios from "axios";
import { useIsAuthenticated, useMsal } from "@azure/msal-react";
import { InteractionRequiredAuthError } from "@azure/msal-browser";
import { loginRequest, apiRequest } from "./auth/authConfig";
import "./App.css";

// Backend API URL.
c// Deployed ASP.NET Core backend on Azure.
const API_URL = "https://entra-login-api-akshay-cfaed8argxepavcw.indiasouthcentral-01.azurewebsites.net";

function App() {
  // Get MSAL authentication instance and accounts.
  const { instance, accounts } = useMsal();

  // Check whether the user is authenticated.
  const isAuthenticated = useIsAuthenticated();

  // Manage application state.
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [profile, setProfile] = useState(null);

  // Get the currently active Microsoft account.
  const account = instance.getActiveAccount() || accounts[0];

  // --------------------------------------------------
  // 1. Microsoft Login
  // --------------------------------------------------
  const handleLogin = async () => {
    setLoading(true);
    setError("");
    setProfile(null);

    try {
      // Redirect the user to Microsoft sign-in.
      await instance.loginRedirect(loginRequest);
    } catch (err) {
      console.error("Login failed:", err);
      setError(err.message || "Microsoft login failed.");
      setLoading(false);
    }
  };

  // --------------------------------------------------
  // 2. Get API Access Token and Call Backend
  // --------------------------------------------------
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
        // First try to acquire the API token silently.
        tokenResponse = await instance.acquireTokenSilent({
          ...apiRequest,
          account,
        });
      } catch (silentError) {
        // Request interactive authentication only when required.
        if (silentError instanceof InteractionRequiredAuthError) {
          tokenResponse = await instance.acquireTokenPopup({
            ...apiRequest,
            account,
          });
        } else {
          throw silentError;
        }
      }

      // Send the access token to the protected .NET API.
      const response = await axios.get(`${API_URL}/api/profile`, {
        headers: {
          Authorization: `Bearer ${tokenResponse.accessToken}`,
        },
      });

      // Store the complete backend response.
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

  // --------------------------------------------------
  // 3. Microsoft Logout
  // --------------------------------------------------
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

  // --------------------------------------------------
  // 4. Application UI
  // --------------------------------------------------
  return (
    <div className="app-container">
      <div className="login-card">

        <h1>Microsoft Entra Login</h1>

        <p>Sign in using your organization account.</p>

        {/* Show login button when user is not authenticated. */}
        {!isAuthenticated ? (
          <button onClick={handleLogin} disabled={loading}>
            {loading ? "Connecting to Microsoft..." : "Sign in with Microsoft"}
          </button>
        ) : (
          <div className="user-section">

            {/* Display signed-in Microsoft account. */}
            <h2>Welcome, {account?.name || account?.username}</h2>

            <p>
              <strong>Email:</strong> {account?.username}
            </p>

            {/* Request access to the protected backend API. */}
            <button onClick={handleGetProfile} disabled={loading}>
              {loading ? "Checking API..." : "Access Protected API"}
            </button>

            {/* Sign out from Microsoft. */}
            <button onClick={handleLogout} disabled={loading}>
              Sign Out
            </button>

          </div>
        )}

        {/* Display backend claims response. */}
        {profile && (
          <div className="backend-response">

            <h3>Backend Response</h3>

            <p>{profile.message}</p>

            <h4>Microsoft Entra ID Claims</h4>

            {/* Display all claims in formatted JSON. */}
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

        {/* Display authentication or API errors. */}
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
