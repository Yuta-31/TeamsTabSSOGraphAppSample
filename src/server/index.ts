import express from "express";
import cors from "cors";
import { jwtDecode } from "jwt-decode";
import { ConfidentialClientApplication } from "@azure/msal-node";
import dotenv from "dotenv";

dotenv.config({ path: ".env.local" });

const app = express();
const port = 3000;

// Middleware
app.use(express.json());
app.use(cors({ origin: process.env.TEAMS_APP_ENDPOINT }));

// Routes
app.get("/", (req, res) => {
  res.send("Hello, Express!");
});

app.get("/api/getProfile", (req, res) => {
  const authHeader = req.headers["authorization"];
  const token =
    authHeader && authHeader.startsWith("Bearer ") ? authHeader.slice(7) : null;
  const tenantId = jwtDecode(token || "")["tid"];
  const msalClinet = new ConfidentialClientApplication({
    auth: {
      clientId: process.env.ENTRA_APP_ID || "",
      authority: `https://login.microsoftonline.com/${tenantId}`,
      clientSecret: process.env.ENTRA_CLIENT_SECRET,
    },
  });
  const scopes = ["https://graph.microsoft.com/User.Read"];
  (async () => {
    const result = await msalClinet.acquireTokenOnBehalfOf({
      authority: `https://login.microsoftonline.com/${tenantId}`,
      oboAssertion: token || "",
      scopes: scopes,
      skipCache: false,
    });
    const graphResult = await fetch("https://graph.microsoft.com/v1.0/me", {
      method: "GET",
      headers: {
        accept: "application/json",
        authorization: `Bearer ${result?.accessToken}`,
      },
      cache: "default",
    });
    const profile = await graphResult.json();
    res.status(200).json(profile);
  })();
});

// Start server
app.listen(port, () => {
  console.log(`Server is running on http://localhost:${port}`);
});
