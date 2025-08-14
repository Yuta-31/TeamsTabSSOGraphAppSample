import { app, authentication } from "@microsoft/teams-js";

(function () {
  "use strict";

  // Call the initialize API first
  app.initialize().then(() => {
    console.log("getAuthToken pre");
    authentication
      .getAuthToken({
        claims: [],
        silent: false,
        tenantId: undefined,
      })
      .then((token: string) => {
        // Use the token for authentication or API calls
        updateHubState(token);
        const graphRequestButton = document.getElementById(
          "graphRequestButton"
        ) as HTMLButtonElement | null;
        if (graphRequestButton) {
          graphRequestButton.onclick = () => graphRequest(token);
          graphRequestButton.disabled = false;
        }
      })
      .catch((error: any) => {
        updateHubState("Error: Unable to get authentication token");
        console.error("Error getting authentication token:", error);
      });
  });

  function updateHubState(hubName: string) {
    if (hubName) {
      const hubStateElement = document.getElementById("hubState");
      if (hubStateElement) {
        hubStateElement.innerHTML = "in " + hubName;
      }
    }
  }

  function graphRequest(token: string) {
    if (token) {
      fetch(`${import.meta.env.VITE_BACKEND_SERVER_ENDPOINT}/api/getProfile`, {
        method: "GET",
        mode: "cors",
        headers: {
          "Content-Type": "application/json",
          Authorization: `Bearer ${token}`,
        },
      }).then((response) => {
        if (response.ok) {
          response.json().then((data) => {
            console.log(data);
            const graphResponse = document.getElementById(
              "graphResponse"
            ) as HTMLTextAreaElement | null;
            if (graphResponse) {
              graphResponse.value = JSON.stringify(data, null, 2);
            }
          });
        } else {
          console.error("Error fetching profile:", response.statusText);
        }
      });
    }
  }

  // Notify success when the DOM content is fully loaded
  document.addEventListener("DOMContentLoaded", () => {
    app.notifySuccess();
  });
})();
