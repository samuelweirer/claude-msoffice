import { Client } from "@microsoft/microsoft-graph-client";
import { ClientSecretCredential, DeviceCodeCredential } from "@azure/identity";
import { TokenCredentialAuthenticationProvider } from "@microsoft/microsoft-graph-client/authProviders/azureTokenCredentials/index.js";
import * as dotenv from "dotenv";

dotenv.config();

let graphClient: Client | null = null;

export async function getGraphClient(): Promise<Client> {
  if (graphClient) {
    return graphClient;
  }

  const tenantId = process.env.TENANT_ID;
  const clientId = process.env.CLIENT_ID;
  const clientSecret = process.env.CLIENT_SECRET;
  const useDeviceCodeFlow = process.env.USE_DEVICE_CODE_FLOW === "true";

  if (!tenantId || !clientId) {
    throw new Error(
      "Missing required environment variables. Please set TENANT_ID and CLIENT_ID in .env file"
    );
  }

  let credential;

  if (useDeviceCodeFlow) {
    // Device Code Flow - easier for personal use
    credential = new DeviceCodeCredential({
      tenantId,
      clientId,
      userPromptCallback: (info) => {
        console.error(info.message);
      },
    });
  } else {
    // Client Credentials Flow
    if (!clientSecret) {
      throw new Error(
        "CLIENT_SECRET is required when USE_DEVICE_CODE_FLOW is not true"
      );
    }
    credential = new ClientSecretCredential(tenantId, clientId, clientSecret);
  }

  const authProvider = new TokenCredentialAuthenticationProvider(credential, {
    scopes: [
      "https://graph.microsoft.com/.default",
    ],
  });

  graphClient = Client.initWithMiddleware({ authProvider });

  return graphClient;
}
