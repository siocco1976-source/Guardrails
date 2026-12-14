import { execFile } from "node:child_process";
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";
import { joinSession } from "@microsoft/copilot-sdk/extension";

const execFileAsync = promisify(execFile);
const extensionDirectory = dirname(fileURLToPath(import.meta.url));
const configPath = resolve(extensionDirectory, "config.json");
const config = JSON.parse(await readFile(configPath, "utf8"));
const repoRoot = resolve(extensionDirectory, "../../..");
const require = createRequire(import.meta.url);
const sdkCli = require.resolve("@servicenow/sdk-cli");
const sdkBin = resolve(dirname(sdkCli), "../../sdk/bin/index.js");

const baseUrl = new URL(config.instanceUrl);
if (baseUrl.protocol !== "https:" || !baseUrl.hostname.endsWith(".service-now.com")) {
    throw new Error("The PDI instance URL must be an HTTPS service-now.com URL.");
}
baseUrl.pathname = "/";
baseUrl.search = "";
baseUrl.hash = "";

async function getAuthorization() {
    const { stdout } = await execFileAsync(
        "node",
        [sdkBin, "auth", "--print", config.alias, "--format", "bearer"],
        { cwd: repoRoot },
    );
    const token = stdout.trim();
    if (!token) {
        throw new Error("The saved ServiceNow OAuth credential did not return a bearer token.");
    }
    return token.startsWith("Bearer ") ? token : `Bearer ${token}`;
}

async function callServiceNow({ method, path, query, body }) {
    const url = new URL(path.replace(/^\/+/, ""), baseUrl);
    if (query) {
        for (const [key, value] of Object.entries(query)) {
            if (value !== undefined && value !== null) {
                url.searchParams.set(key, String(value));
            }
        }
    }

    const authorization = await getAuthorization();
    const headers = {
        Accept: "application/json",
        Authorization: authorization,
    };
    const options = { method, headers };

    if (body !== undefined) {
        headers["Content-Type"] = "application/json";
        options.body = JSON.stringify(body);
    }

    const response = await fetch(url, options);
    const text = await response.text();
    let result = text;
    if (text) {
        try {
            result = JSON.parse(text);
        } catch {
            // Preserve non-JSON responses as text.
        }
    }

    return {
        ok: response.ok,
        status: response.status,
        statusText: response.statusText,
        result,
    };
}

await joinSession({
    tools: {
        definitions: [
            {
                name: "servicenow_pdi_ping",
                description: "Verify that the configured ServiceNow PDI is reachable and authenticated.",
                parameters: { type: "object", properties: {} },
                handler: async () => {
                    try {
                        const response = await callServiceNow({
                            method: "GET",
                            path: "/api/now/table/sys_user",
                            query: { sysparm_limit: 1 },
                        });
                        if (!response.ok) {
                            return {
                                textResultForLlm: `ServiceNow PDI check failed (${response.status} ${response.statusText}).`,
                                resultType: "failure",
                            };
                        }
                        return `ServiceNow PDI connected successfully (${response.status}).`;
                    } catch (error) {
                        return {
                            textResultForLlm: `ServiceNow PDI connection error: ${error.message}`,
                            resultType: "failure",
                        };
                    }
                },
            },
            {
                name: "servicenow_pdi_request",
                description: "Call the configured ServiceNow PDI REST API.",
                parameters: {
                    type: "object",
                    properties: {
                        method: {
                            type: "string",
                            enum: ["GET", "POST", "PATCH", "DELETE"],
                            description: "HTTP method.",
                        },
                        path: {
                            type: "string",
                            description: "REST path, for example /api/now/table/incident.",
                        },
                        query: {
                            type: "object",
                            description: "Optional query parameters.",
                            additionalProperties: { type: ["string", "number", "boolean"] },
                        },
                        body: {
                            type: "object",
                            description: "Optional JSON request body.",
                        },
                    },
                    required: ["method", "path"],
                },
                handler: async ({ method, path, query, body }) => {
                    try {
                        const response = await callServiceNow({ method, path, query, body });
                        return {
                            textResultForLlm: JSON.stringify({
                                status: response.status,
                                statusText: response.statusText,
                                ok: response.ok,
                                result: response.result,
                            }),
                            resultType: response.ok ? "success" : "failure",
                        };
                    } catch (error) {
                        return {
                            textResultForLlm: `ServiceNow PDI request error: ${error.message}`,
                            resultType: "failure",
                        };
                    }
                },
            },
        ],
    },
});
