/**
 * Handles interactions with the Gemini API.
 */

/**
 * Calls the Gemini API with a given prompt.
 * @param {string} prompt The prompt to send to Gemini.
 * @returns {string|null} The response from Gemini, or null if failed.
 */
function callGemini(prompt) {
    const apiKey = getGeminiApiKey();
    if (!apiKey) {
        console.error("Gemini API Key not found in Script Properties.");
        return null;
    }

    const model = getGeminiModel();
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`;

    const payload = {
        contents: [
            {
                parts: [
                    { text: prompt }
                ]
            }
        ],
        generationConfig: {
            thinkingConfig: {
                thinkingLevel: "low"
            },
            maxOutputTokens: 8192
        }
    };

    const options = {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
    };

    try {
        const response = UrlFetchApp.fetch(url, options);
        const json = JSON.parse(response.getContentText());

        if (response.getResponseCode() !== 200) {
            console.error("Gemini API Error: " + response.getContentText());
            return null;
        }

        const parts = (json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts) || [];
        const text = parts
            .filter(p => !p.thought)
            .map(p => p.text || "")
            .join("")
            .replace(/^```html\s*/i, "")
            .replace(/```\s*$/i, "")
            .trim();

        if (text) {
            return text;
        } else {
            console.error("Unexpected Gemini API response format: " + JSON.stringify(json));
            return null;
        }
    } catch (e) {
        console.error("Error calling Gemini API: " + e.toString());
        return null;
    }
}

/**
 * Retrieves the Gemini API Key from Script Properties.
 * @returns {string|null}
 */
function getGeminiApiKey() {
    const myNumbers = new staticNumbers();
    return PropertiesService.getScriptProperties().getProperty(myNumbers.agentApiKey || "GEMINI_API_KEY");
}

/**
 * Retrieves the active Gemini model from Script Properties, falling back to StaticNumbers.
 * @returns {string}
 */
function getGeminiModel() {
    const myNumbers = new staticNumbers();
    const propKey = myNumbers.agentModelProp || "GEMINI_MODEL";
    return PropertiesService.getScriptProperties().getProperty(propKey) || myNumbers.agentModel;
}

/**
 * Fetches available Gemini models supporting generateContent from the Gemini API,
 * falling back to the curated list in StaticNumbers if the API key is missing or the call fails.
 * @returns {{models: string[], source: string}}
 */
function getAvailableGeminiModels() {
    const myNumbers = new staticNumbers();
    const fallback = (myNumbers.agentModels && myNumbers.agentModels.length)
        ? myNumbers.agentModels.slice()
        : [myNumbers.agentModel];
    const apiKey = getGeminiApiKey();

    if (!apiKey) {
        return { models: fallback, source: "default" };
    }

    try {
        const response = UrlFetchApp.fetch(
            `https://generativelanguage.googleapis.com/v1beta/models?key=${apiKey}`,
            { method: "get", muteHttpExceptions: true }
        );
        if (response.getResponseCode() !== 200) {
            return { models: fallback, source: "default" };
        }

        const json = JSON.parse(response.getContentText());
        const excluded = /embedding|robotics|tts|image|aqa|bisect/i;
        const apiModels = (json.models || [])
            .filter(m =>
                Array.isArray(m.supportedGenerationMethods) &&
                m.supportedGenerationMethods.includes("generateContent") &&
                typeof m.name === "string" &&
                m.name.startsWith("models/gemini-") &&
                !excluded.test(m.name)
            )
            .map(m => m.name.replace(/^models\//, ""));

        if (apiModels.length === 0) {
            return { models: fallback, source: "default" };
        }

        // Put curated defaults first (if present), followed by remaining API models
        const ordered = [];
        fallback.forEach(m => {
            if (apiModels.includes(m) && !ordered.includes(m)) ordered.push(m);
        });
        apiModels.reverse().forEach(m => {
            if (!ordered.includes(m)) ordered.push(m);
        });

        return { models: ordered, source: "api" };
    } catch (e) {
        console.error("Error listing Gemini models: " + e.toString());
        return { models: fallback, source: "default" };
    }
}

/**
 * Opens the AI Settings modal dialog from the AI playground menu.
 */
function showAISettingsDialog() {
    const html = HtmlService.createHtmlOutputFromFile("ui/AISettingsDialog")
        .setWidth(400)
        .setHeight(320);
    SpreadsheetApp.getUi().showModalDialog(html, "AI Settings");
}

/**
 * Returns current AI settings and fallback models for the dialog.
 * @returns {{apiKey: string, model: string, models: string[]}}
 */
function getAISettings() {
    const myNumbers = new staticNumbers();
    const fallback = (myNumbers.agentModels && myNumbers.agentModels.length)
        ? myNumbers.agentModels.slice()
        : [myNumbers.agentModel];
    return {
        apiKey: getGeminiApiKey() || "",
        model: getGeminiModel(),
        models: fallback
    };
}

/**
 * Saves Gemini API key and Agent Model to Script Properties.
 * @param {string} apiKey
 * @param {string} model
 * @returns {{success: boolean, message: string}}
 */
function saveAISettings(apiKey, model) {
    try {
        const myNumbers = new staticNumbers();
        const props = PropertiesService.getScriptProperties();
        const trimmedKey = (apiKey || "").trim();
        const trimmedModel = (model || "").trim() || myNumbers.agentModel;

        props.setProperty(myNumbers.agentApiKey || "GEMINI_API_KEY", trimmedKey);
        props.setProperty(myNumbers.agentModelProp || "GEMINI_MODEL", trimmedModel);

        return { success: true, message: "AI settings saved." };
    } catch (e) {
        return { success: false, message: "Error saving settings: " + e.toString() };
    }
}

/**
 * Helper function to set the Gemini API Key (legacy menu entry point).
 */
function setGeminiApiKey() {
    showAISettingsDialog();
}
