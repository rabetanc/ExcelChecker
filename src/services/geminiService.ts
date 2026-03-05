import { GoogleGenAI } from "@google/genai";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

export interface VerificationResult {
  accuracy: number;
  discrepancies: string[];
  summary: string;
}

export async function verifyCellContent(
  content: string,
  urls: string[],
  columnTitle?: string
): Promise<VerificationResult> {
  if (!urls.length) {
    return {
      accuracy: 0,
      discrepancies: ["No source links provided for verification."],
      summary: "Verification skipped: No sources found.",
    };
  }

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3-flash-preview",
      contents: `
        Verify the following claim against the provided source URLs.
        
        ${columnTitle ? `Context (Column Title): "${columnTitle}"` : ""}
        Claim: "${content}"
        
        Sources: ${urls.join(", ")}
        
        Analyze the content of these URLs and determine if they support the claim in the context of the requested information.
        Provide a structured response.
      `,
      config: {
        tools: [{ urlContext: {} }],
        responseMimeType: "application/json",
        responseSchema: {
          type: "OBJECT",
          properties: {
            accuracy: {
              type: "NUMBER",
              description: "Percentage of accuracy (0-100)",
            },
            discrepancies: {
              type: "ARRAY",
              items: { type: "STRING" },
              description: "List of main points of discrepancy",
            },
            summary: {
              type: "STRING",
              description: "A concise summary of the verification",
            },
          },
          required: ["accuracy", "discrepancies", "summary"],
        },
      },
    });

    return JSON.parse(response.text || "{}") as VerificationResult;
  } catch (error) {
    console.error("Verification error:", error);
    return {
      accuracy: 0,
      discrepancies: ["Error during AI verification process."],
      summary: "Verification failed due to an error.",
    };
  }
}
