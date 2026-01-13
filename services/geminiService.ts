
import { GoogleGenAI, Type } from "@google/genai";
import { TrackedChange, GeminiAnalysis } from "../types";

export const analyzeChangesWithGemini = async (changes: TrackedChange[]): Promise<GeminiAnalysis[]> => {
  if (changes.length === 0) return [];

  const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
  
  // To keep costs/tokens low, we analyze them in batches or summarize the whole batch
  // For this app, we'll ask for a structured analysis of the top edits
  const prompt = `
    I have extracted tracked changes from a Microsoft Word document. 
    Analyze the following changes and provide a summary for each including the intent (why it was changed), 
    the impact (low, medium, high), and a category (e.g., Grammar, Style, Content, Fact-check).

    Changes:
    ${changes.slice(0, 10).map((c, i) => `
      ID: ${c.id}
      Type: ${c.type}
      Text: "${c.text}"
      Context: "${c.context.substring(0, 100)}..."
    `).join('\n')}
  `;

  const response = await ai.models.generateContent({
    model: 'gemini-3-flash-preview',
    contents: prompt,
    config: {
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            changeId: { type: Type.STRING },
            intent: { type: Type.STRING },
            impact: { type: Type.STRING, description: 'low, medium, or high' },
            category: { type: Type.STRING },
            summary: { type: Type.STRING }
          },
          required: ["changeId", "intent", "impact", "category", "summary"]
        }
      }
    }
  });

  try {
    const analysis = JSON.parse(response.text || '[]');
    return analysis as GeminiAnalysis[];
  } catch (e) {
    console.error("Failed to parse Gemini response", e);
    return [];
  }
};
