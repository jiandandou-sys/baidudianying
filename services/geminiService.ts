
import { GoogleGenAI, Type } from "@google/genai";

// Using gemini-3-pro-preview for high-quality reasoning and Google Search grounding.
const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

export interface SEOResult {
  relatedKeywords: string[];
  optimizedTitle: string;
  sources?: { title: string; uri: string }[];
  shouldSkip?: boolean;
}

export async function getSEOKeywordsAndTitle(movieName: string): Promise<SEOResult> {
  try {
    // Basic pre-check for common placeholders
    if (movieName.includes("电影名称") || movieName.trim() === "电影名称") {
      return { relatedKeywords: [], optimizedTitle: movieName, shouldSkip: true };
    }

    const response = await ai.models.generateContent({
      model: "gemini-3-pro-preview",
      contents: `Perform real-time SEO analysis for the media title: "${movieName}". 
      
      Requirements:
      1. Identify the core movie/anime name from the input.
      2. Find current high-traffic related search keywords for this title in Chinese.
      3. Generate an optimized title in bracketed format: [片名][标签1][标签2]...
         - CRITICAL: The very first tag MUST be the Movie Name (e.g., [2001太空漫游]).
         - Subsequent tags should include SEO keywords, year, quality, and technical info.
         - Follow the style: [片名][年份][画质][SEO热词][评价] 等.
      4. If the input is clearly a template placeholder (e.g., contains "[电影名称]"), indicate to skip.
      
      Return JSON output.`,
      config: {
        tools: [{ googleSearch: {} }],
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            relatedKeywords: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
            },
            optimizedTitle: {
              type: Type.STRING,
              description: "Optimized title starting with the movie name tag: [Movie Name][Tag]...",
            },
            shouldSkip: {
              type: Type.BOOLEAN,
              description: "True if this row is a placeholder/header template.",
            },
          },
          required: ["relatedKeywords", "optimizedTitle"],
        },
      },
    });

    const result = JSON.parse(response.text || "{}");
    
    const sources = response.candidates?.[0]?.groundingMetadata?.groundingChunks
      ?.filter(chunk => chunk.web)
      .map(chunk => ({
        title: chunk.web?.title || "Source",
        uri: chunk.web?.uri || ""
      })) || [];

    return {
      ...result,
      sources
    };
  } catch (error) {
    console.error("Gemini API Error:", error);
    throw error;
  }
}
