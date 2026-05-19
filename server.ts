import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import multer from "multer";
import { GoogleGenAI } from "@google/genai";
import dotenv from "dotenv";

dotenv.config();

const app = express();
const PORT = Number(process.env.PORT) || 3000;

interface MulterRequest extends express.Request {
  file?: Express.Multer.File;
}

// Setup multer for memory storage
const upload = multer({ storage: multer.memoryStorage() });

// Initialize Gemini
const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY || "",
  httpOptions: {
    headers: {
      'User-Agent': 'aistudio-build',
    }
  }
});

app.use(express.json());

// API route for PDF extraction
app.post("/api/extract-pdf", upload.single("file"), async (req: MulterRequest, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: "No file uploaded" });
    }

    const pdfBuffer = req.file.buffer;
    
    const prompt = `
      Extract the data from this Job Wise Item Check Report PDF.
      I need the following information in a structured JSON format:
      - jobNumber (string)
      - customer (string)
      - engineer (string)
      - jobDate (string)
      - deliveryDate (string)
      - items (array of objects with: id (string), productDescription (string), plannedQty (number), issuedQty (number), openQty (number), availableQty (number), reservedQty (number))

      Important details:
      1. Number fields should be absolute numbers (e.g. 2.00).
      2. If a field is missing, return an empty string or 0.
      3. The items are listed in a table with columns like #, Product Description, Planned Qty, Issued Qty, Open Qty, Available Qty, Reserved Qty.
      4. Include the 'id' which is the '#' column.
      
      Respond ONLY with valid JSON.
    `;

    const result = await ai.models.generateContent({
      model: "gemini-1.5-flash",
      contents: {
        parts: [
          { text: prompt },
          {
            inlineData: {
              data: pdfBuffer.toString("base64"),
              mimeType: "application/pdf",
            },
          },
        ]
      }
    });

    const text = result.text;
    if (!text) {
      throw new Error("Empty response from Gemini");
    }
    
    // Clean JSON response (remove markdown blocks if present)
    const jsonMatch = text.match(/\{[\s\S]*\}/);
    if (!jsonMatch) {
      throw new Error("Failed to extract JSON from AI response");
    }
    
    const extractedData = JSON.parse(jsonMatch[0]);
    
    // Add the calculated shortage item for each item
    // Shortage item = Planned Qty - Reserved Qty
    extractedData.items = extractedData.items.map((item: any) => ({
      ...item,
      shortageItem: (item.plannedQty || 0) - (item.reservedQty || 0)
    }));

    res.json(extractedData);
  } catch (error) {
    console.error("PDF Extraction Error:", error);
    res.status(500).json({ error: "Failed to process PDF. Please ensure your GEMINI_API_KEY is configured in the AI Studio Secrets panel." });
  }
});

async function startServer() {
  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
