const express = require("express");
const cors = require("cors");
const { PDFParse, VerbosityLevel } = require("pdf-parse"); // v2 class API
const mammoth = require("mammoth");
const XLSX = require("xlsx");
const fetch = require("node-fetch");

const app = express();
app.use(cors());
app.use(express.json());

const parseBuffer = async (buffer, fileName, fileType) => {
  try {
    if (!buffer || buffer.length === 0) return `No content`;

    // PDF
    if (fileType === "application/pdf" || fileName.endsWith(".pdf")) {
      // Create parser instance with data buffer
      const parser = new PDFParse({ data: buffer });

      // Parse text
      const result = await parser.getText({ 
        // Optional: first: [1,2] to parse only specific pages, etc.
      });

      const text = result.text;
      console.log(`PDF parsed length: ${text.length}`);
      await parser.destroy(); // cleanup memory

      return text;
    }

    // DOCX / Word
    if (
      fileType ===
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document" ||
      fileType === "application/msword" ||
      fileName.endsWith(".docx") ||
      fileName.endsWith(".doc")
    ) {
      const result = await mammoth.extractRawText({ buffer });
      return result.value;
    }

    // XLS / XLSX
    if (
      fileType ===
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ||
      fileType === "application/vnd.ms-excel" ||
      fileName.endsWith(".xlsx") ||
      fileName.endsWith(".xls")
    ) {
      const workbook = XLSX.read(buffer, { type: "buffer" });
      const sheetName = workbook.SheetNames[0];
      const sheet = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
      return JSON.stringify(sheet, null, 2);
    }

    // TXT
    if (fileType === "text/plain" || fileName.endsWith(".txt")) {
      return buffer.toString();
    }

    return `Unsupported file type: ${fileType}`;
  } catch (error) {
    console.error(`Error parsing file ${fileName}:`, error);
    return `Error parsing file: ${error.message}`;
  }
};

app.post("/parse-file-url", async (req, res) => {
  try {
    const { url, name, fileType } = req.body;
    if (!url) return res.status(400).json({ error: "No URL provided" });

    console.log("Fetching file from URL:", url);
    const response = await fetch(url);
    if (!response.ok) {
      return res
        .status(400)
        .json({ error: `Failed to fetch file: ${response.statusText}` });
    }

    const arrayBuffer = await response.arrayBuffer();
    const buffer = Buffer.from(arrayBuffer);

    console.log(`Fetched ${name} (${buffer.length} bytes)`);

    const content = await parseBuffer(buffer, name, fileType);
    console.log(`Parsed content length: ${content?.length || 0}`);

    res.json({ success: true, content });
  } catch (error) {
    console.error("Error in /parse-file-url:", error);
    res.status(500).json({ error: "Failed to fetch and parse file" });
  }
});

const PORT = process.env.PORT || 4000;
app.listen(PORT, () => console.log(`Server running on port ${PORT}`));
