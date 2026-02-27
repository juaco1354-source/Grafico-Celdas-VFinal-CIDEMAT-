import express from "express";
import { createServer as createViteServer } from "vite";
import multer from "multer";
import * as XLSX from "xlsx";
import path from "path";

const app = express();
const PORT = 3000;

// Configure multer for memory storage
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.json());

// PV Logic implementation
function calculateMetrics(data: any[], pin: number) {
  // data should have J, V, AnodeI, AnodeV, P
  // The Python code splits data in half for Forward/Backward scans
  const splitIdx = Math.floor(data.length / 2);
  const forData = data.slice(0, splitIdx);
  const bacData = data.slice(splitIdx);

  const getMetrics = (df: any[]) => {
    if (df.length === 0) return null;

    // Jsc: J at min absolute AnodeV
    const minV = Math.min(...df.map(d => Math.abs(d.AnodeV)));
    const jscRow = df.find(d => Math.abs(d.AnodeV) === minV);
    const jsc = Math.abs(jscRow?.J || 0);

    // Voc: AnodeV at min absolute J
    const minJ = Math.min(...df.map(d => Math.abs(d.J)));
    const vocRow = df.find(d => Math.abs(d.J) === minJ);
    const voc = Math.abs(vocRow?.AnodeV || 0);

    // Pmax
    const pmax = Math.max(...df.map(d => d.P || 0));

    // FF = (Pmax / (Jsc * Voc)) * 100
    const ff = (jsc * voc) !== 0 ? (pmax / (jsc * voc)) * 100 : 0;

    // PCE = (Pmax / Pin) * 100
    const pce = (pmax / pin) * 100;

    // Rs and Rsh (Approximated using gradients at ends)
    // Rs: 1 / gradient at the end
    // Rsh: 1 / gradient at the start
    let rs = 0;
    let rsh = 0;
    if (df.length > 2) {
      const last = df[df.length - 1];
      const prevLast = df[df.length - 2];
      const dJ_end = last.J - prevLast.J;
      const dV_end = last.AnodeV - prevLast.AnodeV;
      rs = dJ_end !== 0 ? Math.abs(dV_end / dJ_end) : 0;

      const first = df[0];
      const second = df[1];
      const dJ_start = second.J - first.J;
      const dV_start = second.AnodeV - first.AnodeV;
      rsh = dJ_start !== 0 ? Math.abs(dV_start / dJ_start) : 0;
    }

    return { jsc, voc, ff, pce, rs, rsh, pmax };
  };

  return {
    forward: getMetrics(forData),
    backward: getMetrics(bacData),
    rawData: {
        forward: forData,
        backward: bacData
    }
  };
}

app.post("/api/analyze", upload.array("files"), (req: any, res) => {
  try {
    const files = req.files as any[];
    // Parse conditions from JSON string
    const conditions = JSON.parse(req.body.conditions || "[]");
    const pin = parseFloat(req.body.pin || "100");

    if (!files || files.length === 0) {
      return res.status(400).json({ error: "No files uploaded" });
    }

    const results: any[] = [];

    // Create a map of filenames for quick lookup
    const fileMap = new Map();
    files.forEach(f => fileMap.set(f.originalname, f));

    conditions.forEach((cond: any) => {
      const cellIds = cond.cells.split(",").map((c: string) => c.trim());
      
      cellIds.forEach((cId: string) => {
        // Check subcells 1 to 5 as per Python logic
        for (let sId = 1; sId <= 5; sId++) {
          const targetName = `${cId}${sId}.xls`;
          const targetNameXlsx = `${cId}${sId}.xlsx`;
          
          const file = fileMap.get(targetName) || fileMap.get(targetNameXlsx);
          
          if (file) {
            try {
              const workbook = XLSX.read(file.buffer, { type: "buffer" });
              const sheetName = workbook.SheetNames[0];
              const worksheet = workbook.Sheets[sheetName];
              const data = XLSX.utils.sheet_to_json(worksheet);

              const metrics = calculateMetrics(data, pin);

              results.push({
                fileName: file.originalname,
                group: cond.name,
                cellNum: cId,
                subNum: sId.toString(),
                metrics
              });
            } catch (err) {
              console.error(`Error processing file ${file.originalname}:`, err);
            }
          }
        }
      });
    });

    // If no files matched conditions, try a fallback matching by filename prefix if results is empty
    if (results.length === 0) {
        files.forEach((file) => {
            try {
              const workbook = XLSX.read(file.buffer, { type: "buffer" });
              const sheetName = workbook.SheetNames[0];
              const worksheet = workbook.Sheets[sheetName];
              const data = XLSX.utils.sheet_to_json(worksheet);

              const stem = path.parse(file.originalname).name;
              // Try to find a condition that matches the start of the filename
              const cond = conditions.find((c: any) => stem.startsWith(c.name)) || { name: "Other" };
              
              const parts = stem.split("_");
              const cellNum = parts[1] || stem.replace(/\D/g, '').slice(0, -1) || "0";
              const subNum = parts[parts.length - 1] || stem.slice(-1) || "0";

              const metrics = calculateMetrics(data, pin);

              results.push({
                fileName: file.originalname,
                group: cond.name,
                cellNum,
                subNum,
                metrics
              });
            } catch (err) {
              console.error(`Error processing file ${file.originalname}:`, err);
            }
          });
    }

    res.json({ results });
  } catch (error: any) {
    console.error("Analysis API Error:", error);
    res.status(500).json({ error: error.message || "Internal Server Error" });
  }
});

async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static("dist"));
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
