import express from "express";
import bodyParser from "body-parser";
import ExcelJS from "exceljs";
import path from "path";
import { fileURLToPath } from "url";

const app = express();
app.use(bodyParser.json());

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// Servir HTML
app.use(express.static(__dirname));

const filePath = path.join(__dirname, "registros_ponto.xlsx");

async function salvarNoExcel(dados) {
  const workbook = new ExcelJS.Workbook();
  let sheet;

  try {
    await workbook.xlsx.readFile(filePath);
    sheet = workbook.getWorksheet("Pontos");
  } catch {
    sheet = workbook.addWorksheet("Pontos");
    sheet.addRow(["Nome", "Turma", "Data", "Hora", "Justificativa"]);
  }

  sheet.addRow([dados.nome, dados.turma, dados.data, dados.hora, dados.justificativa]);

  await workbook.xlsx.writeFile(filePath);
}

app.post("/bater-ponto", async (req, res) => {
  try {
    await salvarNoExcel(req.body);
    res.status(200).send("OK");
  } catch (err) {
    console.log("Erro:", err);
    res.status(500).send("Erro ao salvar");
  }
});

app.listen(8000, () => console.log("✅ Servidor rodando: http://localhost:8000"));
