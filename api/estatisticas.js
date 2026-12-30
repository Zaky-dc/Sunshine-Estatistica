import { MongoClient } from "mongodb";

const VALORES_CONSULTA = new Set([1450, 1550, 2100, 2300]);
let clientPromise;

function getClient() {
  if (!clientPromise) {
    const client = new MongoClient(process.env.MONGODB_URI);
    clientPromise = client.connect();
  }
  return clientPromise;
}

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });

  const { dataReferencia, ficheiro, transacoes } = req.body || {};
  if (!dataReferencia || !Array.isArray(transacoes)) {
    return res.status(400).json({ error: "Payload inválido" });
  }

  const porMedico = {};
  for (const tx of transacoes) {
    const medico = (tx.medico || "SEM_MEDICO").trim();
    const total = Number(tx.total || 0);
    const totalArred = Math.round(total);

    if (!porMedico[medico]) {
      porMedico[medico] = {
        medico,
        c_1450: 0,
        c_1550: 0,
        c_2100: 0,
        c_2300: 0,
        consultasEstimadas: 0,
        outrosDocumentos: 0,
        totalFaturado: 0,
      };
    }

    const row = porMedico[medico];
    row.totalFaturado += total;

    if (totalArred === 1450) row.c_1450 += 1;
    else if (totalArred === 1550) row.c_1550 += 1;
    else if (totalArred === 2100) row.c_2100 += 1;
    else if (totalArred === 2300) row.c_2300 += 1;

    if (VALORES_CONSULTA.has(totalArred)) row.consultasEstimadas += 1;
    else row.outrosDocumentos += 1;
  }

  const client = await getClient();
  const col = client.db("clinica_stats").collection("estatisticas_diarias");

  const doc = {
    dataReferencia,
    ficheiro: ficheiro || "estatistica.xls",
    atualizadoEm: new Date(),
    resumoMedicos: Object.values(porMedico).sort((a, b) => b.consultasEstimadas - a.consultasEstimadas),
  };

  await col.updateOne({ dataReferencia }, { $set: doc }, { upsert: true });
  return res.status(200).json({ ok: true, medicos: doc.resumoMedicos.length });
}
