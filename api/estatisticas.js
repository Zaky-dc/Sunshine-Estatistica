import { MongoClient } from "mongodb";

const VALORES_CONSULTA = new Set([1450, 1550, 2100, 2300]);
let clientPromise;

function getClient() {
  const uri = process.env.MONGODB_URI;
  if (!uri) throw new Error("MONGODB_URI não definida");
  if (!clientPromise) {
    clientPromise = new MongoClient(uri).connect();
  }
  return clientPromise;
}

export default async function handler(req, res) {
  try {
    const client = await getClient();
    const col = client.db("clinica_stats").collection("estatisticas_diarias");

    // GET: Listar datas ou carregar um dia específico
    if (req.method === "GET") {
      const { data } = req.query;

      if (data) {
        const doc = await col.findOne({ dataReferencia: data });
        if (!doc) return res.status(404).json({ error: "Data não encontrada" });
        return res.status(200).json(doc);
      }

      const lista = await col
        .find({}, { projection: { dataReferencia: 1, totalGeral: 1, totalDocs: 1, totalConsultas: 1, atualizadoEm: 1 } })
        .sort({ atualizadoEm: -1 })
        .toArray();

      return res.status(200).json({ datas: lista });
    }

    // POST: Guardar/Atualizar estatísticas e/ou formulário diário
    if (req.method === "POST") {
      const { dataReferencia, ficheiro, transacoes, relatorioDiario } = req.body || {};
      if (!dataReferencia) {
        return res.status(400).json({ error: "dataReferencia é obrigatória" });
      }

      const updateFields = {
        dataReferencia,
        atualizadoEm: new Date(),
      };

      // Se vierem transações do Excel, recalcula os resumos
      if (Array.isArray(transacoes) && transacoes.length > 0) {
        const mapFunc = {};
        const mapMed = {};
        let totalGeral = 0, totalConsultas = 0, totalVD = 0, totalFact = 0;
        const mapDocs = {};
        for (const tx of transacoes) {
          const tDoc = (tx.tDoc || "").trim();
          const nNum = tx.nNum != null ? String(tx.nNum).trim() : "";
          const medico = (tx.medico || "SEM_MEDICO").trim();
          const total = Number(tx.total || 0);
          const arred = Math.round(total);

          if (VALORES_CONSULTA.has(arred)) {
            const chaveDoc = `${tDoc || "DOC"}|${nNum || "S/N"}|${medico}`;
            if (!mapDocs[chaveDoc]) {
              mapDocs[chaveDoc] = { nNum: nNum || "-", tDoc: tDoc || "-", medico, qtd: 0, total: 0 };
            }
            mapDocs[chaveDoc].qtd += 1;
            mapDocs[chaveDoc].total += total;
          }
        }

        const docsAgrupados = Object.values(mapDocs).sort((a, b) => {
          const na = Number(a.nNum);
          const nb = Number(b.nNum);
          if (Number.isFinite(na) && Number.isFinite(nb) && na !== nb) return na - nb;
          return String(a.nNum).localeCompare(String(b.nNum), "pt", { numeric: true });
        });

        updateFields.docsAgrupados = docsAgrupados;

        for (const tx of transacoes) {
          const func = (tx.func || "SEM_FUNC").trim();
          const medico = (tx.medico || "SEM_MEDICO").trim();
          const tDoc = (tx.tDoc || "").trim();
          const iva = Number(tx.iva || 0);
          const total = Number(tx.total || 0);
          const arred = Math.round(total);

          totalGeral += total;
          if (tDoc === "VD") totalVD++; else totalFact++;

          if (!mapFunc[func]) mapFunc[func] = { func, fact: 0, vd: 0, docs: 0, iva: 0, total: 0 };
          mapFunc[func].docs++;
          mapFunc[func].iva += iva;
          mapFunc[func].total += total;
          if (tDoc === "VD") mapFunc[func].vd++; else mapFunc[func].fact++;

          if (!mapMed[medico]) {
            mapMed[medico] = { medico, c1450: 0, c1550: 0, c2100: 0, c2300: 0, consultas: 0, outros: 0, docs: 0, total: 0 };
          }
          mapMed[medico].docs++;
          mapMed[medico].total += total;
          if (arred === 1450) mapMed[medico].c1450++;
          else if (arred === 1550) mapMed[medico].c1550++;
          else if (arred === 2100) mapMed[medico].c2100++;
          else if (arred === 2300) mapMed[medico].c2300++;

          if (VALORES_CONSULTA.has(arred)) { mapMed[medico].consultas++; totalConsultas++; }
          else mapMed[medico].outros++;
        }

        updateFields.ficheiro = ficheiro || "estatistica.xls";
        updateFields.totalGeral = totalGeral;
        updateFields.totalDocs = transacoes.length;
        updateFields.totalVD = totalVD;
        updateFields.totalFact = totalFact;
        updateFields.totalConsultas = totalConsultas;
        updateFields.resumoFuncionarios = Object.values(mapFunc).sort((a, b) => b.total - a.total);
        updateFields.resumoMedicos = Object.values(mapMed).sort((a, b) => b.consultas - a.consultas || b.total - a.total);
      }

      // Se vier o formulário diário, guarda/atualiza
      if (relatorioDiario) {
        updateFields.relatorioDiario = relatorioDiario;
      }

      await col.updateOne({ dataReferencia }, { $set: updateFields }, { upsert: true });
      return res.status(200).json({ ok: true, dataReferencia });
    }

    return res.status(405).json({ error: "Method not allowed" });
  } catch (err) {
    console.error("Erro /api/estatisticas:", err);
    return res.status(500).json({ error: err.message || "Erro interno no servidor" });
  }
}
