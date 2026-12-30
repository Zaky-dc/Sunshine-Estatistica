import { MongoClient, ObjectId } from "mongodb";

let clientPromise;
function getClient() {
  const uri = process.env.MONGODB_URI;
  if (!uri) throw new Error("MONGODB_URI não definida");
  if (!clientPromise) clientPromise = new MongoClient(uri).connect();
  return clientPromise;
}

export default async function handler(req, res) {
  try {
    const client = await getClient();
    const col = client.db("clinica_stats").collection("medicos");

    // GET: listar todos os médicos ordenados por especialidade e nome
    if (req.method === "GET") {
      const medicos = await col.find({}).sort({ especialidade: 1, nome: 1 }).toArray();
      return res.status(200).json({ medicos });
    }

    // POST: adicionar um médico ou importar lista em lote
    if (req.method === "POST") {
      const { nome, especialidade, lista } = req.body || {};

      if (Array.isArray(lista) && lista.length > 0) {
        const ops = lista
          .filter((m) => m.nome && m.nome.trim() !== "")
          .map((m) => ({
            updateOne: {
              filter: { nome: m.nome.trim() },
              update: {
                $set: {
                  nome: m.nome.trim(),
                  especialidade: (m.especialidade || "Geral").trim(),
                  atualizadoEm: new Date(),
                },
              },
              upsert: true,
            },
          }));
        if (ops.length) await col.bulkWrite(ops);
        return res.status(200).json({ ok: true, importados: ops.length });
      }

      if (!nome) return res.status(400).json({ error: "Nome é obrigatório" });

      const doc = {
        nome: nome.trim(),
        especialidade: (especialidade || "Geral").trim(),
        criadoEm: new Date(),
      };
      const result = await col.insertOne(doc);
      return res.status(201).json({ ok: true, id: result.insertedId, medico: doc });
    }

    // DELETE: remover médico por id (?id=...)
    if (req.method === "DELETE") {
      const { id } = req.query;
      if (!id) return res.status(400).json({ error: "ID obrigatório" });
      await col.deleteOne({ _id: new ObjectId(id) });
      return res.status(200).json({ ok: true });
    }

    return res.status(405).json({ error: "Method not allowed" });
  } catch (err) {
    console.error("Erro /api/medicos:", err);
    return res.status(500).json({ error: err.message });
  }
}
