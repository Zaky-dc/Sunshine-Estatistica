const API_MEDICOS = "/api/medicos";

export function extrairMedicosDoWorkbook(workbook) {
  const sheetName = workbook.SheetNames[0];
  const ws = workbook.Sheets[sheetName];
  // header: 1 devolve matriz de linhas (ideal para folhas com título/colunas deslocadas)
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

  const mapa = new Map();

  for (const row of rows) {
    const nome = String(row[1] ?? "").trim();
    const esp = String(row[2] ?? "").trim();

    if (!nome || !esp) continue;
    if (nome.toLowerCase() === "nome de medico" || esp.toLowerCase() === "especialidade") continue;
    if (/^\d[\d\s/]+$/.test(esp)) continue; // ignora telefones soltos como "845932056"

    mapa.set(nome.toLowerCase(), { nome, especialidade: esp });
  }

  return Array.from(mapa.values());
}
async importarExcelMedicos(file) {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(new Uint8Array(buffer), { type: "array" });
  const lista = extrairMedicosDoWorkbook(wb);

  if (!lista.length) {
    this.onStatus("Não foi possível extrair médicos válidos desse ficheiro.", true);
    return;
  }

  const resp = await fetch("/api/medicos", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ lista }),
  });
  if (!resp.ok) throw new Error(`HTTP ${resp.status}`);

  const json = await resp.json();
  await this.carregar();
  this.onStatus(`${json.importados} médicos importados/atualizados no MongoDB.`);
}
export class GestorMedicos {
  constructor({
    listaElId = "listaMedicosGestao",
    linhasElId = "linhasAssiduidadeMedicos",
    nomeInputId = "novoMedNome",
    espInputId = "novoMedEsp",
    btnAddId = "btnAddMed",
    btnLinhaId = "btnAddLinhaAssid",
    onStatus = () => {},
  } = {}) {
    this.listaEl = document.getElementById(listaElId);
    this.linhasEl = document.getElementById(linhasElId);
    this.nomeInput = document.getElementById(nomeInputId);
    this.espInput = document.getElementById(espInputId);
    this.btnAdd = document.getElementById(btnAddId);
    this.btnLinha = document.getElementById(btnLinhaId);
    this.onStatus = onStatus;

    this.medicos = [];
    this.assiduidade = [];
  }

  async init() {
    this.bindEvents();
    await this.carregar();
    this.renderAssiduidade();
  }

  bindEvents() {
    this.btnAdd?.addEventListener("click", () => this.adicionarMedico());
    this.btnLinha?.addEventListener("click", () => this.adicionarLinha());
  }

  async carregar() {
    try {
      const resp = await fetch(API_MEDICOS);
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const data = await resp.json();
      this.medicos = data.medicos || [];
      this.renderLista();
      this.renderAssiduidade();
    } catch (err) {
      this.onStatus(`Erro ao carregar médicos: ${err.message}`, true);
    }
  }

  async adicionarMedico() {
    const nome = this.nomeInput?.value.trim();
    const especialidade = this.espInput?.value.trim() || "Geral";
    if (!nome) return;

    try {
      const resp = await fetch(API_MEDICOS, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ nome, especialidade }),
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      this.nomeInput.value = "";
      this.espInput.value = "";
      await this.carregar();
      this.onStatus("Médico adicionado ao MongoDB.");
    } catch (err) {
      this.onStatus(`Erro ao adicionar médico: ${err.message}`, true);
    }
  }

  async removerMedico(id) {
    try {
      const resp = await fetch(`${API_MEDICOS}?id=${encodeURIComponent(id)}`, {
        method: "DELETE",
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      await this.carregar();
      this.onStatus("Médico removido.");
    } catch (err) {
      this.onStatus(`Erro ao remover médico: ${err.message}`, true);
    }
  }

  adicionarLinha(item = { medico: "", entrada: "08:00", saida: "17:00", estado: "Presente" }) {
    this.assiduidade.push({ ...item });
    this.renderAssiduidade();
  }

  setAssiduidade(lista = []) {
    this.assiduidade = Array.isArray(lista) ? lista.map((x) => ({ ...x })) : [];
    this.renderAssiduidade();
  }

  getAssiduidade() {
    return this.assiduidade;
  }

  escapeHtml(str = "") {
    return String(str)
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;");
  }

  renderLista() {
    if (!this.listaEl) return;
    if (!this.medicos.length) {
      this.listaEl.innerHTML = `<p class="p-2 text-slate-400">Nenhum médico cadastrado.</p>`;
      return;
    }

    this.listaEl.innerHTML = this.medicos
      .map(
        (m) => `
        <div class="flex items-center justify-between px-3 py-1.5">
          <span>
            <strong>${this.escapeHtml(m.nome)}</strong>
            <span class="text-slate-500">— ${this.escapeHtml(m.especialidade)}</span>
          </span>
          <button type="button" data-remove-id="${m._id}" class="text-red-600 hover:underline">
            Remover
          </button>
        </div>`
      )
      .join("");

    this.listaEl.querySelectorAll("[data-remove-id]").forEach((btn) => {
      btn.addEventListener("click", () => this.removerMedico(btn.dataset.removeId));
    });
  }

  renderAssiduidade() {
    if (!this.linhasEl) return;

    this.linhasEl.innerHTML = this.assiduidade
      .map((row, i) => {
        const options = this.medicos
          .map((m) => {
            const val = this.escapeHtml(m.nome);
            const selected = m.nome === row.medico ? "selected" : "";
            return `<option value="${val}" ${selected}>${val} (${this.escapeHtml(m.especialidade)})</option>`;
          })
          .join("");

        return `
          <div class="grid grid-cols-12 gap-2 items-center bg-slate-50 p-2 rounded border">
            <select data-idx="${i}" data-field="medico" class="col-span-5 border rounded px-2 py-1 text-xs">
              <option value="">Selecionar médico...</option>
              ${options}
            </select>
            <input type="time" data-idx="${i}" data-field="entrada" value="${this.escapeHtml(row.entrada)}" class="col-span-2 border rounded px-2 py-1 text-xs" />
            <input type="time" data-idx="${i}" data-field="saida" value="${this.escapeHtml(row.saida)}" class="col-span-2 border rounded px-2 py-1 text-xs" />
            <select data-idx="${i}" data-field="estado" class="col-span-2 border rounded px-2 py-1 text-xs">
              ${["Presente", "Atraso", "Falta"]
                .map((e) => `<option value="${e}" ${row.estado === e ? "selected" : ""}>${e}</option>`)
                .join("")}
            </select>
            <button type="button" data-del-idx="${i}" class="no-print col-span-1 text-red-600 text-xs font-bold">✕</button>
          </div>`;
      })
      .join("");

    this.linhasEl.querySelectorAll("[data-field]").forEach((el) => {
      const handler = () => {
        const idx = Number(el.dataset.idx);
        const field = el.dataset.field;
        this.assiduidade[idx][field] = el.value;
      };
      el.addEventListener("change", handler);
    });

    this.linhasEl.querySelectorAll("[data-del-idx]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.dataset.delIdx);
        this.assiduidade.splice(idx, 1);
        this.renderAssiduidade();
      });
    });
  }
}
