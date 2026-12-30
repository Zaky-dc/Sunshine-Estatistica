const API_MEDICOS = "/api/medicos";

function horaParaMinutos(horaStr = "") {
  const match = /^(\d{2}):(\d{2})$/.exec(String(horaStr).trim());
  if (!match) return null;
  const h = Number(match[1]);
  const m = Number(match[2]);
  if (h > 23 || m > 59) return null;
  return h * 60 + m;
}

export function avaliarAssiduidadeLinha(row = {}, toleranciaMin = 0) {
  const estado = row.estado || "Presente";
  if (estado === "Falta") {
    return {
      atrasoMin: 0,
      permanenciaMin: null,
      badge: "Falta",
      classe: "bg-red-100 text-red-700",
    };
  }

  const minAgenda = horaParaMinutos(row.horaAgenda);
  const minChegada = horaParaMinutos(row.horaChegada);
  const minSaida = horaParaMinutos(row.horaSaida);

  let permanenciaMin = null;
  if (minChegada !== null && minSaida !== null) {
    permanenciaMin =
      minSaida >= minChegada ? minSaida - minChegada : 24 * 60 - minChegada + minSaida;
  }

  if (minAgenda === null || minChegada === null) {
    return {
      atrasoMin: 0,
      permanenciaMin,
      badge: "Pendente",
      classe: "bg-slate-100 text-slate-600",
    };
  }

  let diff = minChegada - minAgenda;
  if (diff < -12 * 60) diff += 24 * 60;

  if (diff > toleranciaMin) {
    return {
      atrasoMin: diff,
      permanenciaMin,
      badge: `Atrasou ${diff} min`,
      classe: "bg-amber-100 text-amber-800",
    };
  }

  return {
    atrasoMin: 0,
    permanenciaMin,
    badge: "No horário",
    classe: "bg-emerald-100 text-emerald-700",
  };
}

export function extrairMedicosDoWorkbook(workbook) {
  const mapa = new Map();

  const adicionar = (nomeRaw, espRaw) => {
    const nome = String(nomeRaw ?? "").replace(/\s+/g, " ").trim();
    const esp = String(espRaw ?? "").replace(/\s+/g, " ").trim();

    if (!nome || !esp) return;
    const nomeLow = nome.toLowerCase();
    const espLow = esp.toLowerCase();

    if (
      nomeLow === "nome de medico" ||
      nomeLow === "nome" ||
      nomeLow === "medico" ||
      espLow === "especialidade" ||
      espLow === "agenda de doctoures"
    ) {
      return;
    }
    if (/^[\d\s/+-]+$/.test(esp) || /^[\d\s/+-]+$/.test(nome)) return;

    if (!mapa.has(nomeLow)) {
      mapa.set(nomeLow, { nome, especialidade: esp });
    }
  };

  for (const sheetName of workbook.SheetNames || []) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;

    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    if (!rows.length) continue;

    let headerIdx = -1;
    let colNome = -1;
    let colEsp = -1;

    for (let i = 0; i < Math.min(rows.length, 10); i++) {
      const cells = rows[i].map((c) => String(c ?? "").trim().toLowerCase());
      const idxNome = cells.findIndex(
        (c) => c.includes("nome de medico") || c === "nome" || c === "médico"
      );
      const idxEsp = cells.findIndex((c) => c.includes("especialidade"));
      if (idxNome !== -1 && idxEsp !== -1) {
        headerIdx = i;
        colNome = idxNome;
        colEsp = idxEsp;
        break;
      }
    }

    if (headerIdx !== -1) {
      let ultimaEsp = "";
      for (let i = headerIdx + 1; i < rows.length; i++) {
        const r = rows[i];
        const espAtual = String(r[colEsp] ?? "").trim();
        if (espAtual && !/^[\d\s/+-]+$/.test(espAtual)) ultimaEsp = espAtual;
        adicionar(r[colNome], espAtual || ultimaEsp);
      }
      continue;
    }

    for (const row of rows) {
      adicionar(row[1], row[2]);
    }
  }

  return Array.from(mapa.values());
}

export class GestorMedicos {
  constructor({
    listaElId = "listaMedicosGestao",
    linhasElId = "linhasAssiduidadeMedicos",
    resumoElId = "resumoAtrasosMedicos",
    nomeInputId = "novoMedNome",
    espInputId = "novoMedEsp",
    btnAddId = "btnAddMed",
    btnLinhaId = "btnAddLinhaAssid",
    importInputId = "inputAgendaMedicos",
    toleranciaMin = 0,
    onStatus = () => {},
  } = {}) {
    this.listaEl = document.getElementById(listaElId);
    this.linhasEl = document.getElementById(linhasElId);
    this.resumoEl = document.getElementById(resumoElId);
    this.nomeInput = document.getElementById(nomeInputId);
    this.espInput = document.getElementById(espInputId);
    this.btnAdd = document.getElementById(btnAddId);
    this.btnLinha = document.getElementById(btnLinhaId);
    this.importInput = document.getElementById(importInputId);
    this.toleranciaMin = toleranciaMin;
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
    this.importInput?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        await this.importarExcelMedicos(file);
      } catch (err) {
        this.onStatus(`Erro ao importar agenda: ${err.message}`, true);
      } finally {
        e.target.value = "";
      }
    });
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

  async importarExcelMedicos(file) {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(new Uint8Array(buffer), { type: "array" });
    const lista = extrairMedicosDoWorkbook(wb);

    if (!lista.length) {
      this.onStatus("Não foi possível extrair médicos válidos desse ficheiro.", true);
      return;
    }

    const resp = await fetch(API_MEDICOS, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ lista }),
    });
    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);

    const json = await resp.json();
    await this.carregar();
    this.onStatus(`${json.importados} médicos importados/atualizados no MongoDB.`);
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

  adicionarLinha(
    item = {
      medico: "",
      especialidade: "",
      horaAgenda: "",
      horaChegada: "",
      horaSaida: "",
      estado: "Presente",
    }
  ) {
    this.assiduidade.push({ ...item });
    this.renderAssiduidade();
  }

  setAssiduidade(lista = []) {
    this.assiduidade = Array.isArray(lista)
      ? lista.map((x) => ({
          medico: x.medico || "",
          especialidade: x.especialidade || "",
          horaAgenda: x.horaAgenda || x.agendada || "",
          horaChegada: x.horaChegada || x.chegada || x.entrada || "",
          horaSaida: x.horaSaida || x.saida || "",
          estado: x.estado || "Presente",
        }))
      : [];
    this.renderAssiduidade();
  }

  getAssiduidade() {
    return this.assiduidade;
  }

  getResumoAssiduidade() {
    const linhas = this.assiduidade.map((row) => {
      const info = avaliarAssiduidadeLinha(row, this.toleranciaMin);
      return {
        ...row,
        atrasoMin: info.atrasoMin,
        permanenciaMin: info.permanenciaMin,
        situacao: info.badge,
      };
    });

    return {
      linhas,
      totalMedicos: linhas.length,
      totalAtrasos: linhas.filter((l) => l.atrasoMin > 0).length,
      minutosAtrasoTotal: linhas.reduce((acc, l) => acc + l.atrasoMin, 0),
      totalFaltas: linhas.filter((l) => l.estado === "Falta").length,
    };
  }

  escapeHtml(str = "") {
    return String(str)
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;");
  }

  normalizarTexto(txt = "") {
    return String(txt)
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .trim();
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
          <button type="button" data-remove-id="${m._id}" class="text-red-600 hover:underline">Remover</button>
        </div>`
      )
      .join("");

    this.listaEl.querySelectorAll("[data-remove-id]").forEach((btn) => {
      btn.addEventListener("click", () => this.removerMedico(btn.dataset.removeId));
    });
  }

  atualizarBadgeLinha(idx) {
    const row = this.assiduidade[idx];
    const badgeEl = this.linhasEl?.querySelector(`[data-calc-idx="${idx}"]`);
    if (!row || !badgeEl) return;

    const info = avaliarAssiduidadeLinha(row, this.toleranciaMin);
    badgeEl.textContent = info.badge;
    badgeEl.className = `text-[11px] font-semibold px-2 py-0.5 rounded whitespace-nowrap ${info.classe}`;
    this.renderResumo();
  }

  renderResumo() {
    if (!this.resumoEl) return;
    const r = this.getResumoAssiduidade();
    this.resumoEl.textContent =
      `Registos: ${r.totalMedicos} · Atrasos: ${r.totalAtrasos} (${r.minutosAtrasoTotal} min) · Faltas: ${r.totalFaltas}`;
  }

  renderAssiduidade() {
    if (!this.linhasEl) return;

    this.linhasEl.innerHTML = this.assiduidade
      .map((row, i) => {
        const info = avaliarAssiduidadeLinha(row, this.toleranciaMin);
        return `
          <div class="grid grid-cols-12 gap-2 items-center bg-slate-50 p-2 rounded border">
            <div class="relative col-span-3">
              <input type="text" placeholder="Nome do médico..." value="${this.escapeHtml(row.medico || "")}"
                data-auto-idx="${i}" autocomplete="off" class="w-full border rounded px-2 py-1 text-xs bg-white" />
              <div data-suggest-idx="${i}"
                class="hidden absolute z-20 left-0 right-0 mt-1 bg-white border border-slate-300 rounded-lg shadow-lg max-h-48 overflow-y-auto text-xs"></div>
            </div>
            <input type="text" readonly placeholder="Especialidade" value="${this.escapeHtml(row.especialidade || "")}"
              data-esp-idx="${i}" class="col-span-2 border rounded px-2 py-1 text-xs bg-slate-100 text-slate-600" />
            <div class="col-span-1">
              <span class="block text-[10px] text-slate-400">Agenda</span>
              <input type="time" data-idx="${i}" data-field="horaAgenda" value="${this.escapeHtml(row.horaAgenda || "")}"
                class="w-full border rounded px-1 py-1 text-xs bg-white" />
            </div>
            <div class="col-span-1">
              <span class="block text-[10px] text-slate-400">Chegada</span>
              <input type="time" data-idx="${i}" data-field="horaChegada" value="${this.escapeHtml(row.horaChegada || "")}"
                class="w-full border rounded px-1 py-1 text-xs bg-white" />
            </div>
            <div class="col-span-1">
              <span class="block text-[10px] text-slate-400">Saída</span>
              <input type="time" data-idx="${i}" data-field="horaSaida" value="${this.escapeHtml(row.horaSaida || "")}"
                class="w-full border rounded px-1 py-1 text-xs bg-white" />
            </div>
            <select data-idx="${i}" data-field="estado" class="col-span-1 border rounded px-1 py-1 text-xs bg-white">
              ${["Presente", "Atraso", "Falta"]
                .map((e) => `<option value="${e}" ${row.estado === e ? "selected" : ""}>${e}</option>`)
                .join("")}
            </select>
            <div class="col-span-2 flex items-center justify-between gap-1">
              <span data-calc-idx="${i}" class="text-[11px] font-semibold px-2 py-0.5 rounded whitespace-nowrap ${info.classe}">
                ${this.escapeHtml(info.badge)}
              </span>
              <button type="button" data-del-idx="${i}" class="no-print text-red-600 text-xs font-bold px-1">✕</button>
            </div>
          </div>`;
      })
      .join("");

    this.linhasEl.querySelectorAll("[data-field]").forEach((el) => {
      const onChange = () => {
        const idx = Number(el.dataset.idx);
        const field = el.dataset.field;
        this.assiduidade[idx][field] = el.value;
        this.atualizarBadgeLinha(idx);
      };
      el.addEventListener("input", onChange);
      el.addEventListener("change", onChange);
    });

    this.linhasEl.querySelectorAll("[data-del-idx]").forEach((btn) => {
      btn.addEventListener("click", () => {
        this.assiduidade.splice(Number(btn.dataset.delIdx), 1);
        this.renderAssiduidade();
      });
    });

    this.ligarAutocomplete();
    this.renderResumo();
  }

  ligarAutocomplete() {
    this.linhasEl?.querySelectorAll("[data-auto-idx]").forEach((input) => {
      const idx = Number(input.dataset.autoIdx);
      const box = this.linhasEl.querySelector(`[data-suggest-idx="${idx}"]`);

      const renderSugestoes = () => {
        const termo = this.normalizarTexto(input.value);
        const matches = this.medicos
          .filter((m) => this.normalizarTexto(`${m.nome} ${m.especialidade}`).includes(termo))
          .slice(0, 8);

        if (!matches.length) {
          box.innerHTML = `<div class="px-3 py-2 text-slate-400">Sem correspondência</div>`;
          box.classList.remove("hidden");
          return;
        }

        box.innerHTML = matches
          .map(
            (m) => `
            <button type="button" data-nome="${this.escapeHtml(m.nome)}" data-esp="${this.escapeHtml(m.especialidade)}"
              class="w-full text-left px-3 py-1.5 hover:bg-blue-50 flex items-center justify-between gap-2">
              <span class="font-medium text-slate-800">${this.escapeHtml(m.nome)}</span>
              <span class="text-[11px] text-slate-500 shrink-0">${this.escapeHtml(m.especialidade)}</span>
            </button>`
          )
          .join("");
        box.classList.remove("hidden");

        box.querySelectorAll("button").forEach((btn) => {
          btn.addEventListener("mousedown", (e) => {
            e.preventDefault();
            this.assiduidade[idx].medico = btn.dataset.nome;
            this.assiduidade[idx].especialidade = btn.dataset.esp;
            input.value = btn.dataset.nome;
            const espEl = this.linhasEl.querySelector(`[data-esp-idx="${idx}"]`);
            if (espEl) espEl.value = btn.dataset.esp;
            box.classList.add("hidden");
          });
        });
      };

      input.addEventListener("focus", renderSugestoes);
      input.addEventListener("input", () => {
        this.assiduidade[idx].medico = input.value;
        renderSugestoes();
      });
      input.addEventListener("blur", () => setTimeout(() => box.classList.add("hidden"), 120));
    });
  }
}
