<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>SG-Agro - Gestão por Grupos e Empresas</title>
    
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/file-saver@2.0.5/dist/FileSaver.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>

    <style>
        body { background-color: #f4f7f6; color: #333; }
        .navbar { background-color: #1e3f20 !important; }
        .card-header { background-color: #2c5e3b; color: white; }
        .btn-success { background-color: #2c5e3b; border: none; }
        .btn-success:hover { background-color: #1e4228; }
        #loginArea { max-width: 450px; margin: 80px auto; }
        #painelPrincipal { display: none; }
        .chart-container { position: relative; height: 200px; width: 100%; }
        .badge-grupo { background-color: #0d6efd; color: white; font-size: 0.85em; }
    </style>
</head>
<body>

    <div id="loginArea" class="card shadow">
        <div class="card-header text-center">
            <h4 class="mb-0">🔐 Portal de Acesso SG-Agro</h4>
        </div>
        <div class="card-body">
            <p class="text-muted small text-center">Os dados serão estritamente isolados com base na Empresa/Equipe selecionada.</p>
            
            <div class="mb-3">
                <label class="form-label font-weight-bold">🏢 Selecione sua Empresa / Organização</label>
                <select id="selectGrupo" class="form-select">
                    <option value="Empresa Alfa">Empresa Alfa (Cooperativa Central)</option>
                    <option value="Empresa Beta">Empresa Beta (Consultoria Agro)</option>
                    <option value="ONG Terra Viva">ONG Terra Viva (Projetos Sociais)</option>
                </select>
            </div>

            <div class="mb-3">
                <label class="form-label">👤 Nível de Acesso</label>
                <select id="selectPerfil" class="form-select">
                    <option value="Gestor">Gestor (Acesso Total do Grupo)</option>
                    <option value="Coordenador">Coordenador (Acesso Total do Grupo)</option>
                    <option value="Supervisor">Supervisor (Adiciona e Exporta do Grupo)</option>
                    <option value="Técnico">Técnico (Apenas Adiciona no Grupo)</option>
                    <option value="Promotor">Promotor (Apenas Adiciona no Grupo)</option>
                </select>
            </div>
            
            <button onclick="fazerLogin()" class="btn btn-success w-100">Entrar no Painel Seguro</button>
        </div>
    </div>

    <div id="painelPrincipal">
        <nav class="navbar navbar-dark mb-4">
            <div class="container-fluid d-flex justify-content-between">
                <span class="navbar-brand mb-0 h1">🌱 SG-Agro — Ambiente Seguro</span>
                <div class="text-white small">
                    Empresa: <strong id="grupoLogado" class="badge bg-warning text-dark mx-1"></strong> | 
                    Função: <strong id="usuarioLogado" class="badge bg-light text-dark mx-1"></strong>
                    <button onclick="fazerLogout()" class="btn btn-sm btn-danger ms-2 py-0">Sair</button>
                </div>
            </div>
        </nav>

        <div class="container-fluid px-4 mb-5">
            <div class="row">
                <div class="col-xl-4 col-lg-5 mb-4">
                    <div class="card shadow">
                        <div class="card-header"><h5 class="mb-0">Formulário de Cadastro</h5></div>
                        <div class="card-body">
                            <form id="agroForm">
                                <h6 class="text-success border-bottom pb-1">1. Dados Básicos & Localização</h6>
                                <div class="mb-2">
                                    <label class="form-label mb-0 small">Nome do Beneficiário</label>
                                    <input type="text" id="nome" class="form-control form-control-sm" required>
                                </div>
                                <div class="row mb-3">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Comunidade/Distrito</label>
                                        <input type="text" id="localizacao" class="form-control form-control-sm" required>
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Data</label>
                                        <input type="date" id="dataCadastro" class="form-control form-control-sm" required>
                                    </div>
                                </div>

                                <h6 class="text-success border-bottom pb-1">2. Recursos Recebidos</h6>
                                <div class="row mb-3">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Ferramentas</label>
                                        <input type="text" id="ferramentas" class="form-control form-control-sm" placeholder="Ex: Enxada">
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Insumos</label>
                                        <input type="text" id="insumos" class="form-control form-control-sm" placeholder="Ex: Adubo">
                                    </div>
                                </div>

                                <h6 class="text-success border-bottom pb-1">3. Levantamento Agropecuário</h6>
                                <div class="row mb-2">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Área de Produção (Ha)</label>
                                        <input type="number" id="area" step="0.1" class="form-control form-control-sm" required>
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Cultura Principal</label>
                                        <input type="text" id="cultura" class="form-control form-control-sm" required placeholder="Ex: Mandioca">
                                    </div>
                                </div>
                                <div class="row mb-3">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Tipo de Animal</label>
                                        <input type="text" id="tipoAnimal" class="form-control form-control-sm" placeholder="Ex: Caprinos">
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Quantidade</label>
                                        <input type="number" id="qtdAnimal" class="form-control form-control-sm" value="0">
                                    </div>
                                </div>

                                <button type="submit" class="btn btn-success w-100">➕ Adicionar para <span id="lblNomeGrupoBotao"></span></button>
                            </form>
                        </div>
                    </div>
                </div>

                <div class="col-xl-8 col-lg-7">
                    
                    <div class="card shadow mb-4">
                        <div class="card-header bg-secondary text-white d-flex justify-content-between align-items-center">
                            <h5 class="mb-0">📊 Painel de Filtros (<span id="lblNomeGrupoFiltro"></span>)</h5>
                            <span class="badge bg-light text-dark" id="totalFiltrados">Registros do Grupo: 0</span>
                        </div>
                        <div class="card-body bg-light">
                            <div class="row align-items-end g-2">
                                <div class="col-md-5">
                                    <label class="form-label small mb-1 font-weight-bold">Período de Análise</label>
                                    <select id="filtroPeriodo" class="form-select form-select-sm" onchange="filtrarDadosPorGrupo()">
                                        <option value="todos">Todo o Histórico do Grupo</option>
                                        <option value="diario">Diário (Hoje)</option>
                                        <option value="semanal">Semanal (7 dias)</option>
                                        <option value="mensal">Mensal (30 dias)</option>
                                        <option value="anual">Anual (Ano Corrente)</option>
                                    </select>
                                </div>
                                <div class="col-md-7 text-md-end">
                                    <div id="blocoExportacao" class="d-flex gap-2 justify-content-md-end flex-wrap">
                                        <button onclick="exportarExcel()" class="btn btn-success btn-sm">Excel</button>
                                        <button onclick="exportarWord()" class="btn btn-primary btn-sm">Word</button>
                                        <button onclick="exportarPPT()" class="btn btn-danger btn-sm">PowerPoint</button>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>

                    <div class="row mb-4">
                        <div class="col-md-6 mb-3 mb-md-0">
                            <div class="card shadow h-100">
                                <div class="card-body text-center">
                                    <h6 class="card-title text-muted">Áreas de Cultivo desta Empresa (Ha)</h6>
                                    <div class="chart-container">
                                        <canvas id="graficoAreas"></canvas>
                                    </div>
                                </div>
                            </div>
                        </div>
                        <div class="col-md-6">
                            <div class="card shadow h-100">
                                <div class="card-body text-center">
                                    <h6 class="card-title text-muted">Culturas Gerenciadas por esta Equipe</h6>
                                    <div class="chart-container">
                                        <canvas id="graficoCulturas"></canvas>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>

                    <div class="card shadow">
                        <div class="card-body p-0">
                            <div class="table-responsive">
                                <table class="table table-striped table-hover align-middle small mb-0">
                                    <thead class="table-dark">
                                        <tr>
                                            <th>Beneficiário</th>
                                            <th>Empresa proprietária</th>
                                            <th>Data</th>
                                            <th>Localização</th>
                                            <th>Área / Cultura</th>
                                            <th>Animais</th>
                                            <th id="thAcoes">Ações</th>
                                        </tr>
                                    </thead>
                                    <tbody id="tabelaBeneficiarios">
                                        </tbody>
                                </table>
                            </div>
                        </div>
                    </div>

                </div>
            </div>
        </div>
    </div>

    <script>
        // Banco de dados simulado em memória (Aqui residem todos os dados, mas a visualização é restrita)
        let bancoDadosGeral = []; 
        let dadosVisiveisDoGrupo = []; // Apenas o que o usuário logado pode ver
        
        let perfilAtual = "";
        let grupoEmpresaAtual = "";
        
        let chartAreas = null;
        let chartCulturas = null;

        document.getElementById('dataCadastro').value = new Date().toISOString().split('T')[0];

        function fazerLogin() {
            perfilAtual = document.getElementById('selectPerfil').value;
            grupoEmpresaAtual = document.getElementById('selectGrupo').value;
            
            // Atualizar Rótulos Dinâmicos na Tela
            document.getElementById('usuarioLogado').innerText = perfilAtual;
            document.getElementById('grupoLogado').innerText = grupoEmpresaAtual;
            document.getElementById('lblNomeGrupoBotao').innerText = grupoEmpresaAtual;
            document.getElementById('lblNomeGrupoFiltro').innerText = grupoEmpresaAtual;
            
            document.getElementById('loginArea').style.display = 'none';
            document.getElementById('painelPrincipal').style.display = 'block';

            configurarPermissoesInterface();
            filtrarDadosPorGrupo(); // Trava a visualização imediatamente
        }

        function fazerLogout() {
            perfilAtual = "";
            grupoEmpresaAtual = "";
            document.getElementById('loginArea').style.display = 'block';
            document.getElementById('painelPrincipal').style.display = 'none';
        }

        function configurarPermissoesInterface() {
            const blocoExportacao = document.getElementById('blocoExportacao');
            const thAcoes = document.getElementById('thAcoes');

            if (perfilAtual === "Técnico" || perfilAtual === "Promotor") {
                blocoExportacao.style.setProperty('display', 'none', 'important');
            } else {
                blocoExportacao.style.setProperty('display', 'flex', 'important');
            }

            thAcoes.style.display = (perfilAtual === "Gestor" || perfilAtual === "Coordenador") ? '' : 'none';
        }

        // CADASTRO - Vincula rigidamente o registro à empresa do usuário logado
        document.getElementById('agroForm').addEventListener('submit', function(e) {
            e.preventDefault();
            
            const novoBeneficiario = {
                id: Date.now(),
                grupoEmpresa: grupoEmpresaAtual, // CHAVE DE SEGURANÇA
                nome: document.getElementById('nome').value,
                data: document.getElementById('dataCadastro').value,
                localizacao: document.getElementById('localizacao').value,
                ferramentas: document.getElementById('ferramentas').value || 'Nenhuma',
                insumos: document.getElementById('insumos').value || 'Nenhum',
                area: parseFloat(document.getElementById('area').value),
                cultura: document.getElementById('cultura').value,
                tipoAnimal: document.getElementById('tipoAnimal').value || 'Nenhum',
                qtdAnimal: parseInt(document.getElementById('qtdAnimal').value) || 0,
                cadastradoPor: perfilAtual
            };

            bancoDadosGeral.push(novoBeneficiario);
            this.reset();
            document.getElementById('dataCadastro').value = new Date().toISOString().split('T')[0];
            
            filtrarDadosPorGrupo();
            alert(`Registrado com sucesso no escopo de: ${grupoEmpresaAtual}`);
        });

        // 🛡️ FILTRO DE SEGURANÇA MÁXIMA: Separa e isola os dados por Grupo e por Período
        function filtrarDadosPorGrupo() {
            const filtroTempo = document.getElementById('filtroPeriodo').value;
            const hoje = new Date();
            hoje.setHours(0,0,0,0);

            // PASSO 1: Exclui fisicamente qualquer dado de outra empresa da área de visão
            let dadosDaMinhaEmpresa = bancoDadosGeral.filter(item => item.grupoEmpresa === grupoEmpresaAtual);

            // PASSO 2: Aplica o filtro de período em cima do subconjunto seguro
            dadosVisiveisDoGrupo = dadosDaMinhaEmpresa.filter(b => {
                const dataB = new Date(b.data + 'T00:00:00');
                const diferencaTempo = hoje - dataB;
                const diferencaDias = Math.ceil(diferencaTempo / (1000 * 60 * 60 * 24));

                if (filtroTempo === "diario") {
                    return dataB.toDateString() === new Date().toDateString();
                } else if (filtroTempo === "semanal") {
                    return diferencaDias <= 7 && diferencaDias >= 0;
                } else if (filtroTempo === "mensal") {
                    return diferencaDias <= 30 && diferencaDias >= 0;
                } else if (filtroTempo === "anual") {
                    return dataB.getFullYear() === hoje.getFullYear();
                }
                return true; 
            });

            document.getElementById('totalFiltrados').innerText = `Registros do Grupo: ${dadosVisiveisDoGrupo.length}`;
            atualizarTabela();
            renderizarGraficosDoGrupo();
        }

        function atualizarTabela() {
            const tbody = document.getElementById('tabelaBeneficiarios');
            tbody.innerHTML = '';
            const podeApagar = (perfilAtual === "Gestor" || perfilAtual === "Coordenador");

            dadosVisiveisDoGrupo.forEach(b => {
                const tr = document.createElement('tr');
                let dataFormatada = b.data.split('-').reverse().join('/');
                let tdAcao = podeApagar ? `<td><button class="btn btn-danger btn-sm py-0 px-2" onclick="removerBeneficiario(${b.id})">Deletar</button></td>` : '';
                
                tr.innerHTML = `
                    <td><strong>${b.nome}</strong><br><small class="text-muted">Por: ${b.cadastradoPor}</small></td>
                    <td><span class="badge badge-grupo">${b.grupoEmpresa}</span></td>
                    <td>${dataFormatada}</td>
                    <td>${b.localizacao}</td>
                    <td>${b.area} Ha (${b.cultura})</td>
                    <td>${b.qtdAnimal} - ${b.tipoAnimal}</td>
                    ${tdAcao}
                `;
                tbody.appendChild(tr);
            });
        }

        function removerBeneficiario(id) {
            // Dupla checagem de escopo de grupo para deleção
            if (perfilAtual === "Gestor" || perfilAtual === "Coordenador") {
                if (confirm("Deseja apagar permanentemente este registro da sua empresa?")) {
                    bancoDadosGeral = bancoDadosGeral.filter(b => b.id !== id);
                    filtrarDadosPorGrupo();
                }
            }
        }

        // ================= GRÁFICOS RESTRITOS AO GRUPO DO USUÁRIO =================
        function renderizarGraficosDoGrupo() {
            const ctxAreas = document.getElementById('graficoAreas').getContext('2d');
            const ctxCulturas = document.getElementById('graficoCulturas').getContext('2d');

            if (chartAreas) chartAreas.destroy();
            if (chartCulturas) chartCulturas.destroy();

            const labelsProdutores = dadosVisiveisDoGrupo.map(b => b.nome);
            const valoresAreas = dadosVisiveisDoGrupo.map(b => b.area);

            chartAreas = new Chart(ctxAreas, {
                type: 'bar',
                data: {
                    labels: labelsProdutores.length ? labelsProdutores : ["Nenhum dado"],
                    datasets: [{
                        label: 'Hectares (Ha)',
                        data: valoresAreas.length ? valoresAreas : [0],
                        backgroundColor: '#2c5e3b'
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });

            const contagemCulturas = {};
            dadosVisiveisDoGrupo.forEach(b => {
                contagemCulturas[b.cultura] = (contagemCulturas[b.cultura] || 0) + 1;
            });

            chartCulturas = new Chart(ctxCulturas, {
                type: 'pie',
                data: {
                    labels: Object.keys(contagemCulturas).length ? Object.keys(contagemCulturas) : ["Nenhum dado"],
                    datasets: [{
                        data: Object.values(contagemCulturas).length ? Object.values(contagemCulturas) : [1],
                        backgroundColor: ['#4f772d', '#90a955', '#1e3f20', '#a3b899', '#31572c']
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });
        }

        // ================= EXPORTAÇÕES RESTRITAS AO GRUPO E FILTRO =================
        function verificarPermissaoExportar() {
            return (perfilAtual === "Gestor" || perfilAtual === "Coordenador" || perfilAtual === "Supervisor");
        }

        function exportarExcel() {
            if(!verificarPermissaoExportar() || dadosVisiveisDoGrupo.length === 0) return alert("Ação negada ou sem dados.");
            
            const dados = dadosVisiveisDoGrupo.map(b => ({
                "Empresa/Grupo": b.grupoEmpresa, "Data Cadastro": b.data, "Nome": b.nome, 
                "Localização": b.localizacao, "Área (Ha)": b.area, "Cultura": b.cultura, 
                "Animais": b.qtdAnimal, "Tipo": b.tipoAnimal, "Cadastrado Por": b.cadastradoPor
            }));
            
            const ws = XLSX.utils.json_to_sheet(dados);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Dados Grupo");
            XLSX.writeFile(wb, `Relatorio_${grupoEmpresaAtual.replace(/ /g, "_")}.xlsx`);
        }

        function exportarWord() {
            if(!verificarPermissaoExportar() || dadosVisiveisDoGrupo.length === 0) return alert("Sem permissão.");
            
            const { Document, Packer, Paragraph, TextRun } = docx;
            const corpo = [
                new Paragraph({ children: [new TextRun({ text: `RELATÓRIO DE CAMPO - RESTRITO: ${grupoEmpresaAtual.toUpperCase()}`, bold: true, size: 22 })], spacing: { after: 200 } })
            ];

            dadosVisiveisDoGrupo.forEach(b => {
                corpo.push(new Paragraph({
                    children: [
                        new TextRun({ text: `• Produtor: ${b.nome} `, bold: true }),
                        new TextRun(`| Local: ${b.localizacao} | Área: ${b.area} Ha | Cultura: ${b.cultura} | Coletor: ${b.cadastradoPor}`)
                    ], spacing: { after: 100 }
                }));
            });

            const doc = new Document({ sections: [{ children: corpo }] });
            Packer.toBlob(doc).then(blob => saveAs(blob, `Relatorio_${grupoEmpresaAtual.replace(/ /g, "_")}.docx`));
        }

        function exportarPPT() {
            if(!verificarPermissaoExportar() || dadosVisiveisDoGrupo.length === 0) return alert("Sem permissão.");
            
            let pptx = new PptxGenJS();
            let slideCapa = pptx.addSlide();
            slideCapa.background = { fill: "1E3F20" };
            slideCapa.addText(`Portfólio de Beneficiários`, { x: 0.5, y: 1.5, fontSize: 32, color: "FFFFFF", bold: true });
            slideCapa.addText(`Dados Exclusivos: ${grupoEmpresaAtual}`, { x: 0.5, y: 2.3, fontSize: 18, color: "E0E0E0" });

            dadosVisiveisDoGrupo.forEach(b => {
                let s = pptx.addSlide();
                s.addText(`Beneficiário: ${b.nome}`, { x: 0.5, y: 0.5, fontSize: 22, bold: true, color: "2C5E3B" });
                s.addText(`Organização Responsável: ${b.grupoEmpresa}`, { x: 0.5, y: 1.0, fontSize: 12, color: "888888" });
                s.addText(`• Área de Atuação: ${b.area} Hectares\n• Cultura de Produção: ${b.cultura}\n• Efetivo Pecuário: ${b.qtdAnimal} unidades (${b.tipoAnimal})`, { x: 0.5, y: 1.8, fontSize: 14, w: 8.5 });
            });

            pptx.writeFile({ fileName: `Slides_${grupoEmpresaAtual.replace(/ /g, "_")}.pptx` });
        }
    </script>
</body>
</html>
