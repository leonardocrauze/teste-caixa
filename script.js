// Busca os dados no localStorage ou cria um array vazio
let lancamentos = JSON.parse(localStorage.getItem('fluxoCaixa')) || [];

// Lista de serviços predefinidos (ordenados por preço)
const listaServicos = [
    { nome: 'Sobrancelha', valor: 10, icone: '✂️' },
    { nome: 'Freestyle', valor: 15, icone: '🎨' },
    { nome: 'Pezinho', valor: 15, icone: '📏' },
    { nome: 'Barba', valor: 30, icone: '🧔' },
    { nome: 'Corte Navalha', valor: 40, icone: '🪒' },
    { nome: 'Corte', valor: 40, icone: '💇‍♂️' },
    { nome: 'Barba + Pigment.', valor: 50, icone: '🧔🏻' },
    { nome: 'Luzes', valor: 60, icone: '✨' },
    { nome: 'Corte + Barba', valor: 65, icone: '💈' },
    { nome: 'Corte + Pigment.', valor: 65, icone: '🖌️' },
    { nome: 'Corte + Luzes', valor: 90, icone: '✨' },
    { nome: 'Pacote Simples', valor: 120, icone: '📦' },
    { nome: 'Nevou', valor: 120, icone: '❄️' },
    { nome: 'Pacote Completo', valor: 160, icone: '🌟' },
    { nome: 'Nevou + Corte', valor: 160, icone: '❄️💈' }
];

// Desenha os botões na tela
function renderizarServicos() {
    const grid = document.getElementById('services-grid');
    
    listaServicos.forEach(servico => {
        const button = document.createElement('button');
        button.className = 'service-card';
        button.onclick = () => adicionarLancamentoPredefinido(servico.nome, servico.valor);
        
        button.innerHTML = `
            <div class="img-placeholder">${servico.icone}</div>
            <span class="service-name">${servico.nome}</span>
            <span class="service-price">R$ ${servico.valor.toFixed(2).replace('.', ',')}</span>
        `;
        
        grid.appendChild(button);
    });
}

// Salva o lançamento recebendo os dados do botão COM confirmação
function adicionarLancamentoPredefinido(descricao, valor) {
    // Cria a mensagem de confirmação
    const mensagem = `Confirmar o lançamento de:\n${descricao} - R$ ${valor.toFixed(2).replace('.', ',')}?`;
    
    // O confirm() abre a janela e retorna true (OK) ou false (Cancelar)
    if (confirm(mensagem)) {
        const novoLancamento = {
            descricao: descricao,
            valor: valor,
            data: new Date().toISOString()
        };

        lancamentos.push(novoLancamento);
        // Salva com quebra de linha de 2 espaços no localStorage
        localStorage.setItem('fluxoCaixa', JSON.stringify(lancamentos, null, 2));

        atualizarDashboard();
    }
}

// Calcula e atualiza os resumos no topo
function atualizarDashboard() {
    const agora = new Date();
    
    let totalHoje = 0;
    let totalSemana = 0;
    let totalMes = 0;

    lancamentos.forEach(item => {
        const dataItem = new Date(item.data);
        const diffTempo = agora - dataItem;
        const diffDias = diffTempo / (1000 * 3600 * 24);

        if (dataItem.getDate() === agora.getDate() &&
            dataItem.getMonth() === agora.getMonth() &&
            dataItem.getFullYear() === agora.getFullYear()) {
            totalHoje += item.valor;
        }

        if (diffDias <= 7) {
            totalSemana += item.valor;
        }

        if (dataItem.getMonth() === agora.getMonth() &&
            dataItem.getFullYear() === agora.getFullYear()) {
            totalMes += item.valor;
        }
    });

    document.getElementById('total-hoje').innerText = formatarMoeda(totalHoje);
    document.getElementById('total-semana').innerText = formatarMoeda(totalSemana);
    document.getElementById('total-mes').innerText = formatarMoeda(totalMes);
}

// Formata os números para R$
function formatarMoeda(valor) {
    return valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
}

// Inicia as funções ao carregar a página
renderizarServicos();
atualizarDashboard();

// Função atualizada com a soma dinâmica (SUBTOTAL) no final
async function exportarParaExcel() {
    if (lancamentos.length === 0) {
        alert("Não há dados para exportar ainda.");
        return;
    }

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Lançamentos');

    // Configura as colunas
    worksheet.columns = [
        { header: 'Data', key: 'data', width: 15 },
        { header: 'Hora', key: 'hora', width: 15 },
        { header: 'Serviço', key: 'servico', width: 35 },
        { header: 'Valor', key: 'valor', width: 20 }
    ];

    // Customiza o visual do Cabeçalho (Linha 1)
    const linhaCabecalho = worksheet.getRow(1);
    linhaCabecalho.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    linhaCabecalho.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF27AE60' } 
    };

    // Adiciona os filtros nas colunas
    worksheet.autoFilter = 'A1:D1';

    // Adiciona os lançamentos nas linhas
    [...lancamentos].reverse().forEach(item => {
        const dataObj = new Date(item.data);
        worksheet.addRow({
            data: dataObj.toLocaleDateString('pt-BR'),
            hora: dataObj.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }),
            servico: item.descricao,
            valor: item.valor
        });
    });

    // Pega o número da última linha com dados (ex: se tem 10 lançamentos, a última é a 11 por causa do cabeçalho)
    const ultimaLinhaDados = worksheet.lastRow.number;
    const linhaDoTotal = ultimaLinhaDados + 1;

    // Adiciona a linha de TOTAL dinâmico no final
    const rowTotal = worksheet.getRow(linhaDoTotal);
    rowTotal.getCell('servico').value = 'TOTAL (Filtrado):';
    rowTotal.getCell('servico').font = { bold: true };
    rowTotal.getCell('servico').alignment = { horizontal: 'right' }; // Alinha o texto à direita
    
    // A Mágica do SUBTOTAL: O código 109 soma ignorando as linhas ocultas pelo filtro
    rowTotal.getCell('valor').value = { formula: `SUBTOTAL(109, D2:D${ultimaLinhaDados})` };
    rowTotal.getCell('valor').font = { bold: true };

    // Formata a coluna D inteira para Moeda (R$), incluindo a linha do total
    worksheet.getColumn('valor').numFmt = '"R$" #,##0.00';

    // Processa o arquivo e faz o download
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    
    const dataHoje = new Date().toLocaleDateString('pt-BR').replace(/\//g, '-');
    link.download = `fluxo_de_caixa_${dataHoje}.xlsx`;
    
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}