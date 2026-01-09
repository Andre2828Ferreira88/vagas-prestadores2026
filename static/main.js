document.addEventListener("DOMContentLoaded", function () {

    const tabela = document.getElementById("tabela-vagas");
    const linhas = tabela.querySelectorAll("tbody tr");

    const inputBusca = document.getElementById("busca");
    const filtroServico = document.getElementById("filtro-servico");
    const filtroPraca = document.getElementById("filtro-praca");

    function aplicarFiltros() {
        const termo = inputBusca.value.toLowerCase();
        const servicoSelecionado = filtroServico.value.toLowerCase();
        const pracaSelecionada = filtroPraca.value.toLowerCase();

        linhas.forEach(linha => {
            const servico = linha.querySelector(".col-servico").innerText.toLowerCase();
            const praca = linha.querySelector(".col-praca").innerText.toLowerCase();

            let mostrar = true;

            // Filtro por serviço
            if (servicoSelecionado && servico !== servicoSelecionado) {
                mostrar = false;
            }

            // Filtro por praça
            if (pracaSelecionada && praca !== pracaSelecionada) {
                mostrar = false;
            }

            // Busca geral
            if (termo && !servico.includes(termo) && !praca.includes(termo)) {
                mostrar = false;
            }

            linha.style.display = mostrar ? "" : "none";
        });
    }

    // Eventos dos filtros
    inputBusca.addEventListener("keyup", aplicarFiltros);
    filtroServico.addEventListener("change", aplicarFiltros);
    filtroPraca.addEventListener("change", aplicarFiltros);
});
