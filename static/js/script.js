
document.addEventListener('DOMContentLoaded', function() {
    // Atualiza a data atual no campo de data de envio
    const dataEnvioField = document.getElementById('data_envio');
    if (dataEnvioField) {
        const today = new Date().toISOString().split('T')[0];
        dataEnvioField.value = today;
    }
    
    // Atualiza a data atual no campo de data de retorno
    const dataRetornoField = document.getElementById('data_retorno');
    if (dataRetornoField) {
        const today = new Date().toISOString().split('T')[0];
        dataRetornoField.value = today;
    }
    
    // Filtra empresas com base no tipo de serviço selecionado
    const tipoServicoField = document.getElementById('tipo_servico_id');
    const empresaField = document.getElementById('empresa_id');
    
    if (tipoServicoField && empresaField) {
        tipoServicoField.addEventListener('change', function() {
            const tipoServicoId = this.value;
            const empresas = Array.from(empresaField.options);
            
            empresas.forEach(option => {
                if (option.value === "" || option.getAttribute('data-tipo-servico') === tipoServicoId) {
                    option.style.display = 'block';
                } else {
                    option.style.display = 'none';
                }
            });
            
            empresaField.value = "";
        });
    }
});