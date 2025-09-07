# 🚀 Como Iniciar o Sistema PerfilLine

## **Opções de Inicialização**

### **1. Script Batch Simples (Recomendado)**
```bash
iniciar_sistema_simples.bat
```
- ✅ Funciona mesmo com restrições de segurança
- ✅ Não depende do ambiente virtual
- ✅ Interface colorida e amigável
- ✅ Verifica e instala dependências automaticamente

### **2. Comando Direto**
```bash
py app.py
```
ou
```bash
python app.py
```

### **3. Script PowerShell (Se disponível)**
```powershell
.\iniciar_sistema.ps1
```

## **🔧 Solução para Restrições de Segurança**

Se você receber erro sobre políticas de restrição:

### **Problema:**
```
venv\scripts\activate : O arquivo não pode ser carregado porque sua operação foi bloqueada por políticas de restrição de software
```

### **Solução:**
Use o **`iniciar_sistema_simples.bat`** que:
- Não usa ambiente virtual
- Instala dependências globalmente
- Contorna as restrições de segurança

## **📋 Pré-requisitos**

1. **Python 3.8+** instalado
2. **Permissões** para instalar pacotes Python
3. **Acesso à internet** (para baixar dependências na primeira execução)

## **🌐 Acesso ao Sistema**

Após iniciar, o sistema estará disponível em:
- **Local:** http://127.0.0.1:5000
- **Rede:** http://192.168.100.9:5000

## **🛑 Como Parar**

- Pressione **Ctrl+C** no terminal
- Ou feche a janela do terminal

## **❓ Problemas Comuns**

### **Python não encontrado**
```bash
# Instale o Python de: https://python.org
# Ou use o comando py em vez de python
py app.py
```

### **Dependências não instaladas**
O script automaticamente instala as dependências na primeira execução.

### **Porta 5000 em uso**
O sistema tentará usar a porta 5000. Se estiver ocupada, mude a porta no arquivo `app.py`.

## **✅ Verificação de Funcionamento**

Após iniciar, você deve ver:
```
* Running on http://127.0.0.1:5000
* Running on http://192.168.100.9:5000
```

E o navegador deve abrir automaticamente com a interface do sistema. 