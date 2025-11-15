# 🤖 Robô de Cadastro de Itens - SYSTEAM Distri

## 📋 Objetivo Final

Este robô automatiza completamente o processo de cadastro de itens no sistema Distri, processando planilhas Excel com dados de pedidos e realizando o cadastro automático no sistema, eliminando a necessidade de intervenção manual e reduzindo drasticamente o tempo de processamento.

## 🚀 Funcionalidades

- ✅ Processamento automatizado de múltiplos pedidos
- ✅ Otimização inteligente para pedidos da mesma empresa
- ✅ Organização automática de arquivos processados por data
- ✅ Sistema de logs detalhado para monitoramento
- ✅ Configuração segura com variáveis de ambiente

## 📦 Requisitos

- Python 3.6+
- Acesso à rede interna e ao sistema Distri
- Dependências listadas em `requirements.txt`

## ⚙️ Configuração

### 1. Instalar Dependências
```bash
pip install -r requirements.txt
```

### 2. Configurar Variáveis de Ambiente
Copie o arquivo `.env.example` para `.env` e configure com seus dados:

```env
# Configurações do Robô de Cadastro de Itens
# Copie este arquivo para .env e preencha com os valores corretos

# Credenciais de acesso
ROBO_USERNAME=SEU_USUARIO
ROBO_PASSWORD=SUA_SENHA

# Caminhos de rede
DISTRI_EXE_PATH=\\caminho\para\Distri.exe
PLANILHAS_FOLDER=\\caminho\para\planilhas
PROCESSADOS_FOLDER=\\caminho\para\processados
```

### 3. Executar o Robô
```bash
python main.py
```

## 📁 Estrutura de Arquivos

```
├── main.py              # Controle principal do robô
├── tarefa0.py           # Identificação de pedidos pendentes
├── tarefa1.py           # Abertura do sistema e login
├── tarefa2.py           # Acesso ao módulo de itens
├── tarefa3.py           # Cópia de dados e atualização da planilha
├── tarefa4.py           # Processamento de colunas 6 e 7
├── tarefa5.py           # Cadastro de medidas e unidades
├── logger_setup.py      # Configuração do sistema de logs
├── .env                 # Configurações sensíveis (não versionado)
├── .env.example         # Template de configuração
├── requirements.txt     # Dependências do projeto
└── img/                 # Imagens para reconhecimento de tela
```

## 🔄 Fluxo de Trabalho

1. **Localização**: Encontra planilhas pendentes na pasta configurada
2. **Identificação**: Identifica pedidos não processados (sem "ok" na coluna Q)
3. **Login**: Abre o sistema Distri e realiza login com a empresa correta
4. **Processamento**: Processa dados do pedido (descrição, NCM, unidades, etc.)
5. **Atualização**: Atualiza a planilha com os dados coletados
6. **Marcação**: Marca o pedido como processado ("ok")
7. **Otimização**: Verifica se o próximo pedido é da mesma empresa:
   - ✅ **Mesma empresa**: Continua sem fechar o programa
   - 🔄 **Empresa diferente**: Fecha e reinicia para a nova empresa
8. **Finalização**: Move a planilha processada para pasta organizada por data

## 📊 Logs e Monitoramento

O sistema gera logs detalhados em `logs/` para:
- Acompanhamento do progresso
- Identificação de erros
- Auditoria de processamentos
- Depuração de problemas

## 🔒 Segurança

- Dados sensíveis protegidos em arquivo `.env`
- Arquivo `.env` incluído no `.gitignore`
- Template `.env.example` para configuração segura

## 👨‍💻 Créditos

**Desenvolvido por:** Rudieri

