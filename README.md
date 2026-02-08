# 📊 Processador de Notas Fiscais - Google Drive

Script Python que acessa o Google Drive, lê PDFs de notas fiscais em subpastas organizadas por fornecedor, extrai dados usando Claude AI e gera planilha Excel consolidada.

## 🎯 O que o script faz

1. **Conecta ao Google Drive** - Acessa a pasta especificada
2. **Lista subpastas** - Cada subpasta representa um fornecedor
3. **Processa PDFs** - Para cada PDF encontrado:
   - Baixa o arquivo
   - Usa Claude AI para extrair: fornecedor, CNPJ, valor, data e produtos
4. **Gera Excel** - Cria planilha formatada com todos os dados

## 📋 Pré-requisitos

### 1. Python 3.8 ou superior

Verifique se você tem Python instalado:
```bash
python3 --version
```

### 2. Instalar dependências

```bash
pip3 install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client anthropic openpyxl
```

### 3. Configurar Google Drive API

#### Passo 1: Criar projeto no Google Cloud Console

1. Acesse: https://console.cloud.google.com/
2. Crie um novo projeto (ex: "Processador Notas Fiscais")
3. Aguarde a criação do projeto

#### Passo 2: Ativar Google Drive API

1. No menu lateral, vá em: **APIs & Services** > **Library**
2. Procure por "Google Drive API"
3. Clique em **Enable**

#### Passo 3: Criar credenciais OAuth

1. Vá em: **APIs & Services** > **Credentials**
2. Clique em **+ CREATE CREDENTIALS** > **OAuth client ID**
3. Se pedir, configure a tela de consentimento OAuth:
   - User Type: **External**
   - App name: "Processador Notas Fiscais"
   - User support email: seu email
   - Developer contact: seu email
   - Clique em **Save and Continue** (próximo, próximo...)
   
4. Volte para criar OAuth client ID:
   - Application type: **Desktop app**
   - Name: "Processador Notas Fiscais Desktop"
   - Clique em **CREATE**

5. **Baixe o arquivo JSON** (botão de download)
6. Renomeie para: `credentials.json`
7. Coloque na mesma pasta do script

### 4. Configurar Anthropic API Key

1. Obtenha sua chave em: https://console.anthropic.com/
2. Configure no terminal:

**macOS/Linux:**
```bash
export ANTHROPIC_API_KEY='sk-ant-sua-chave-aqui'
```

Ou adicione permanentemente no `~/.zshrc` ou `~/.bash_profile`:
```bash
echo 'export ANTHROPIC_API_KEY="SUA_CHAVE_AQUI"' >> ~/.zshrc
source ~/.zshrc
```
App-Key Claude
SUA_CHAVE_AQUI

curl https://api.anthropic.com/v1/messages \
        --header "x-api-key: SUA_CHAVE_AQUI" \
        --header "anthropic-version: 2023-06-01" \
        --header "content-type: application/json" \
        --data \
    '{
        "model": "claude-sonnet-4-20250514",
        "max_tokens": 1024,
        "messages": [
            {"role": "user", "content": "Hello, world"}
        ]
    }'


**Windows:**
```cmd
set ANTHROPIC_API_KEY=sk-ant-sua-chave-aqui
```

## 🚀 Como usar

### 1. Preparar arquivos

Organize seus arquivos no seguinte formato no Google Drive:

```
📁 Pasta Principal (ex: "Notas Fiscais 2025")
  📁 GRANDEX MATERIAIS LTDA
    📄 NF_001.pdf
    📄 NF_002.pdf
  📁 COBREFLEX IND
    📄 nota_001.pdf
    📄 nota_002.pdf
  📁 Fornecedor C
    📄 ...
```

### 2. Obter ID da pasta

Na URL da pasta do Google Drive:
```
https://drive.google.com/drive/folders/1QzmuJGhwqG-0_FOIR6-ODkaCe1SRVGGe
                                          ↑ Este é o FOLDER_ID ↑
```

### 3. Editar o script

Abra `processar_notas_gdrive.py` e edite a linha:
```python
FOLDER_ID = '1QzmuJGhwqG-0_FOIR6-ODkaCe1SRVGGe'  # Coloque seu ID aqui
```

### 4. Executar

```bash
python3 processar_notas_gdrive.py
```

**Na primeira execução:**
- Uma janela do navegador abrirá
- Faça login com sua conta Google
- Autorize o acesso ao Google Drive
- As credenciais serão salvas em `token.pickle` para próximas execuções

### 5. Resultado

O script gerará um arquivo Excel:
```
notas_fiscais_20250128_143022.xlsx
```

## 📊 Formato da Planilha

| Nome do Fornecedor | CNPJ | Valor (R$) | Data | Produtos | Arquivo |
|--------------------|------|------------|------|----------|---------|
| GRANDEX MATERIAIS... | 50.479.455/0001-00 | R$ 2.435,62 | 25/05/2023 | CONDUITE KANAFLEX... | NF_08.pdf |

## 🔧 Solução de Problemas

### Erro: "credentials.json não encontrado"
- Certifique-se de baixar o arquivo OAuth do Google Cloud Console
- Renomeie para exatamente `credentials.json`
- Coloque na mesma pasta do script

### Erro: "ANTHROPIC_API_KEY não encontrada"
- Verifique se configurou a variável de ambiente
- Teste: `echo $ANTHROPIC_API_KEY`

### Erro: "Access denied"
- Certifique-se que a conta Google tem acesso à pasta
- Verifique se o FOLDER_ID está correto

### PDFs não sendo processados
- Verifique se os arquivos são realmente PDFs (não imagens)
- Tamanho máximo do PDF: 32 MB
- Claude pode ter dificuldade com PDFs muito complexos ou escaneados de baixa qualidade

## 💡 Dicas

1. **Teste primeiro com poucos PDFs** - Comece com 2-3 arquivos para verificar se está funcionando
2. **Organize por fornecedor** - O script agrupa automaticamente por subpasta
3. **Nomes descritivos** - Use nomes de pasta que identifiquem o fornecedor
4. **Backup** - Sempre mantenha backup dos PDFs originais

## 📝 Customização

### Alterar campos extraídos

Edite o prompt na função `extrair_dados_nota_fiscal()`:

```python
prompt = """Analise esta nota fiscal e extraia:
{
    "fornecedor": "...",
    "cnpj": "...",
    "valor": ...,
    "data": "...",
    "produtos": "...",
    "novo_campo": "..."  # Adicione aqui
}
"""
```

### Alterar formatação do Excel

Edite a função `gerar_excel()` para customizar:
- Cores
- Fontes
- Largura das colunas
- Fórmulas adicionais

## 📞 Suporte

Em caso de dúvidas, me avise e eu te ajudo!

---

**Autor:** Claude (Anthropic)
**Versão:** 1.0
**Data:** Janeiro 2025
