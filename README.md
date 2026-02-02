# 🏭 Extrator de Leads - Industrial & Agronegócio

Aplicação Streamlit para extração automatizada de leads de empresas dos setores **Industrial** e **Agronegócio** nas regiões de **SP, MG e PR**.

![Python](https://img.shields.io/badge/Python-3.8+-blue.svg)
![Streamlit](https://img.shields.io/badge/Streamlit-1.28+-red.svg)
![License](https://img.shields.io/badge/License-MIT-green.svg)

---

## 🚀 Como Executar

### Opção 1: Localmente (Anaconda/Python)

```bash
# 1. Clone ou baixe os arquivos para uma pasta
# 2. Abra o terminal/Anaconda Prompt nessa pasta

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Execute o Streamlit
streamlit run app_leads.py
```

O navegador abrirá automaticamente em `http://localhost:8501`

### Opção 2: Streamlit Cloud (Gratuito)

1. Crie uma conta em [streamlit.io](https://streamlit.io)
2. Conecte seu GitHub
3. Faça upload dos arquivos (`app_leads.py` e `requirements.txt`) para um repositório
4. No Streamlit Cloud, clique em "New app" e selecione o repositório
5. Pronto! Acesse de qualquer lugar pelo link gerado

---

## 📋 Funcionalidades

| Recurso | Descrição |
|---------|-----------|
| 🔍 **Busca inteligente** | Pesquisa por CNAE e estado usando múltiplas APIs |
| 🔄 **Fallback automático** | Se uma API falhar, tenta as outras automaticamente |
| 📊 **Dashboard visual** | Veja estatísticas em tempo real durante a extração |
| 📥 **Export Excel** | Planilha profissional com formatação e cores por setor |
| 🚫 **Anti-duplicatas** | Não repete leads já extraídos na mesma sessão |
| ⚙️ **Configurável** | Escolha estados, setores, quantidade e velocidade |

---

## 🔌 APIs Utilizadas (Todas Gratuitas)

| API | Uso | Limite |
|-----|-----|--------|
| [CNPJ.ws](https://www.cnpj.ws/) | Pesquisa por CNAE/UF | ~3 req/min |
| [BrasilAPI](https://brasilapi.com.br/) | Detalhes do CNPJ | Sem limite declarado |
| [OpenCNPJ](https://opencnpj.org/) | Detalhes do CNPJ | 100 req/min |
| [CNPJá Open](https://open.cnpja.com/) | Detalhes do CNPJ | ~30 req/min |

---

## 📁 Estrutura de Arquivos

```
📂 extrator-leads/
├── 📄 app_leads.py          # Aplicação Streamlit principal
├── 📄 requirements.txt      # Dependências Python
├── 📄 README.md            # Este arquivo
└── 📄 extrator_leads.ipynb # (Opcional) Versão Jupyter Notebook
```

---

## ⚙️ Configurações

Na barra lateral do app você pode configurar:

- **Quantidade de leads**: 10 a 500
- **Estados**: SP, MG, PR (selecione um ou mais)
- **Setores**: 
  - Agronegócio (CNAE 01-03)
  - Industrial (CNAE 10-33)
- **Delay**: Tempo entre requisições (0.5s a 3s)

---

## 📊 Setores e CNAEs

### Agronegócio (Divisões 01-03)
- Cultivo de cereais, soja, cana-de-açúcar
- Criação de bovinos, aves, suínos
- Apoio à agricultura e pecuária
- Frigoríficos e processamento de carnes
- Fabricação de fertilizantes e máquinas agrícolas

### Industrial (Divisões 10-33)
- Fabricação de automóveis e caminhões
- Siderurgia e metalurgia
- Equipamentos elétricos e eletrônicos
- Química e petroquímica
- Alimentos e bebidas industrializados
- Celulose, papel e embalagens

---

## 🔄 Automatização Semanal

Para rodar automaticamente toda terça-feira:

### Windows (Agendador de Tarefas)

1. Crie um arquivo `executar.bat`:
```batch
@echo off
cd /d "C:\caminho\para\pasta"
streamlit run app_leads.py
```

2. Abra o **Agendador de Tarefas** (`taskschd.msc`)
3. Criar Tarefa Básica → Nome: "Extrator Leads"
4. Gatilho: Semanalmente → Terça-feira → 08:00
5. Ação: Iniciar programa → Selecione o `.bat`

### Linux/Mac (Cron)

```bash
# Edite o crontab
crontab -e

# Adicione (toda terça às 08:00):
0 8 * * 2 cd /caminho/para/pasta && streamlit run app_leads.py
```

---

## 🛠️ Solução de Problemas

| Problema | Solução |
|----------|---------|
| "Nenhum lead encontrado" | Aumente o delay para 2-3 segundos |
| Erro de conexão | Verifique sua internet e tente novamente |
| Rate limit (429) | Aguarde alguns minutos e tente novamente |
| Módulo não encontrado | Execute `pip install -r requirements.txt` |

---

## 📝 Licença

Este projeto usa dados **públicos** da Receita Federal do Brasil, disponibilizados através de APIs gratuitas. Os dados podem ser usados para fins comerciais conforme a Lei de Acesso à Informação.

---

## 🤝 Contribuições

Sugestões e melhorias são bem-vindas! Abra uma issue ou pull request.

---

**Desenvolvido para automatizar a prospecção B2B nos setores industrial e agronegócio.**
