# 🤖 Dell Warranty Bot (BotCity + Python)

Automação em Python com BotCity para consultar **Service Tags Dell** no site oficial de suporte, extrair:

- Modelo do equipamento
- Data de término da garantia

e gerar automaticamente um arquivo **Excel** com o resultado.

---

## 🚀 Funcionalidades

- Lê um arquivo `tags.json` com uma lista de Service Tags.
- Acessa automaticamente o site de suporte da Dell.
- Localiza o campo de Service Tag e digita cada tag.
- Clica no botão de pesquisa, tanto em:
  - **Português**: `Pesquisar`
  - **Inglês**: `Search`
- Copia o conteúdo da página (Ctrl+A / Ctrl+C).
- Extrai:
  - **Modelo** (linha acima de "Service Tag" / "Etiqueta de serviço").
  - **Garantia** em:
    - PT-BR: `Termina em 28 de dezembro de 2025`
    - EN-US: `Ending on December 28, 2025`
- Salva tudo em um arquivo **Relatorio_Dell.xlsx**.

---

## 📁 Estrutura básica do projeto

```text
.
├─ dell_warranty_bot.py      # Script principal
├─ tags.json                 # Lista de Service Tags
├─ README.md                 # Este arquivo
└─ resources/                # Imagens usadas pelo BotCity
