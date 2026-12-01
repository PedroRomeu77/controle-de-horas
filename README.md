# ⏱️ Controle de Horas

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![SQLite](https://img.shields.io/badge/SQLite-banco%20local-003B57?logo=sqlite&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![Plataforma](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D6?logo=windows&logoColor=white)

Cronômetro de expediente para Windows que roda discretamente no canto da tela e é controlado
por **atalhos globais de teclado**. Registra cada sessão em um banco SQLite local e, se houver
uma planilha de ponto vinculada, preenche entrada, saída e intervalos automaticamente no Excel.

Criado para um profissional que preenchia a planilha de horas à mão todos os dias.

## ✨ Funcionalidades

- **Atalhos globais** (funcionam com a janela escondida, de qualquer programa):

  | Atalho | Ação |
  |---|---|
  | `Win + F9` | Inicia / para o expediente |
  | `Win + F10` | Pausa / retoma (almoço, café) |
  | `Win + F11` | Mostra / esconde a janela |

- **Detecção de inatividade**: sem mexer no mouse/teclado por 10 min → pausa sozinho (retroativo ao momento em que você parou) e retoma ao voltar; parado por 2 h → encerra a sessão.
- **Recuperação após queda**: se o PC desligar no meio, a sessão é recuperada ao abrir de novo.
- **Integração com Excel**: cada sessão vai para a aba do mês, na linha do dia (entrada = 1ª sessão, saída = última, intervalo = pausas + tempo entre sessões). Se o Excel estiver aberto, a sessão fica na fila e é enviada depois.
- **Relatório**: horas por dia de cada mês, total mensal e exportação para Excel.
- **Distribuição sem Python**: `gerar_exe.bat` gera um único `ControleHoras.exe`.

## 🧱 Estrutura

```
controle_horas.py → interface Tkinter, atalhos globais (pynput), detecção de inatividade e fila de envio
banco.py          → camada SQLite (sessões, pendências de envio para a planilha)
planilha.py       → leitura/escrita na planilha de ponto com openpyxl (com backup antes de corrigir)
```

Tempos de inatividade e atalhos podem ser alterados no topo de `controle_horas.py`.

## 🚀 Como executar

```bash
pip install -r requirements.txt
python controle_horas.py
```

Ou, no Windows: `instalar.bat` (uma vez) e depois `iniciar.bat`.

Para iniciar junto com o Windows: `Win + R` → `shell:startup` → crie um atalho para o `iniciar.bat`.

### Gerar o executável

Dê dois cliques em `gerar_exe.bat` → cria `ControleHoras.exe` (PyInstaller, sem console).

## 📁 Arquivos criados em uso (não versionados)

| Arquivo | Conteúdo |
|---|---|
| `horas.db` | Banco com todas as sessões |
| `estado.json` | Sessão em andamento |
| `config.json` | Planilha vinculada |
| `controle_horas.log` | Registro de erros |

---

Desenvolvido por **Pedro Henrique Romeu** · [GitHub](https://github.com/PedroRomeu77)
