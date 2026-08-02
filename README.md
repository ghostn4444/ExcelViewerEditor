# Excel Viewer & Editor for Linux

Um visualizador e editor de arquivos Excel (.xlsx) desenvolvido em Python com PyQt5, especialmente para Linux.

![Python Version](https://img.shields.io/badge/python-3.6+-blue.svg)
![PyQt5 Version](https://img.shields.io/badge/PyQt5-5.15+-green.svg)
![Openpyxl Version](https://img.shields.io/badge/openpyxl-3.0+-orange.svg)
![License](https://img.shields.io/badge/license-MIT-blue.svg)
![Platform](https://img.shields.io/badge/platform-Linux-lightgrey.svg)

## Capturas de Tela

### Interface Principal
![Interface Principal](screenshots/main_window.png)

### Diálogo de Localizar e Substituir
![Diálogo Localizar](screenshots/find_dialog.png)

## Funcionalidades

### Operações com Arquivos
- ✅ Abrir arquivos `.xlsx` e `.xlsm`
- ✅ Salvar arquivos
- ✅ Salvar como (com escolha de local)
- ✅ Fechar arquivo
- ✅ Indicador de alterações não salvas

### Operações com Planilhas
- ✅ Navegação entre planilhas
- ✅ Criar nova planilha
- ✅ Renomear planilha
- ✅ Excluir planilha

### Edição de Dados
- ✅ Edição direta de células
- ✅ Localizar e substituir texto
- ✅ Suporte a números e texto
- ✅ Formatação automática

### Interface
- ✅ Interface moderna com tema escuro (opcional)
- ✅ Barra de ferramentas com ícones
- ✅ Menu completo com atalhos de teclado
- ✅ Barra de status com informações
- ✅ Informações da célula selecionada
- ✅ Cabeçalhos com letras de colunas

### Atalhos de Teclado
| Atalho | Ação |
|--------|------|
| `Ctrl+O` | Abrir arquivo |
| `Ctrl+S` | Salvar arquivo |
| `Ctrl+Shift+S` | Salvar como |
| `Ctrl+F` | Localizar e substituir |
| `Ctrl+W` | Fechar arquivo |
| `Ctrl+Q` | Sair |

## Instalação

### Requisitos
- Python 3.6 ou superior
- Pip (gerenciador de pacotes Python)

### Instalação das Dependências

```bash
pip install PyQt5 openpyxl
```

### Uso

```bash
python editor.py

ou

python3 editor.py
```
