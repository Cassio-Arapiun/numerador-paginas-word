<p align="center">
  <img src="assets/app_icon.png" alt="Numerador de Páginas Word" width="96" />
</p>

<h1 align="center">Numerador de Páginas Word</h1>

<p align="center">
  Software desktop minimalista para Windows que lê páginas de documentos do Microsoft Word, contabiliza palavras e caracteres por página e aplica numeração seletiva exatamente nas páginas escolhidas pelo usuário.
</p>

---

## Funcionalidades

- **Leitura exata de páginas do Word** (`.docx`, `.doc`, `.rtf`) com contagem nativa do Microsoft Word para:
  - Total de páginas;
  - **Palavras** por página (idêntica à barra de status do Word);
  - **Caracteres com espaço** e **sem espaço** em colunas dedicadas lado a lado;
  - Prévia do conteúdo de cada página (sem cortar títulos);
  - Visualização opcional de **Títulos/Capítulos** por página (estrutura do Word ou sugestões por texto e formatação), com revisão manual.
- **Numeração seletiva página por página**:
  - Caixas de seleção individuais e atalhos rápidos (**Todas**, **Nenhuma**, **Inverter**, **A partir da página X** (todas, pares ou ímpares), **Intervalo personalizado** como `3-8, 10, 12-15`, **Ímpares**, **Pares** e o **Preset TCC/ABNT**);
  - Preferências de numeração lembradas entre execuções e atalhos **Ctrl+O** (abrir) e **Ctrl+S** (salvar);
  - **Modos de contagem**: *Nº Real* (ex.: página 4 exibe `4`) ou *Sequencial* nas páginas marcadas (`1, 2, 3...`) com número inicial personalizável;
  - **Formatos**: `1, 2, 3...`, `Página 1`, `1 / Total`, `Página 1 de Total`, `Página 1 de Marcadas`, Romano (`I, II, III` / `i, ii, iii`), personalizado (prefixo + sufixo) e texto manual opcional por página;
  - **Posição e estilo**: Cabeçalho ou Rodapé, alinhamento (Esquerda, Centro, Direita), fonte, tamanho, negrito, itálico e **prévia visual A4 em tempo real**.
- **Exportação e praticidade**:
  - Usa campos condicionais nativos do Word (`{ IF { PAGE } ... }`) sem alterar a diagramação do texto;
  - Pergunta sempre onde salvar o arquivo Word ou **Exportar PDF** em 1 clique;
  - Interface responsiva com suporte a DPI (100%, 125%, 150%+), tela de carregamento inicial e confirmação moderna.

## Instalação

### Instalador Windows (.msi) — Recomendado
1. Acesse a aba [**Releases**](https://github.com/Cassio-Arapiun/numerador-paginas-word/releases/latest) e baixe **`NumeradorWord-v1.0.0.msi`**.
2. Dê duplo clique no instalador `.msi` para instalar com atalhos no **Menu Iniciar** e na **Área de Trabalho** (com desinstalação limpa pelo Windows).

### Execução portátil
- Ou compile/execute diretamente **`NumeradorWord.exe`** (arraste um `.docx`, `.doc` ou `.rtf` para dentro da janela).
- Requisito: Windows com **Microsoft Word** instalado para leitura exata e gravação de numeração/PDF (há modo alternativo OpenXML para leitura de `.docx` sem Word).

## Compilação, Testes e Gerador de MSI

O projeto usa o compilador C# e o Windows Installer nativos do Windows (`.NET Framework 4.x`, sem precisar instalar SDKs externos):

```powershell
# Compilar o executável (com ícone embutido)
powershell -ExecutionPolicy Bypass -File .\build.ps1

# Executar a suíte de testes unitários (23 testes)
powershell -ExecutionPolicy Bypass -File .\run_tests.ps1

# Gerar o instalador Windows (.msi) em dist\NumeradorWord-v1.0.0.msi
powershell -ExecutionPolicy Bypass -File .\scripts\build_msi.ps1

# Regerar o ícone multi-resolução (assets/app.ico)
powershell -ExecutionPolicy Bypass -File .\scripts\generate_icon.ps1
```

## Estrutura do repositório

```text
├── assets/
│   ├── app.ico                    # Ícone multi-resolução (16..256px) embutido no .exe
│   └── app_icon.png               # Prévia do ícone em alta resolução
├── scripts/
│   └── generate_icon.ps1          # Gerador do ícone em PNG/ICO
├── src/
│   ├── Program.cs                 # Ponto de entrada, DPI e tela de abertura (Splash)
│   ├── MainForm.cs                # Interface principal responsiva
│   ├── ModernControls.cs          # Botões, segmentados, splash, loading, modais Sobre/Sucesso
│   ├── PagePreviewControl.cs      # Prévia visual A4 em tempo real
│   ├── Models.cs                  # Modelos de páginas e configurações
│   ├── AppSettings.cs             # Preferências salvas em %APPDATA%\NumeradorWord
│   ├── NumberingCalculator.cs     # Motor de numeração, romanos e parser de intervalos
│   ├── TitleDetector.cs           # Detecção de títulos e capítulos por página
│   ├── WordComService.cs          # Integração COM com Microsoft Word
│   └── OpenXmlFallbackService.cs  # Leitor alternativo em OpenXML puro
├── tests/
│   └── UnitTests.cs               # Suíte de testes unitários
├── build.ps1                      # Script de compilação
├── run_tests.ps1                  # Script de execução dos testes unitários
├── LICENSE                        # Licença MIT
└── README.md
```

## Créditos

Desenvolvido por [**Cássio Arapiun**](https://github.com/Cassio-Arapiun).  
Distribuído sob a licença [MIT](LICENSE).
