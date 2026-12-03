# Conversor Markdown → DOCX (Padrão D&D / Homebrewery PHB 5e)

Aplicação web estática (HTML, CSS e JavaScript puro) pronta para **GitHub Pages**, que converte arquivos Markdown (`.md` / `.markdown`) em documentos Microsoft Word (`.docx`) formatados no padrão dos livros de D&D (*Player's Handbook* 5e / Homebrewery) — **100% no navegador**, sem servidor e sem instalação.

## Recursos

- **Modo Livro de RPG — Homebrewery (PHB 5e):**
  - Geometria oficial do `style.less` (Carta/Letter, 2 colunas, margens `1,0 / 1,5 / 1,7 cm`, vão de `1,0 cm`)
  - Hierarquia de títulos PHB (`H1` em largura total, linha dourada `#C9AD6A` apenas no `H3`, `H5` em *Small Caps*)
  - Suporte completo a blocos **V3** (`{{note}}`, `{{descriptive}}`, `{{monster}}`, `{{monster,wide}}`, `{{classTable}}`, `{{spellList}}` em 4 colunas, `{{wide}}`) e **Legacy** (`___ + >`, `___ + ___ + >`, `___ + lista`, `___ + tabela`)
  - Tabelas internas de atributos de monstro (`FOR | DES | CON | INT | SAB | CAR`) sem bordas nem fundo zebrado
  - Recuo de livro na 1ª linha em parágrafos consecutivos e controle de quebra (`keepNext`, `cantSplit`, `tblHeader`)
- **Padrões de documento:**
  - Idioma do Word configurado para **Português Brasileiro (`pt-BR`)** por padrão
  - Texto **justificado** por padrão (com `doNotExpandShiftReturn`), mantendo **tabelas, títulos e código alinhados à esquerda**
  - Tabelas e quadros alinhados exatamente às guias da coluna (sem recuo negativo para a esquerda)
- **Múltiplos arquivos e unificação:**
  - Arraste arquivos `.md` ou uma pasta inteira (com imagens locais, incluindo `.webp`, convertidas automaticamente no navegador)
  - Reordene a fila arrastando os itens ou use a ordenação natural (`Parte 1`, `Parte 2`, `Parte 10…`)
  - Escolha entre **unir tudo em um único `.docx`** (com quebra de página entre arquivos e **Sumário automático opcional**) ou baixar **arquivos separados em `.zip`**

## Como publicar no GitHub Pages (passo a passo)

1. Crie um repositório no GitHub (ex.: `conversor-md-docx`).
2. Extraia o `.zip` e faça upload de todos os arquivos e pastas na raiz do repositório:
   ```text
   .nojekyll
   index.html
   README.md
   css/
     styles.css
   js/
     ooxml-docx.js
     md-parser.js
     app.js
   ```
3. No repositório do GitHub, vá em **Settings → Pages**.
4. Em **Build and deployment → Source**, selecione **Deploy from a branch**.
5. Escolha a branch **`main`** e a pasta **`/ (root)`**, depois clique em **Save**.
6. Aguarde ~1 minuto e acesse o link gerado (`https://seu-usuario.github.io/conversor-md-docx/`).
