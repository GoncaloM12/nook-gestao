# Nook Gestão

App de computador da The Nook Lab para gerir a produção 3D a partir do Excel de controlo: encomendas, stock de filamento, compras, dinheiro, acerto entre sócios e custo das peças.

Os dados ficam sempre no Excel. A app lê o ficheiro, deixa fazer alterações (que ficam a amarelo) e só escreve no Excel quando se carrega em **Guardar no Excel** (ou Ctrl+S). Antes de cada gravação guarda uma cópia de segurança do ficheiro.

## Estrutura

| Ficheiro | O que tem |
|---|---|
| `main.js` | Janela, leitura e escrita do Excel no disco, cópias de segurança, atualizações |
| `preload.js` | Ponte segura entre a janela e o `main.js` |
| `src/index.html` | Ecrãs da app |
| `src/styles.css` | Aspeto (cores, tema claro/escuro, tamanho da letra) |
| `src/xlsx.js` | Leitura e escrita de .xlsx sem bibliotecas externas |
| `src/core.js` | Leitura das abas, alterações por guardar e cálculos |
| `src/app.js` | Interface: Início, Encomendas, Stock, Dinheiro, Calculadora, Dados, Definições |
| `.github/workflows/release.yml` | Cria o instalador e publica o release no GitHub |

## Primeira vez: pôr no GitHub

1. Em github.com, na conta **GoncaloM12**, criar um repositório chamado **`nook-gestao`**.
   - Tem de ser **público**: a app instalada vai buscar as atualizações aos releases sem palavra-passe. O código fica visível, mas os dados não, porque o Excel nunca vai para o GitHub.
   - Se usarem outro nome ou outra conta, alterem `owner` e `repo` em `package.json` (secção `build.publish`).
2. No computador, dentro desta pasta:
   ```
   git init
   git add .
   git commit -m "Primeira versão"
   git branch -M main
   git remote add origin https://github.com/GoncaloM12/nook-gestao.git
   git push -u origin main
   ```
3. Publicar a primeira versão:
   ```
   git tag v0.1.0
   git push origin v0.1.0
   ```
4. No separador **Actions** do repositório aparece o processo "Release". Demora cerca de 5 minutos. Quando acabar, em **Releases** fica o instalador `Nook-Gestao-0.1.0-win-x64.exe`.
5. Descarregar e instalar. O Windows pode mostrar "O Windows protegeu o computador" porque a app não tem assinatura digital: carregar em **Mais informações → Executar mesmo assim**.

## Publicar uma versão nova

1. Fazer as alterações ao código.
2. Subir o número da versão em `package.json` (ex.: `0.1.0` → `0.2.0`).
3. ```
   git commit -am "O que mudou"
   git tag v0.2.0
   git push && git push origin v0.2.0
   ```
4. Quando o processo no GitHub acabar, a app instalada compara a sua versão com o último release, descarrega a nova sozinha e instala-a quando se fechar a app (ou logo, em **Definições → Atualizações**).

A tag (`v0.2.0`) tem de ser igual à versão do `package.json`.

## Testar no computador sem instalar

Precisa do [Node.js](https://nodejs.org) (versão 20 ou mais recente).

```
npm install
npm start
```

## Mac

Quando quiserem a versão para Mac, em `.github/workflows/release.yml` mudar `os: [windows-latest]` para `os: [windows-latest, macos-latest]`. Cada release passa a ter também um `.dmg`.

Sem assinatura da Apple (conta Apple Developer, 99 €/ano):
- na primeira vez, o macOS só abre a app com clique direito → **Abrir**;
- as atualizações automáticas no Mac não funcionam; é preciso descarregar o `.dmg` novo à mão.

## Limites conhecidos (vêm do Excel)

- A aba Encomendas tem fórmulas até à linha 501 e a aba Clientes até à 302.
- A fórmula do nome na aba Compras só procura materiais até à linha 98 da aba Materiais.
- Feche o ficheiro no Excel antes de guardar na app. Se estiver aberto, o Windows não deixa escrever e a app avisa.
