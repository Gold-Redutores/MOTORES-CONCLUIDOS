
# Data Book Digital - Excel + GitHub Pages

Este pacote gera páginas HTML individuais para equipamentos a partir de uma planilha Excel.

## Como usar

1. Preencha `dados_equipamentos.xlsx`.
2. Coloque fotos em `assets/img/` ou `Ativos/img/`.
3. Coloque PDFs em `assets/pdf/` ou `Ativos/pdf/`.
4. Abra `gerar_site.py`.
5. Confira se `BASE_URL` corresponde ao endereço publicado no GitHub Pages.
6. Rode:

```bash
pip install pandas openpyxl qrcode pillow
python gerar_site.py
```

Para atualizar somente a página inicial de clientes e suas páginas, sem regenerar todos os equipamentos:

```bash
python gerar_site.py --clientes-only
```

Esse modo atualiza `index.html`, uma página em `clientes/` para cada valor preenchido na coluna `Cliente` e as páginas individuais dos equipamentos. Cada página de cliente lista os equipamentos vinculados a ele; os cartões exibem também a potência e permitem localizar equipamentos por esse dado.

Na página de clientes, linhas sem valor em `Cliente` são ignoradas. Os logos são armazenados em `Ativos/img/clientes/`; para clientes sem logo cadastrado no gerador, é usado `Ativos/img/logo_gold.png`. Os logos ADM, Bunge, Oleoplan e Rumo vieram dos respectivos sites oficiais; os logos Cargill e COFCO vieram do Wikimedia Commons.

Por padrão, a geração não depende de serviços externos: usa logos locais e, quando não houver um logo disponível, o logo Gold. Para pesquisar logos de clientes novos no Wikimedia Commons, salvar os arquivos encontrados em `Ativos/img/clientes/` e atualizar as páginas, execute com `--buscar-logos`:

```bash
python gerar_site.py --buscar-logos
```

Linhas com `Cliente` vazio continuam ignoradas; logotipos já cadastrados são preservados. A opção de busca é separada da geração para que uma indisponibilidade da internet não impeça a criação ou publicação do índice e das páginas dos clientes.

O gerador usa `Ativos/` quando essa pasta existe; caso contrário, usa `assets/`. O `index.html` na raiz é a página inicial de clientes para uso no GitHub Pages. O `gerar_site.py` padrão regenera as páginas individuais dos equipamentos e QR Codes; use `--clientes-only` para atualizar as páginas de clientes e equipamentos sem regenerar QR Codes. Referências a PDFs na planilha podem ser informadas sem extensão; quando o arquivo correspondente existe, o gerador preserva o nome e a capitalização reais da extensão. Arquivos locais inexistentes aparecem como indisponíveis, em vez de gerar links quebrados.

As páginas individuais exibem os dados técnicos preenchidos na planilha e omitem campos vazios. A coluna `Relacao` é apresentada como tensão; os valores em `Lubrificante` que estão em `KG` são apresentados como peso. Logos cadastrados devem estar em `Ativos/img/clientes/` ou `assets/img/clientes/`, conforme a pasta usada na publicação.

## Publicação automática no GitHub Pages

O workflow `.github/workflows/pages.yml` gera as páginas e publica o site quando há um push para `main`, ou quando o workflow é iniciado manualmente na aba **Actions**. Ele publica `index.html` e as pastas `Ativos/`, `clientes/` e `equipamentos/`, sem incluir a planilha Excel ou o código-fonte no artefato do site.

Na primeira configuração, abra **Settings > Pages** no repositório e selecione **GitHub Actions** como origem de publicação. Depois, envie este projeto e a planilha `dados_equipamentos.xlsx` para a branch `main`; a execução do workflow pode ser acompanhada na aba **Actions**. Alterações feitas apenas no computador não mudam o site publicado até que sejam enviadas ao repositório.

O workflow precisa da planilha no repositório para gerar o site. Embora ela não seja copiada para o artefato publicado no Pages, em um repositório público o próprio arquivo da planilha também fica acessível publicamente. Não envie dados confidenciais a um repositório público.

Se preferir publicar manualmente, envie `index.html` e as pastas `clientes/`, `equipamentos/` e `Ativos/` (ou `assets/`, quando essa for a pasta usada pelo gerador) para a branch e pasta configuradas no GitHub Pages. Confirme também que a origem do Pages está configurada para a branch `main` e a pasta raiz (`/`).

## Estrutura esperada

```text
MOTORES-CONCLUIDOS/
├── dados_equipamentos.xlsx
├── gerar_site.py
├── index.html
├── assets/ (ou Ativos/)
│   ├── css/style.css
│   ├── img/
│   ├── pdf/
│   └── qrcodes/
└── equipamentos/
    └── ME-631011/
        └── index.html
```

## QR Code

Cada QR Code aponta para:

```text
https://SEU_USUARIO.github.io/NOME_REPOSITORIO/equipamentos/TAG/
```

Exemplo:

```text
https://gold-redutores.github.io/MOTORES-CONCLUIDOS/equipamentos/OS-4938-910384/
```
