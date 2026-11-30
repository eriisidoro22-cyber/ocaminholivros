# Site O Caminho

Site estático (`index.html` + `style.css`) da série de livros O Caminho, publicado
pelo GitHub Pages a partir da branch `main` (domínio em `CNAME`).

## Fluxo de trabalho

Depois de qualquer alteração pedida, sempre, sem perguntar:

1. Fazer commit na branch de trabalho e enviar (push).
2. Abrir o pull request para `main`.
3. Fazer o merge do pull request (é isso que publica no site).

## Padrões do site

- Textos em português do Brasil.
- Sinopses dos livros: painel `.sinopse` dentro da capa `.livro.com-sinopse`,
  com título "Sinopse", parágrafos do texto, frase final em `.sinopse-destaque`
  (quando houver) e assinatura `<p class="sinopse-autor">Eri Isidoro</p>`.
- Cada capa tem uma cor própria (`.cor-N` em `style.css`), forte e escura,
  com o título em branco.
