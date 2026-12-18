# Quadrora · Leitor web

Lê as HQs da pasta **Quadrora** do OneDrive direto no navegador, sem o PC ligado. Também abre arquivos do computador.

Endereço: https://adlerzero.github.io/quadrora-reader/

- Formatos: CBZ, CBR (RAR4 e RAR5), CB7, CBT e PDF. PDFs de scan (uma imagem JPEG por página) abrem na hora: o leitor baixa só o índice do arquivo e o JPEG de cada página lida (`pdfscan.js`). Outros PDFs usam o pdf.js com o arquivo inteiro.
- Modos: Painel (quadro a quadro, P), Página (I) e Largura (L). A detecção de quadros (`panels.js`) é a mesma do app de Windows, com o fundo medido na borda da página, o que também funciona em sarjetas pretas.
- Login com a conta da Microsoft (MSAL.js). Permissão pedida: `Files.Read`, só leitura.
- Tudo roda no navegador. O progresso e as capas ficam guardados só no navegador de quem lê.
- Não há segredos neste repositório. O ID do aplicativo é público por natureza.

Bibliotecas incluídas em `vendor/`, com as licenças: MSAL.js 4.30.0 (MIT), libarchive.js 2.0.2 (MIT), pdf.js 4.10.38 (Apache-2.0).
