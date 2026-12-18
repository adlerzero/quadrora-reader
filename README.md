# Quadrora · Leitor web

Lê as HQs da pasta **Quadrora** do OneDrive direto no navegador, sem o PC ligado. Também abre arquivos do computador.

Endereço: https://adlerzero.github.io/quadrora-reader/

- Formatos: CBZ, CBR (RAR4 e RAR5), CB7, CBT e PDF. PDFs de scan (uma imagem JPEG por página) abrem na hora: o leitor baixa só o índice do arquivo e o JPEG de cada página lida (`pdfscan.js`). Outros PDFs usam o pdf.js com o arquivo inteiro.
- Modos: Painel (quadro a quadro, P), Página (I) e Largura (L). A detecção de quadros (`panels.js`) é a mesma do app de Windows, com o fundo medido na borda da página, o que também funciona em sarjetas pretas.
- Login com a conta da Microsoft (MSAL.js). Permissão delegada Files.ReadWrite. O Microsoft Graph concede acesso de leitura e escrita aos arquivos do usuário. O leitor limita as operações à pasta Quadrora e às subpastas escolhidas.
- Os arquivos para leitura offline ficam no IndexedDB do navegador. O progresso por página e quadro usa arquivos QuadroraSync-*.json dentro da pasta Quadrora. O leitor sincroniza em primeiro plano. Na edição simultânea, prevalece o horário mais recente do aparelho.
- Não há segredos neste repositório. O ID do aplicativo é público por natureza.

Bibliotecas incluídas em `vendor/`, com as licenças: MSAL.js 4.30.0 (MIT), libarchive.js 2.0.2 (MIT), pdf.js 4.10.38 (Apache-2.0).

## Usar no iPhone

Abra a página pelo Safari, adicione à Tela de Início e entre com a conta Microsoft pelo ícone instalado. Autorize o acesso para sincronizar. Escolha Enviar HQ para enviar arquivos CBR, CBZ, CB7 e PDF. Arquivos com nome repetido recebem outro nome do OneDrive. A opção Baixar para ler offline salva as edições da pasta aberta. Mantenha o leitor visível durante transferências. Downloads podem ser removidos do aparelho sem apagar o original da nuvem.

O leitor não exige o servidor do computador. Para sincronizar com o Windows, use o mesmo OneDrive e o componente de progresso do Quadrora atualizado. Renomear ou mover edições altera a identificação do progresso. Use Wi-Fi para a carga inicial e mantenha os relógios dos aparelhos sincronizados. Limpar os dados do site exclui downloads e progresso ainda não enviado. Sair da conta não remove as cópias locais do navegador. Arquivos grandes podem exceder a memória ou a cota do dispositivo.
