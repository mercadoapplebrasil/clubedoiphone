# clubedoiphone.com.br (beta)

Clube de clientes do Mercado Apple Brasil. Site estático no GitHub Pages (branch main, raiz). Fase 1 do briefing: início, cadastro por convite, regras e privacidade.

- `index.html`, `cadastro/`, `regras/`, `privacidade/`: as páginas (geradas na sessão do Claude; editar com cuidado).
- `tools/apps-script/Code.gs`: o serviço que recebe os cadastros. Roda no Apps Script da conta Google do Lucas e grava numa planilha PRIVADA. O id da planilha fica nas Propriedades do script (`PLANILHA_ID`), nunca neste repositório.
- O cadastro só abre quando o endereço do Apps Script publicado estiver na página de cadastro (variável `API`). Sem ele, a página avisa que o cadastro abre em janeiro de 2027.

Regras que não mudam: nenhum dado de cliente em arquivo deste repositório (ele é público); nunca pedir CPF, RG, cartão, banco ou senha da Conta Apple; o site não pode parecer oficial da Apple.

Enquanto for beta, fica fora do Google (robots.txt e meta noindex).
