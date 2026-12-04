# Laudo Técnico de Máquina em PowerShell

Script para Windows que coleta os dados do computador e gera um **laudo técnico em PDF em cerca de 2 minutos**. Antes, montar o mesmo laudo à mão levava uns 40 minutos.

Criado por **Marcos Lopes** quando era Analista de Suporte N2 e adotado por toda a equipe de suporte. Esta é a versão genérica: os dados da empresa original foram retirados e viraram configuração.

## O que o laudo traz

- **Identificação:** máquina, colaborador logado, e-mail corporativo, patrimônio, número do chamado e quem executou como administrador.
- **Hardware:** processador (núcleos, threads e GHz), memória RAM (tipo, velocidade e módulos), uso de memória, disco (SSD/HDD, NVMe/SATA), sistema operacional e quantidade de monitores.
- **Classificação do equipamento:**
  - **Avançado:** 16 threads, 32 GB de RAM e 237 GB de SSD;
  - **Intermediário:** 12 threads, 16 GB e 237 GB;
  - **Básico:** 8 threads, 16 GB e 237 GB;
  - **Não Classificado:** abaixo do Básico.

  Cada nível vem com a lista do que a máquina consegue fazer.
- **Top 20 aplicações de terceiros mais pesadas:** busca no registro, nas pastas de programas, nos atalhos do Menu Iniciar e em caminhos conhecidos, e deixa de fora componentes do Windows, drivers e ferramentas de segurança.
- **Top 5 processos por consumo de CPU e RAM:** medidos em duas amostras com 2 segundos de intervalo.
- **Eventos críticos** do Visualizador de Eventos nas últimas 24 horas.
- **Análise de gargalos** de CPU, RAM e SSD, e o veredicto final.

## Detalhes técnicos que resolvem problemas reais

- **Elevação com conta de administrador (UAC), inclusive em máquinas Entra ID.** O script identifica o colaborador **antes** da elevação, pelo SID, e salva o PDF na pasta **Downloads do colaborador**, e não na do administrador.
- **E-mail corporativo detectado automaticamente** pelo cache de identidade do Windows, com OneDrive e Office como alternativa. Contas pessoais são descartadas.
- **Funciona quando o script está em unidade de rede ou no OneDrive:** ele copia a si mesmo para uma pasta local antes de elevar e apaga a cópia no final.
- **PDF gerado pelo Edge ou Chrome em modo headless.** Se não houver navegador, abre o HTML para salvar manualmente.
- **Permissão do PDF ajustada** para o colaborador ter acesso total ao arquivo.

## Como usar

1. Abra `Criar_Laudo_Tecnico.ps1` e ajuste o bloco **CONFIGURACAO DA EMPRESA** no início:

   ```powershell
   $EmpresaNome             = 'Sua Empresa'
   $DominioCorporativo      = 'suaempresa.com.br'
   $EmailResponsavelTecnico = 'suporte@suaempresa.com.br'
   $PastaTrabalho           = 'LaudoTI'
   ```

2. Deixe `EXECUTAR_LAUDO.bat` e `Criar_Laudo_Tecnico.ps1` na mesma pasta.
3. Dê dois cliques em `EXECUTAR_LAUDO.bat` e informe a credencial de administrador quando o Windows pedir.
4. Preencha o responsável, o número do chamado, o patrimônio e as observações.
5. O PDF fica na pasta **Downloads** do colaborador, com o nome `Laudo_<MAQUINA>_<USUARIO>_<data>.pdf`.

**Requisitos:** Windows 10/11, PowerShell 5.1 ou mais recente, Microsoft Edge ou Google Chrome, e uma conta de administrador local ou do Entra ID.

## Versões

- **Criação:** 27/07/2026.
- **1.3** (20/11/2026): execução elevada com conta admin do Entra ID, laudo salvo no Downloads do colaborador e e-mail detectado automaticamente. O diagnóstico rápido foi removido.

## Autor

Marcos Lopes · Analista de Suporte N2 · [marcoslopes.pages.dev/rh](https://marcoslopes.pages.dev/rh) · [LinkedIn](https://linkedin.com/in/marcos-lopes-6204003b5)
