Attempting to perform the InitializeDefaultDrives operation on the 'FileSystem' provider failed.
# Ajustador Excel

Aplicativo Windows para transferir o valor de uma linha para outra da mesma opera��o relacionada e excluir a linha de origem da c�pia ajustada. O processamento acontece no computador do usu�rio. O acesso ao GitHub serve para buscar vers�es do aplicativo.

## Usar no Windows

1. Para testar o c�digo-fonte, execute `ABRIR_AJUSTADOR.bat`. O BAT reutiliza uma instala��o compat�vel do Python com Tkinter. Se nenhuma for encontrada, oferece instalar o Python 3.12 pelo gerenciador `py`. O instalador alternativo e os requisitos ficam indicados na tela quando a instala��o pelo gerenciador n�o estiver dispon�vel. O BAT prepara a depend�ncia do Excel em um ambiente separado na pasta do projeto.
2. Clique em **Abrir planilha** e selecione o arquivo .xlsx.
3. A pr�via � calculada ao abrir a planilha. Selecione uma regra � esquerda e uma opera��o na lista para conferir as linhas e os valores. O painel tamb�m mostra por que uma regra foi ignorada. A numera��o corresponde ao arquivo de entrada.
4. Clique em **Salvar c�pia ajustada** e escolha um nome novo. Apenas as ocorr�ncias marcadas como **Pronta** s�o aplicadas.

Para distribuir aos usu�rios, publique o instalador seguindo a se��o **Publicar no GitHub**. O instalador inclui o Python e as depend�ncias. No Windows 64 bits, execute o instalador e abra o **Ajustador Excel** pelo menu Iniciar. A instala��o fica no perfil do usu�rio e pode ser removida pela lista de aplicativos do Windows. O aplicativo instalado verifica novas vers�es ao abrir. Se houver uma vers�o mais recente, o bot�o **Atualizar para vX.Y.Z** baixa, confere o SHA-256 e abre o instalador.

## Cadastrar uma regra

Abra **Regras  Nova regra** e selecione o tipo da linha a excluir e o tipo da linha que recebe o valor. A opera��o relacionada � identificada automaticamente em cada linha de origem; somente uma linha de destino com a mesma refer�ncia pode receber o valor. Os tipos podem ser digitados ou escolhidos na lista de tipos da planilha aberta. O formul�rio mostra a quantidade de ajustes dispon�veis. Na pr�via, selecione a opera��o para conferir a soma individual.

| Linha a excluir | Linha que recebe o valor |
| --- | --- |
| Tarifa de financiamento | Tarifa por vender no Mercado Livre |
| Cancelamento de custo por absor��o da tarifa parcelamento | Devolu��o por Compra Garantida |

As regras antigas s�o convertidas na leitura para regras gen�ricas, sem os c�digos fixos; pares de tipos duplicados s�o unificados. Para cada refer�ncia, exige-se exatamente uma origem e um destino. Opera��es sem refer�ncia, sem destino, com duplicidades, conflito ou valores inv�lidos n�o s�o alteradas. A soma usa centavos e mant�m o sinal. O cadastro permanece em `%APPDATA%/AjustadorExcel/regras.json`.

O aplicativo aceita planilhas de dados com uma �nica aba contendo os cabe�alhos **Opera��o relacionada**, **Tipo de opera��o** e **Valor** na primeira linha. A exporta��o recusa recursos que podem depender das linhas exclu�das, como f�rmulas e tabelas estruturadas.

## Publicar no GitHub

1. Instale o **Git for Windows** e extraia o ZIP em uma pasta pr�pria. Se o reposit�rio remoto j� possui commits, use um clone atualizado da branch `main` e copie os arquivos do pacote para a raiz desse clone, mantendo a pasta `.git`.
2. Execute `ENVIAR_GITHUB.bat` e escolha **1** para enviar o c�digo e publicar o instalador ou **2** para enviar somente o c�digo.
3. Se o Git pedir autentica��o, entre na sua conta com permiss�o de escrita no reposit�rio. Caso seja seu primeiro commit nesse computador, configure o nome e o e-mail indicados na mensagem do Git e execute o BAT novamente.
4. Ao publicar, acompanhe **Publicar Ajustador Excel** na aba **Actions**. Ap�s a conclus�o, baixe `AjustadorExcel-Setup.exe` em **Releases**. O instalador � gerado para Windows x64.

O BAT usa `JoseLuiz095/Converso-de-conciliacao-do-mercado-pago`, branch `main` e uma tag baseada em `VERSION` em `version.py`. A vers�o deste pacote � `v1.2.0`. O workflow executa os testes, empacota o aplicativo e o runtime com o NSIS, verifica a instala��o no Windows e publica o instalador e o SHA-256. Nas pr�ximas vers�es, aumente `VERSION` antes de usar a op��o **1**. O usu�rio precisa ter uma vers�o anterior instalada para receber o aviso de atualiza��o. Use **Re-run jobs** em **Actions** se o workflow falhar depois de a tag ter sido enviada.

Se quiser gerar um instalador de teste sem publicar uma Release, use a op��o **2** e execute manualmente **Actions  Publicar Ajustador Excel  Run workflow**. Baixe o instalador no artefato **Instalador-AjustadorExcel**.

Para gerar o instalador localmente com Python 3.12 e NSIS 3 dispon�veis:

```powershell
.\build.ps1
```

Os arquivos gerados ficam em `installer\output`. O instalador gerado pelo projeto s� recebe assinatura de c�digo se houver um processo de assinatura configurado.

## Testes

```powershell
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

A planilha da opera��o real � usada somente para valida��o local. Use arquivos de exemplo sem informa��es financeiras reais no reposit�rio p�blico.

