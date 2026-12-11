# Ajustador Excel

Aplicativo Windows para transferir o valor de uma linha para outra da mesma operação relacionada e excluir a linha de origem da cópia ajustada. O processamento acontece no computador do usuário. O acesso ao GitHub serve para buscar versões do aplicativo.

## Usar no Windows

1. Para testar o código-fonte, execute `ABRIR_AJUSTADOR.bat`. O BAT reutiliza uma instalação compatível do Python com Tkinter. Se nenhuma for encontrada, oferece instalar o Python 3.12 pelo gerenciador `py`. O instalador alternativo e os requisitos ficam indicados na tela quando a instalação pelo gerenciador não estiver disponível. O BAT prepara a dependência do Excel em um ambiente separado na pasta do projeto.
2. Clique em **Abrir planilha** e selecione o arquivo .xlsx.
3. A prévia é calculada ao abrir a planilha. Selecione uma regra à esquerda e uma operação na lista para conferir as linhas e os valores. O painel também mostra por que uma regra foi ignorada. A numeração corresponde ao arquivo de entrada.
4. Clique em **Salvar cópia ajustada** e escolha um nome novo. Apenas as ocorrências marcadas como **Pronta** são aplicadas.

Para distribuir aos usuários, publique o instalador seguindo a seção **Publicar no GitHub**. O instalador inclui o Python e as dependências. No Windows 64 bits, execute o instalador e abra o **Ajustador Excel** pelo menu Iniciar. A instalação fica no perfil do usuário e pode ser removida pela lista de aplicativos do Windows. O aplicativo instalado verifica novas versões ao abrir. Se houver uma versão mais recente, o botão **Atualizar para vX.Y.Z** baixa, confere o SHA-256 e abre o instalador.

## Cadastrar uma regra

Abra **Regras → Nova regra** e selecione o tipo da linha a excluir e o tipo da linha que recebe o valor. A operação relacionada é identificada automaticamente em cada linha de origem; somente uma linha de destino com a mesma referência pode receber o valor. Os tipos podem ser digitados ou escolhidos na lista de tipos da planilha aberta. O formulário mostra a quantidade de ajustes disponíveis. Na prévia, selecione a operação para conferir a soma individual.

| Linha a excluir | Linha que recebe o valor |
| --- | --- |
| Tarifa de financiamento | Tarifa por vender no Mercado Livre |
| Cancelamento de custo por absorção da tarifa parcelamento | Devolução por Compra Garantida |

As regras antigas são convertidas na leitura para regras genéricas, sem os códigos fixos; pares de tipos duplicados são unificados. Para cada referência, exige-se exatamente uma origem e um destino. Operações sem referência, sem destino, com duplicidades, conflito ou valores inválidos não são alteradas. A soma usa centavos e mantém o sinal. O cadastro permanece em `%APPDATA%/AjustadorExcel/regras.json`.

O aplicativo aceita planilhas de dados com uma única aba contendo os cabeçalhos **Operação relacionada**, **Tipo de operação** e **Valor** na primeira linha. A exportação recusa recursos que podem depender das linhas excluídas, como fórmulas e tabelas estruturadas.

## Publicar no GitHub

1. Instale o **Git for Windows** e extraia o ZIP em uma pasta própria. Se o repositório remoto já possui commits, use um clone atualizado da branch `main` e copie os arquivos do pacote para a raiz desse clone, mantendo a pasta `.git`.
2. Execute `ENVIAR_GITHUB.bat` e escolha **1** para enviar o código e publicar o instalador ou **2** para enviar somente o código.
3. Se o Git pedir autenticação, entre na sua conta com permissão de escrita no repositório. Caso seja seu primeiro commit nesse computador, configure o nome e o e-mail indicados na mensagem do Git e execute o BAT novamente.
4. Ao publicar, acompanhe **Publicar Ajustador Excel** na aba **Actions**. Após a conclusão, baixe `AjustadorExcel-Setup.exe` em **Releases**. O instalador é gerado para Windows x64.

O BAT usa `JoseLuiz095/Converso-de-conciliacao-do-mercado-pago`, branch `main` e uma tag baseada em `VERSION` em `version.py`. A versão deste pacote é `v1.2.1`. O workflow executa os testes, empacota o aplicativo e o runtime com o NSIS, verifica a instalação no Windows e publica o instalador e o SHA-256. Nas próximas versões, aumente `VERSION` antes de usar a opção **1**. O usuário precisa ter uma versão anterior instalada para receber o aviso de atualização. Use **Re-run jobs** em **Actions** se o workflow falhar depois de a tag ter sido enviada.

Se quiser gerar um instalador de teste sem publicar uma Release, use a opção **2** e execute manualmente **Actions → Publicar Ajustador Excel → Run workflow**. Baixe o instalador no artefato **Instalador-AjustadorExcel**.

Para gerar o instalador localmente com Python 3.12 e NSIS 3 disponíveis:

```powershell
.\build.ps1
```

Os arquivos gerados ficam em `installer\output`. O instalador gerado pelo projeto só recebe assinatura de código se houver um processo de assinatura configurado.

## Testes

```powershell
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

A planilha da operação real é usada somente para validação local. Use arquivos de exemplo sem informações financeiras reais no repositório público.
