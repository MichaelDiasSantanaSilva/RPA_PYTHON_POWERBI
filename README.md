# Automação de relatórios no Power BI

Protótipo em Python para percorrer uma lista de arquivos PBIX no Windows e automatizar, pela interface do Power BI Desktop, etapas de abertura, atualização, salvamento e publicação.

## Como funciona

O script [atualizar_relatorios.py](atualizar_relatorios.py) abre cada PBIX e usa o PyAutoGUI para reconhecer botões e janelas por capturas de referência. Algumas falhas de atualização têm tratamento e tentativas adicionais. O script registra em `log.txt` os arquivos que chegaram ao fim do fluxo.

## Preparação

1. Instale o Python e o Power BI Desktop no Windows. Para publicar, use uma conta autorizada no workspace de destino.
2. Em um ambiente virtual, instale as dependências com `python -m pip install -r requirements.txt`.
3. Ajuste no script o caminho do Power BI Desktop e a lista de PBIX. Prepare as imagens PNG referenciadas no código com capturas da sua própria interface e coloque-as no diretório de execução. As imagens de referência e os relatórios PBIX não fazem parte deste repositório.
4. Revise o workspace, os controles de publicação e a confirmação de substituição antes de executar `python atualizar_relatorios.py`. Na primeira execução, use um relatório de teste e um workspace de homologação.

## Limitações

- O reconhecimento é sensível ao idioma da interface, à escala da tela e a mudanças no layout. A sessão do Windows deve permanecer visível e disponível durante a execução.
- Algumas esperas por elementos não têm tempo limite. Uma janela que permanece na tela pode interromper o avanço do lote.
- A publicação ocorre pela interface do Desktop. O log indica que o fluxo chegou ao fim localmente e não confirma o resultado no serviço Power BI.
