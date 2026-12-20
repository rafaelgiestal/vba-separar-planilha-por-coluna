# Separar Planilha por Coluna (VBA)

O contrário de consolidar: pega uma base grande e cria um arquivo para cada vendedor, filial, cliente ou qualquer outro valor de uma coluna. Ótimo para mandar para cada pessoa só a parte dela.

## O que faz

- Pergunta a coluna pela letra (`C`) ou pelo nome do cabeçalho (`Vendedor`).
- Pergunta a pasta onde salvar.
- Cria um `.xlsx` para cada valor diferente, com o cabeçalho e as linhas daquele valor.
- Mantém formatos de número e larguras de coluna.
- Limpa caracteres que o Windows não aceita no nome do arquivo.
- A planilha original não é alterada.

## Como instalar a macro

1. Baixe o arquivo `.bas` deste repositório.
2. No Excel, aperte **Alt + F11** para abrir o editor do VBA.
3. Menu **Arquivo > Importar arquivo** e escolha o `.bas`.
4. Feche o editor, aperte **Alt + F8**, escolha a macro e clique em **Executar**.

Para usar sempre, salve a planilha como **Pasta de Trabalho Habilitada para Macro (.xlsm)** ou importe o módulo na sua *Pasta de Macros Pessoal*.

## Testando

Abra o `Exemplo_Vendas.xlsx`, importe a macro e separe pela coluna **Vendedor**. Saem três arquivos.

## Licença

MIT. Pode usar, copiar e adaptar à vontade, inclusive em trabalho comercial.

---

Feito por **Rafael Maciel**, analista de dados. Se isso te ajudou, deixa uma ⭐ no repositório. Precisa de uma versão sob medida? Me chama no [LinkedIn](https://www.linkedin.com/in/rafaelmaciel-dados/).
