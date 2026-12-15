# Consolidador Inteligente de Excel — 1.0 (pré-validação)

Aplicação desktop Python/PySide6 para transformar planilhas com estrutura dinâmica. Dados de testes são exclusivamente sintéticos. Não aprovada ainda para faturamento de produção.

## Windows
Instale Python 3.11 (64 bits). No PowerShell, dentro da pasta:

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pytest -q
.\.venv\Scripts\python.exe main.py
```

Para distribuir: execute `build_windows.bat`. A pasta `dist/ConsolidadorExcel/` inteira deve acompanhar o executável. O usuário final não necessita de Python. O build precisa ser feito no Windows; não foi executado neste ambiente.

## Fluxo
1. Importe o modelo e a entrada por arrastar/soltar ou clique.
2. Selecione a aba modelo, abas de entrada e linhas de cabeçalho.
3. Gere sugestões, revise cada associação e confirme. Nenhuma sugestão é automaticamente aprovada. A opção vazio não copia nada.
4. Configure regras na tela JSON; processe e revise a prévia, inclusive as validações.
5. Exporte para um caminho novo. Arquivos existentes nunca são sobrescritos. Salve perfis JSON na tela de regras. Para carregar um perfil, selecione as abas e gere sugestões primeiro; confirme novamente após carregar.

### Regras (JSON)
Empilhamento padrão: `{"steps": [], "extra": [], "required": [], "group": null}`.

Cruzamento (nomes de destino e abas devem corresponder aos reais):
```json
{"steps":[{"name":"resultado","mode":"join","sheets":["CADASTRO","FATURAMENTO"],"keys":["COD_CC","INSTALACAO","COMPETENCIA"]}],"extra":[],"required":["INSTALACAO","VALOR_FATURADO"],"group":null}
```
Etapas podem usar a saída nomeada de uma etapa anterior, com modo `stack` ou `join`. Cada aba/saída pode ser consumida uma vez. Cruzamento é esquerdo, estritamente 1:1; sobras são relatadas. Toda dimensão de identificação reconhecida e preenchida precisa estar nas chaves. Colunas conflitantes, chaves nulas ou repetidas bloqueiam a operação inteira. Não há autorização para multiplicação de linhas. Para estruturas desconhecidas, revise manualmente a semântica; não se pode provar a identidade de uma instalação por nomes de colunas apenas.

Colunas adicionais (posição com índice a partir de zero):
```json
{"steps":[],"extra":[{"name":"VALOR_EXTRA","mode":"copy","source":"VALOR_ORIGINAL","position":2},{"name":"STATUS","mode":"fixed","value":"REVISAR"},{"name":"OBS","mode":"empty"},{"name":"TOTAL","mode":"sum","sources":["VALOR_A","VALOR_B"]}],"required":[],"group":null}
```
As operações permitidas são `copy`, `fixed`, `empty`, `sum`, `subtract`, `multiply`. Colunas de origem devem existir em todas as abas selecionadas para regras adicionais. Não se executa código arbitrário.

Agrupamento explícito: `"group":{"keys":["INSTALACAO","COMPETENCIA"],"sums":["VALOR"],"allow_periods":false}`. Sem agrupamento, duplicatas são mantidas e sinalizadas. Colunas não somadas devem ter valores iguais dentro de cada grupo; não se escolhe arbitrariamente um valor. Revise a prévia antes de exportar.

## Segurança e limites atuais
- Leitura de valores em cache de fórmulas; macros não são executadas. Fórmulas sem cache podem produzir vazios. Texto exportado nunca é interpretado como fórmula.
- Identificadores textuais e máscaras numéricas simples são preservados; zeros já perdidos não são inferidos. Excel limita precisão numérica a 15 algarismos; decimais mais longos são exportados como texto.
- Rastreabilidade de todas as linhas contribuintes em coluna adicional JSON. Exportação inclui CONSOLIDADO, VALIDACOES, MAPEAMENTO, LOG_PROCESSAMENTO, REJEITADOS. Estilos básicos são copiados; não reproduz macros, gráficos ou mesclagens.
- Esta versão não implementa integralmente: classificação por tipos/contexto/amostras no algoritmo de sugestão (amostras são exibidas), catálogo editável de sinônimos na GUI, seleção guiada de regras/chaves, tipagem explícita de colunas extras, classificação completa de cardinalidades, tratamento parcial de cruzamentos bloqueados, validação semântica completa de competências, identificação de fórmulas sem cache, detecção de alterações externas no arquivo após a prévia. Cruzamentos conservadores podem rejeitar operações legítimas. Não use para produção antes de testar com bases homologadas e validar chaves e resultados. Não há garantia absoluta de correção sem confirmação da qualidade e semântica dos dados.
- Testes de núcleo: `python -m pytest -q`. A interface e o executável Windows ainda precisam de testes de integração. Logs locais podem conter identificadores; proteja-os. Não inclua bases reais no GitHub.

## GitHub
O nome de URL do repositório será `Consolidador-Excels` (GitHub não aceita espaços). Por padrão, publicação privada. Instale Git e GitHub CLI, execute `publish_github.bat` na pasta do projeto, ou:
```sh
gh auth login
git init -b main
git add .
git commit -m "Versão inicial do Consolidador Excel"
gh repo create Consolidador-Excels --private --source=. --remote=origin --push
```
Não foi publicado automaticamente: requer autenticação na sua conta.
