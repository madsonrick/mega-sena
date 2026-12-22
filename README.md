# Mega-Sena

App de terminal em Python que gera jogos da Mega-Sena e confere os seus jogos com os resultados oficiais.

> As regras de geração definem só o formato dos jogos. Elas **não aumentam a chance de ganhar**: toda combinação de 6 números tem 1 chance em 50.063.860.

## Requisitos

- Python 3.8 ou mais novo
- Bibliotecas:

| Biblioteca | Para que serve |
|---|---|
| `pandas` | Ler e analisar o histórico de concursos |
| `openpyxl` | Abrir os arquivos `.xlsx` |
| `truststore` | Validar o certificado do site da Caixa pelo sistema (só no Python 3.10 ou mais novo) |

O app verifica as bibliotecas ao abrir e pergunta se pode instalar as que faltam. Para instalar na mão:

```
pip install -r requirements.txt
```

### Funciona offline?

Sim. Com as bibliotecas instaladas e a `Mega-Sena.xlsx` na pasta, o app roda sem internet. Ele avisa que não conseguiu atualizar e usa a planilha que já está lá.

A internet só é necessária para instalar as bibliotecas, baixar a planilha e buscar concursos novos. Para nem tentar atualizar, mude `ATUALIZAR_AO_ABRIR` para `False` no começo de `mega_historico.py`.

## Como usar

```
git clone https://github.com/madsonrick/mega-sena.git
cd mega-sena
python mega_historico.py
```

No Linux, use `python3`. Se a planilha de resultados não estiver na pasta, o app baixa a da Caixa.

```
--- MENU ---
1 - Gerar jogos
2 - Conferir meus jogos
3 - Ver estatísticas e regras
4 - Mudar opções de geração
0 - Sair
```

## O que ele faz

- **Gerar jogos**, no modo normal ou espalhando os números entre os jogos.
- **Conferir seus jogos** com qualquer concurso.
- **Mostrar estatísticas**: números mais sorteados e últimos concursos.
- **Manter a planilha em dia**: ao abrir, consulta a Caixa e só baixa se faltar concurso.

## Regras dos jogos

- Não repete combinação já sorteada
- No máximo 3 números consecutivos
- De 2 a 4 números pares
- No máximo 3 números na mesma dezena
- No máximo 2 números em comum com o último sorteio
- No máximo 2 números com o mesmo final
- No máximo 3 múltiplos de 3 e 2 múltiplos de 5
- Opcional: de 2 a 4 números quentes (os 30% mais sorteados)
- Opcional: evitar a dezena inicial, quando ela se repete nos últimos concursos

Os limites ficam no começo de `mega_historico.py`.

## Conferir seus jogos

Crie `Meus-Jogos.xlsx` na pasta do app, com estas colunas na primeira linha:

| JOGO | 1º | 2º | 3º | 4º | 5º | 6º |
|---|---|---|---|---|---|---|
| 1 | 2 | 7 | 10 | 17 | 19 | 22 |

Esse arquivo e as planilhas de resultados não vão para o repositório.

## Se algo der errado

| Mensagem | O que fazer |
|---|---|
| `CERTIFICATE_VERIFY_FAILED` | Abra loterias.caixa.gov.br no navegador uma vez e tente de novo. Se continuar, teste em outra rede. |
| `Sem acesso ao arquivo` | Feche a planilha no Excel e abra o app de novo. |
| `Não consegui atualizar` | O app usa a planilha que já está na pasta. Para atualizar na mão, baixe a do site da Caixa e salve como `Mega-Sena.xlsx`. |
| A instalação falha no Linux | Rode `sudo apt install python3-venv` e tente de novo. |

## Fonte dos dados

Planilha pública do portal [Loterias Caixa](https://loterias.caixa.gov.br/Paginas/Mega-Sena.aspx). Este projeto não tem vínculo com a Caixa.
