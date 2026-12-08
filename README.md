# sankhya-escopo-customizacao

Skill do Claude Code que conduz uma entrevista guiada e gera o documento Word
**"Definição de Escopo de Customização"** no modelo DSTECH v.4 (Delivery Service Tech / Sankhya).

O documento sai idêntico ao modelo oficial: capa, controle do documento, histórico de versões,
sumário, as 13 seções e a página de encerramento. O conteúdo é só de **requisitos funcionais**;
a solução técnica fica com os desenvolvedores.

## O que a skill faz

1. Lê o material que você já tiver (ata, e-mail, transcrição, chamado) e pré-preenche o escopo.
2. Pergunta o que faltar, em 8 blocos, um de cada vez:
   1. Dados do documento
   2. Negócio e demanda
   3. Processo atual
   4. Por que o nativo não atende
   5. Solução desejada (com integração e regra de negócio, quando houver)
   6. Benefícios e referências
   7. Plataforma e acesso
   8. Pessoas e premissas
3. Aponta gaps de qualidade: texto vago, falta de evidência de teste do nativo, regra sem
   resultado esperado, integração sem origem/destino.
4. Gera o `.docx` sobre o modelo oficial e lista os campos que ficaram como "A definir".

## Instalação

Copie a pasta da skill para o diretório de skills do Claude Code:

```bash
git clone https://github.com/frshaka/sankhya-escopo-customizacao.git ~/.claude/skills/sankhya-escopo-customizacao
```

Requisitos:

- Python 3.8+
- [`python-docx`](https://pypi.org/project/python-docx/): `pip install python-docx`
- Opcional (Windows): Microsoft Word, para atualizar o sumário automaticamente

## Uso

No Claude Code, peça algo como:

- "Quero gerar um escopo de customização"
- "Monta o escopo de personalização dessa ata" (anexando o material)
- `/sankhya-escopo-customizacao`

O arquivo é salvo como `Escopo de Customização - <Projeto> - v<versão>.docx` na pasta atual.

### Uso direto do script

O gerador também roda sem o Claude, a partir de um JSON de respostas:

```bash
python scripts/preencher_escopo.py respostas.json "Escopo de Customização - Projeto X - v1.0.docx"
```

- Formato do JSON: ver [`references/exemplo-respostas.json`](references/exemplo-respostas.json).
- `--modelo caminho.docx` usa outro modelo no lugar de `assets/modelo-escopo-v4.docx`.
- Código de saída `2`: sobrou placeholder `< ... >` no documento; complete o JSON e gere de novo.

Ao abrir o arquivo, o Word pergunta se deve atualizar os campos: confirme para montar o sumário.

## Estrutura

```
SKILL.md                         instruções da skill (fluxo, regras, mapeamento bloco → JSON)
assets/modelo-escopo-v4.docx     modelo oficial DSTECH v.4 (não editar)
scripts/preencher_escopo.py      preenche o modelo a partir do JSON
references/exemplo-respostas.json exemplo completo de respostas
```

## Regras importantes

- **Sem solução técnica no documento:** nada de Addon, Módulo Java, classes, tabelas, triggers,
  endpoints ou estimativa de horas. Restrição técnica imposta pelo cliente vai em
  "Observações Técnicas" como premissa.
- **Sem senhas:** a skill nunca grava senha no documento, mesmo que venha no material de entrada.
- **Layout intocado:** o script só troca textos e remove as caixas de orientação do modelo;
  cabeçalho, rodapé, capa, estilos e fontes vêm do modelo.

## Manutenção

Para um novo modelo (v.5 etc.), substitua `assets/modelo-escopo-v4.docx`. O script localiza as
seções pelo texto dos títulos; se algum título mudar, ajuste o texto correspondente em
`scripts/preencher_escopo.py`.

## Skills relacionadas

- `sankhya-gera-escopo`: modelo v2 de proposta técnica de escopo (não coberto por esta skill).
