---
name: sankhya-escopo-customizacao
description: >-
  Conduz uma entrevista guiada e gera o documento Word "Definição de Escopo de Customização"
  no modelo DSTECH v.4 (Delivery Service Tech / Sankhya), idêntico ao modelo oficial: capa,
  controle do documento, histórico de versões, sumário, as 13 seções e página de encerramento.
  Use quando o usuário pedir "escopo de customização", "escopo de personalização", "definição
  de escopo DSTECH", "modelo v4 de escopo", "gerar escopo guiado", "/sankhya-escopo-customizacao"
  ou quiser levantar uma demanda de personalização Sankhya e sair com o .docx pronto.
  O documento é só de requisitos funcionais: a solução técnica é definida pelos desenvolvedores.
  Não usar para o modelo v2 de proposta técnica (ver sankhya-gera-escopo).
---

# Escopo de Customização guiado (modelo DSTECH v.4)

O layout vem do próprio modelo (`assets/modelo-escopo-v4.docx`): fontes embutidas, estilos
`Sankhya *`, cabeçalho/rodapé e imagens não são recriados. O script `scripts/preencher_escopo.py`
só troca textos, clona parágrafos/linhas e remove as caixas de orientação. Nunca gerar o
documento do zero nem com outra biblioteca.

## Escopo funcional, não técnico

O documento registra requisitos funcionais: o que o cliente precisa e como o processo deve
funcionar. A solução técnica é definida pelos desenvolvedores, não por esta skill.

- **Pode constar (funcional):** telas e rotinas que o usuário usa (Central de Notas, Portal de
  Importação), TOPs, parâmetros e cadastros testados no nativo, comportamento esperado
  ("bloquear a confirmação se…"), sistemas de origem/destino de integração, links de
  documentação externa (inclusive API do fornecedor).
- **Não consta (técnico):** Addon ou Módulo Java, classes, eventos, triggers, procedures,
  tabelas e campos (TGF*, AD_*), endpoints, arquitetura, estimativa de horas.
- **Conteúdo técnico trazido pelo usuário:** reescrever como necessidade ("o sistema deve…")
  e mostrar para confirmação.
- **Restrição técnica imposta pelo cliente** (ex.: "exige Addon", "API do fornecedor só aceita
  SOAP"): registrar em "Observações Técnicas" como restrição/premissa do cliente, nunca como
  solução.

## Fluxo

1. **Insumos.** Se o usuário já enviou material (ata, e-mail, transcrição, chamado, texto livre),
   ler tudo e pré-preencher o máximo possível antes de perguntar.
2. **Entrevista.** Percorrer os 8 blocos da tabela abaixo (coluna "Bloco"), na ordem, um por
   vez, perguntando só o que faltar. Agrupar perguntas curtas (até 4 por vez, com
   `AskUserQuestion` quando houver opções fechadas). Mostrar o que já foi entendido do bloco e
   pedir confirmação/ajuste.
3. **Qualidade.** Antes de fechar cada bloco, criticar: texto vago ("melhorar o processo"),
   falta de evidência de teste do nativo, regra sem resultado esperado, integração sem origem/
   destino e direção do fluxo, limite de faixa ambíguo (R$ 10.000,00 exatos entra em "acima de"
   ou em "a partir de"?). Apontar o gap e perguntar; não inventar. Conteúdo técnico segue a
   seção "Escopo funcional, não técnico".
   Evidência de teste do nativo sem resposta: gerar com "A definir" e, na mensagem final,
   destacar como **pendência crítica** (sem ela o escopo não comprova que a customização é
   necessária).
4. **JSON.** Montar `respostas.json` no formato de `references/exemplo-respostas.json`
   (salvar no scratchpad, não na pasta do usuário).
5. **Gerar.** Usar caminhos absolutos. No nome do arquivo, substituir em `<Projeto>` cada
   caractere `\ / : * ? " < > |` por hífen. Se a pasta atual for a pasta da skill, não salvar
   nela: perguntar ao usuário onde salvar.
   ```bash
   python "<skill>/scripts/preencher_escopo.py" "<scratchpad>/respostas.json" "<pasta atual>/Escopo de Customização - <Projeto> - v<versão>.docx"
   ```
   Saída `OK` = sucesso. Código 2 = sobrou placeholder `< ... >`: completar o JSON e gerar de novo.
6. **Sumário.** O documento sai com `updateFields` (o Word pergunta se atualiza campos ao abrir).
   No Windows com Word instalado, atualizar já e evitar o aviso:
   ```powershell
   $w=New-Object -ComObject Word.Application; $d=$w.Documents.Open("<docx>")
   $d.TablesOfContents | % { $_.Update() }; $d.Save(); $d.Close(); $w.Quit()
   ```
7. Informar o caminho do arquivo e listar campos preenchidos com "A definir", se houver,
   com as pendências críticas primeiro.

## Blocos da entrevista → chaves do JSON

| Bloco | Item | Chave | Observação |
|---|---|---|---|
| 1. Dados do documento | Projeto, cliente, versão, data, responsável (nome, e-mail, telefone) | `projeto`, `cliente`, `versao`, `data`, `responsavel` | Data `DD/MM/AAAA` = data de geração do documento (hoje), não a da reunião. Versão padrão `1.0` |
| 1. Dados do documento | Histórico de versões | `historico[]` | Autor = responsável; descrição da 1ª versão: "Criação do documento."; data = data do documento. Nova versão: manter as anteriores e acrescentar a linha |
| 1. Dados do documento | Identificação | `parceiro.codigo`, `parceiro.nome` | Prospect sem código: "Prospect" |
| 2. Negócio e demanda | Qual é o negócio da empresa? | `negocio[]` | Ramo, o que vende/produz; porte se informado |
| 2. Negócio e demanda | Qual a demanda solicitada? | `demanda[]` | Objetivo, importância e a dor resolvida |
| 2. Negócio e demanda | Personalização existente | `personalizacao_existente.possui/qual/id_solicitacao` | "Não se aplica" quando não houver |
| 3. Processo atual | Como é realizado esse processo atualmente? | `processo_atual[]` | Passo a passo com telas do sistema. Em implantação: "como faria manualmente?" |
| 4. Nativo | Por que o nativo não atende? | `nativo_nao_atende[]` | Módulos testados, parâmetros, cadastros, resultado obtido × esperado. Obrigatório ter evidência (sem resposta: pendência crítica, ver Fluxo, passo 3) |
| 5. Solução | Como gostaria que fosse? | `solucao.descricao[]` | Processo desejado |
| 5. Solução | ↳ Integração | `solucao.integracao[]` ou `null` | Só se a demanda for integração: origem/destino, direção, movimentações, regras de TOP |
| 5. Solução | ↳ Regra de negócio | `solucao.regra_negocio[]` ou `null` | Só se houver regra: condição e resultado (bloquear, liberar, automatizar) |
| 6. Benefícios e referências | Benefícios esperados | `beneficios[]` | Operacional, gerencial ou ambos |
| 6. Benefícios e referências | Observações e links | `observacoes[]` | Documentos, APIs, vídeos, restrições do cliente. "Não há." se vazio |
| 7. Plataforma e acesso | Plataforma / BI | `plataforma.plataforma_personalizacao/editor_dashboard/dashviewer/formviewer` | "Não" ou "Sim — N usuários" |
| 7. Plataforma e acesso | Acesso à base | `acesso.forma/producao/teste/banco` | Ver regra de segurança |
| 8. Pessoas e premissas | Contatos | `contatos[]` (`papel`, `nome`, `email`) | Papéis padrão: Usuário chave do processo, Consultor Funcional, Consultor Técnico, Gerente de Projetos. Pode acrescentar |
| 8. Pessoas e premissas | Premissas | `premissas[]` ou `null` | `null` mantém as 3 premissas padrão do modelo. Para acrescentar, repetir as 3 e incluir as novas |
| 8. Pessoas e premissas | Testes e Homologação | `testes[]` ou `null` | `null` mantém o texto padrão |

## Regras do conteúdo

- Campos de texto são listas de linhas: cada linha vira um parágrafo; linha iniciada por `- `
  vira item de lista (marcador do modelo).
- Escrever em PT-BR formal, terceira pessoa ("O cliente deseja…"), frases objetivas. Usar o
  vocabulário Sankhya (TOP, Central de Notas, Portal de Importação, parceiro) quando o usuário
  citar. Dashboard, Tela Adicional e Addon só aparecem para descrever personalização que o
  cliente já possui (bloco "Personalização existente") ou para registrar restrição imposta
  pelo cliente em "Observações Técnicas"; nunca como proposta de solução.
- Nada de texto-guia do modelo no documento final: os exemplos e instruções em itálico cinza
  e as caixas DICA/ATENÇÃO/NOTA/SEGURANÇA são sempre removidos pelo script.
- Subseção Integração/Regra de negócio não aplicável: `null` (o script remove o título).
- Informação desconhecida após perguntar: "A definir" em campos de tabela, em itens
  obrigatórios (ex.: evidência do nativo) e em qualquer ponto que a skill perguntou e ficou
  sem resposta (ex.: limite de faixa), listando no fim para o usuário. Em texto livre,
  detalhe opcional não informado (porte, histórico da empresa etc.) é omitido, não vira
  "X: A definir".
- **Segurança:** nunca gravar senha no documento, venha de onde vier (conversa, ata, e-mail,
  chamado ou qualquer outro insumo). Em `acesso` registrar forma de acesso, URL e usuário de
  login no mesmo campo (ex.: "https://… — usuário MARIA; senha enviada por canal seguro").
  Usuário não informado: "usuário A definir".
  Ao encontrar senha em qualquer insumo, não usar e avisar o usuário.

## O que não fazer

- Não gerar o documento do zero nem com outra biblioteca: sempre o script sobre o modelo.
- Não alterar cabeçalho, rodapé, capa, estilos, fontes nem a ordem das seções do modelo.
- Não editar `assets/modelo-escopo-v4.docx` nem o modelo original da pasta; a saída é sempre
  um arquivo novo.
- Não inventar conteúdo: o que faltar é perguntado; sem resposta, seguir a regra de
  "A definir" em "Regras do conteúdo".
- Não incluir solução técnica, mesmo que o usuário informe: ela é definida pelos
  desenvolvedores (ver "Escopo funcional, não técnico").
- Não gerar o `.docx` antes de o usuário confirmar o resumo de cada bloco.
- Não deixar seção vazia: usar "Não se aplica" ou "A definir".
- Não fazer todas as perguntas de uma vez: um bloco por vez, no máximo 4 perguntas por rodada.
- Não deixar texto-guia, exemplos do modelo nem caixas DICA/ATENÇÃO/NOTA/SEGURANÇA no documento.
- Não gravar senha no documento, nem se o usuário fornecer.
- Não salvar o `respostas.json` na pasta do usuário: usar o scratchpad.
- Não salvar o `.docx` gerado na pasta da skill.
- Não sobrescrever um escopo existente com o mesmo nome sem perguntar.
- Não declarar o documento pronto se o script terminar com código 2 (placeholder restante).
- Não usar esta skill para o modelo v2 de proposta técnica (ver `sankhya-gera-escopo`).

## Manutenção

Novo modelo (v.5 etc.): trocar `assets/modelo-escopo-v4.docx`. O script localiza seções pelo
texto dos títulos (Heading 1/2, `Sankhya Rótulo`) e tabelas pela posição após o título; se um
título mudar no modelo, ajustar o texto correspondente em `preencher_escopo.py`.
