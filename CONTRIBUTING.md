
# Guia de Contribuição

Obrigado pelo interesse em contribuir com este projeto!

Este documento estabelece as diretrizes para manutenção, desenvolvimento e evolução do repositório.

## 1. Objetivo

O objetivo é manter um processo de desenvolvimento organizado, rastreável e seguro, garantindo qualidade nas alterações realizadas.

## 2. Processo de contribuição

Toda alteração deverá seguir o fluxo:

Issue → Branch → Implementação → Pull Request → CI → Revisão → Merge.

Alterações diretamente na branch `main` devem ser evitadas.

## 3. Issues

Antes de iniciar uma melhoria ou correção:

1. Verifique se já existe uma Issue relacionada.
2. Caso não exista, crie uma nova Issue.
3. Descreva claramente o problema ou a funcionalidade desejada.
4. Defina o escopo da alteração.

Utilize os templates disponíveis no repositório.

## 4. Branches

Cada atividade deverá utilizar uma branch específica, criada a partir da `main` atualizada.

Convenções recomendadas:

- `feat/`: novas funcionalidades.
- `fix/`: correções.
- `refactor/`: refatorações.
- `test/`: implementação de testes.
- `docs/`: documentação.
- `chore/`: manutenção.
- `ci/`: integração contínua.

Exemplos:

`feat/document-processing`

`fix/file-validation`

`test/translation-tests`

## 5. Commits

Os commits devem seguir preferencialmente o padrão Conventional Commits.

Exemplos:

- `feat: add document validation`
- `fix: correct file numbering`
- `test: add translation unit tests`
- `docs: update contribution guidelines`
- `chore: configure ruff`

As mensagens devem ser objetivas e descrever a alteração realizada.

## 6. Pull Requests

Toda alteração deverá ser submetida por Pull Request direcionado à branch `main`.

O Pull Request deverá:

- Descrever o objetivo da alteração.
- Informar a Issue relacionada, quando aplicável.
- Listar as principais modificações.
- Informar os testes e validações realizados.
- Indicar possíveis impactos em outras funcionalidades.

Utilize o template de Pull Request disponível no repositório.

## 7. Qualidade de código

As alterações Python devem respeitar as configurações de qualidade definidas no projeto.

As ferramentas de análise estática e formatação serão executadas localmente e pela integração contínua.

## 8. Testes

Sempre que aplicável, novas funcionalidades e correções deverão possuir testes automatizados.

Os testes devem utilizar dados artificiais e ambientes controlados.

Integrações com APIs, serviços externos, Microsoft Word e Google Sheets não devem utilizar credenciais ou documentos reais durante testes automatizados.

## 9. Segurança

Não devem ser enviados ao repositório:

- Senhas.
- Chaves de API.
- Tokens de autenticação.
- Arquivos de credenciais.
- Documentos confidenciais.
- Dados pessoais ou informações sensíveis.

Utilize variáveis de ambiente e os arquivos de configuração de exemplo disponibilizados no projeto.

## 10. Integração

O Pull Request deverá passar pelas verificações obrigatórias da CI e respeitar as regras de proteção da branch `main`.

A integração deverá acontecer somente após o atendimento dos requisitos de revisão e validação configurados no repositório.

## 11. Considerações finais

Contribuições devem manter o escopo da alteração, preservar funcionalidades existentes e priorizar segurança, legibilidade, manutenibilidade e qualidade do código.
