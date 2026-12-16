---
name: versao
description: Regras para decidir e aplicar a atualização de versão (SemVer) do app antes de abrir um PR. Use ao preparar um PR ou quando for mudar versao.py.
---

# Atualização de versão (SemVer `MAIOR.MENOR.CORREÇÃO`)

- Correção de bug que o usuário pode perceber → CORREÇÃO (1.0.5 → 1.0.6).
- Função nova ou mudança de comportamento visível ao usuário → MENOR (1.0.6 → 1.1.0).
- Só testes, refatoração sem efeito visível, lint, CI ou docs internas → **não** muda a versão.
- Uma atualização por PR (não uma por commit). Se o PR tiver correção e função nova, vale a maior (MENOR).
- Ao atualizar, mudar **todos** os lugares: `versao.py` (`__version__`) e as duas menções em `README.md` (título e seção Suporte). Conferir com `grep -rn "1\.0\.[0-9]" --include=*.py --include=*.md .`.
- Commit separado: `Versão X.Y.Z` com um resumo curto das mudanças no corpo. O mesmo resumo vai na descrição do PR, para o Samuel usar no release.

Merge na `main` e criação de tag continuam exigindo autorização do Samuel (ver `CLAUDE.md`).
