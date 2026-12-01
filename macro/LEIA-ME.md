# Macro: gerador de desenhos 2D (SolidWorks)

Não precisa instalar nada além do próprio SolidWorks.

## Instalação (uma vez só)
1. Crie uma pasta para a macro, por exemplo `C:\Macros\Desenhos2D`. A memória da macro (`acervo.txt` e `historico.txt`) fica nela.
2. No SolidWorks: **Ferramentas → Macro → Nova**. Salve como `Desenhos2D.swp` dentro dessa pasta. O editor do VBA vai abrir.
3. No editor do VBA: **Arquivo → Importar arquivo** e escolha `Desenhos2D.bas`.
4. Na árvore à esquerda, apague o módulo que veio vazio (clique direito → Remover → Não exportar) e salve.
5. (Opcional) Crie um botão na barra: **Ferramentas → Personalizar → Comandos → Macro**, aponte para o `.swp` e escolha a sub `main`.

## Uso
Não há menu: a macro decide pelo que está aberto.

1. **Primeira vez:** ela pede a pasta dos desenhos de referência e estuda esses desenhos. Isso acontece uma única vez.
2. **Peça aberta:** gera o desenho ao lado da peça, com uma nota de PENDÊNCIAS.
3. **Desenho revisado aberto:** pergunta se pode aprender com ele. Só confirme depois que o projetista corrigiu o desenho.

Desenhos gerados e não revisados nunca entram na memória. A macro só aprende com o que alguém confirmou.

## Teste seguro
Na primeira execução, aponte para uma **cópia** dos desenhos de uma família só (ex.: obturadores). Depois, teste com uma peça que já tem desenho e compare o resultado.
