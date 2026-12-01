# Desenhos 2D automáticos para SolidWorks

Gera o desenho 2D de uma peça nova a partir do desenho mais parecido que já existe, e aprende com as correções do projetista.

## Como funciona
1. **Estuda as referências (uma vez):** lê os desenhos existentes e guarda um resumo de cada peça: dimensões, volume e recursos como furos, chanfros e cortes.
2. **Gera:** para uma peça nova, acha o desenho mais parecido, copia e troca o modelo. Se o tamanho da peça mudou, ajusta a escala.
3. **Avisa:** o que não sabe resolver (cotas soltas, recursos novos) vai numa nota de PENDÊNCIAS no desenho.
4. **Aprende:** depois que o projetista revisa o desenho, ele entra na memória como exemplo. Desenhos não revisados nunca entram.

## Versões
- [`macro/`](macro/): macro VBA que roda dentro do SolidWorks, sem instalar nada. **Recomendada.**
- [`python/`](python/): mesma lógica em Python (precisa de Python + pywin32).

Cada pasta tem um LEIA-ME com a instalação e o uso.

## Status
Primeira versão, ainda não testada no SolidWorks. Teste numa **cópia** dos desenhos.
