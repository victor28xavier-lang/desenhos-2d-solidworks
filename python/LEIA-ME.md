# Gerador de desenhos 2D (SolidWorks)

## Instalação (uma vez só)
1. Instale o Python 3.9 ou mais novo em python.org (marque "Add Python to PATH").
2. No terminal: `pip install pywin32`
3. Coloque `desenhos2d.py` numa pasta própria, por exemplo `C:\desenhos2d`.

## Uso
Deixe o SolidWorks aberto, ou o programa abre ele sozinho.

```
cd C:\desenhos2d
python desenhos2d.py indexar  "C:\caminho\dos\desenhos"
python desenhos2d.py sugerir  "C:\...\obturador_novo.SLDPRT"
python desenhos2d.py gerar    "C:\...\obturador_novo.SLDPRT"
python desenhos2d.py aprender "C:\...\obturador_novo.SLDDRW"
```

- **indexar**: lê todos os .SLDDRW da pasta e cria o `acervo.json`. Rode uma vez e depois só quando entrarem desenhos novos que não foram feitos pelo programa.
- **sugerir**: só mostra os 5 desenhos mais parecidos, sem gerar nada. Bom para ver se ele "entende" as peças.
- **gerar**: copia o desenho mais parecido, troca o modelo e ajusta a escala se a peça mudou de tamanho. Ele também marca as cotas soltas e os recursos novos numa nota de PENDÊNCIAS e num arquivo `.pendencias.txt`.
- **aprender**: rode depois que o projetista revisar o desenho gerado. O programa registra as correções e passa a usar esse desenho como exemplo.

## Como testar sem risco
1. Trabalhe numa **cópia** da pasta de desenhos, nunca nos originais.
2. Indexe uns 20 a 30 desenhos de uma família só (ex.: obturadores).
3. Escolha uma peça que **já tem desenho**, tire o desenho dela do acervo e rode `gerar`. Depois compare com o desenho real.

## Limitações desta versão
- Lê só a folha ativa de cada desenho.
- Não cria vistas nem cotas novas: aponta onde faltam.
- Os pesos da comparação (função `distancia`) são um chute inicial e devem ser calibrados com os desenhos de vocês.
