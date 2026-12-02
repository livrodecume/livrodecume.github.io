# Livro de Cume

Caderneta de escaladas, trilhas, travessias e montanhas, no Brasil e em qualquer país.

- Registra vias com graduação brasileira, francesa, americana (YDS), UIAA ou alpina, e trilhas, travessias e ascensões com cume e altitude.
- Objetivos opcionais: metas pessoais, listas de cumes (Sete Cumes, 5 mais altos do Brasil, seis mil dos Andes) e o roadmap da homologação de guias pela ABGM (requisitos mínimos da CBME).
- Funciona sem internet depois do primeiro acesso (app web instalável).
- Os dados ficam só no aparelho de quem usa; nada é enviado a servidor nenhum.
- Catálogo próprio de vias, trilhas e montanhas, importado por planilha. O modelo está em `modelos/` e é gerado por `ferramentas/gerar-modelo.py`.
- Importa trilhas em GPX ou KML (Wikiloc, Strava, Garmin, AllTrails, Gaia GPS).
- Exporta os registros em CSV e faz backup leve ou completo.

## Instalar

Abra o endereço do app no celular:

- **iPhone (Safari):** Compartilhar → Adicionar à Tela de Início. Instale antes de começar a usar.
- **Android (Chrome):** menu ⋮ → Instalar app.
- **Computador (Chrome ou Edge):** ícone de instalar na barra de endereço.

## Publicar uma atualização

1. Edite os arquivos.
2. Aumente `VERSION` em `sw.js` (por exemplo `livro-de-cume-v1.1.1`) e `APP_VERSION` em `index.html`.
3. Envie para o GitHub. Quem já instalou recebe o aviso “Nova versão disponível” ao abrir o app com internet.

## Referências

Esforço em trilhas pela metodologia FEMERJ. O roadmap opcional da ABGM segue CBME DT-2016/04 (atividades mínimas), CBME DT-2018/01 (cursos obrigatórios) e FEMERJ STE-2015/01 (classificação de trilhas), vigentes em dezembro de 2026. Confira sempre as versões atuais no site da ABGM.
