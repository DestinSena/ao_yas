# Analyse des offres – YAS (version simple, sans IA)

Tout le code est dans `app.py`. Aucune clé API, aucun service IA : tout s'exécute sur votre ordinateur.

## Installation
1. Installez Python 3.10 ou plus récent.
2. `pip install -r requirements.txt`
3. (Optionnel, pour lire les scans) installez Tesseract :
   - Windows : https://github.com/UB-Mannheim/tesseract/wiki (cochez le pack français)
   - Linux : `sudo apt install tesseract-ocr tesseract-ocr-fra`

## Lancement
`streamlit run app.py`

## Utilisation
1. Chargez la grille Excel des critères. Les soumissionnaires sont détectés à partir des en-têtes « Justification / Conformité / Note ».
2. Décochez les critères à ne pas évaluer.
3. Déposez les offres de chaque soumissionnaire (PDF, Word, Excel, CSV, PowerPoint, images, ZIP).
4. Cliquez sur « Analyser les offres ».
5. Corrigez si besoin la conformité et la justification dans le tableau : la note se met à jour.
6. Téléchargez le fichier Excel : la grille remplie + une feuille « Résultats » avec les totaux.

## Comment la conformité est déterminée (règles, sans IA)
- Le critère est retrouvé dans les offres par ses mots-clés. Les passages les plus proches sont cités avec leur page.
- Critère chiffré : les valeurs et unités de l'exigence sont recherchées dans l'offre.
  - toutes trouvées → Conforme ; une partie → Partiellement conforme ;
  - une valeur différente de même unité → Non conforme (signalée « à vérifier ») ;
  - valeur absente → Partiellement conforme.
- Critère sans chiffre : Conforme si la plupart des mots-clés sont retrouvés, sinon Partiellement conforme.
- Aucun passage trouvé → « aucune précision » et Non conforme.
- Notes : Conforme 10, Partiellement conforme 5, Non conforme 0.

Ce sont des règles simples : elles ne comprennent pas le sens d'un texte. Relisez les lignes signalées et corrigez-les dans le tableau avant de conclure.
