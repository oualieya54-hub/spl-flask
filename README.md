# SPL — Suivi Fournisseurs (version Python / Flask)

Application desktop Windows en Python (Flask pour la logique métier +
pywebview pour la fenêtre native). Import de RFQ Excel, calcul du prix
total par article, et suivi automatique des gains/pertes par rapport au
dernier RFQ enregistré pour le même article et le même fournisseur.

Les données sont stockées **localement** dans une base SQLite, dans :
```
%APPDATA%\SPL-Suivi-Fournisseurs\spl.db
```

## Prérequis (pour construire l'application — une seule fois)

- [Python](https://www.python.org/downloads/) 3.10 ou plus récent.
  ⚠️ Pendant l'installation, coche bien la case **"Add python.exe to PATH"**.

## Construire l'exécutable

1. Dézippe le dossier `spl-flask` quelque part sur ton PC.
2. Double-clique sur **`build.bat`**.
3. Une fenêtre noire s'ouvre et installe automatiquement tout ce qu'il
   faut, puis construit l'application. Ça prend 1 à 2 minutes.
4. Une fois terminé, va dans le dossier `dist` : tu y trouveras
   **`SPL Suivi Fournisseurs.exe`**.

C'est tout. Ce fichier `.exe` est autonome : tu peux le copier, le
renommer, le mettre sur le Bureau, l'envoyer à quelqu'un d'autre — il n'a
besoin ni de Python ni d'aucune installation pour fonctionner. La personne
qui l'utilise n'a qu'à double-cliquer dessus.

*(Optionnel : clique droit sur l'exe → Créer un raccourci, puis mets ce
raccourci sur le Bureau ou épingle-le au menu Démarrer.)*

## Tester avant de construire l'exe (optionnel)

Si tu veux tester rapidement sans passer par `build.bat` :
```
pip install -r requirements.txt
python main.py
```

## Mettre à jour l'application plus tard

Si le code (`app.py`, `main.py`, ou `static/index.html`) est modifié,
relance simplement `build.bat` pour régénérer l'exe. Les données déjà
enregistrées ne sont pas affectées : elles vivent dans `%APPDATA%`,
indépendamment du dossier du programme.

## Structure du projet

```
spl-flask/
  app.py              logique métier : lecture Excel, calcul gain/perte, base SQLite
  main.py              point d'entrée desktop (fenêtre pywebview + serveur Flask)
  static/
    index.html          interface de l'application
  build/
    icon.ico             icône de l'application
  requirements.txt
  build.bat             construit l'exe en un clic
```
# spl-flask
