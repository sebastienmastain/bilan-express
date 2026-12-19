# Bilan express — le bilan de santé d'un PC Windows en 2 minutes

**Nouveautés 1.1.6 : un poste sans Wi-Fi ne fait plus échouer le bilan (code 0), utile avec un RMM ou une tâche planifiée.**
Mode hors ligne : la case « Hors ligne (aucune connexion Internet) » du lanceur (option `-SansDebit`) fait le bilan sans contacter aucun site.

![Aperçu du rapport](apercu.jpg)

Script PowerShell **gratuit**, en français, pour les informaticiens qui interviennent chez des TPE.
Il analyse un PC Windows et produit un **rapport noté sur 100**, lisible par le client, avec les recommandations par priorité.

**Lecture seule : rien n'est modifié sur le PC.** Le script lit, mesure, et écrit uniquement son rapport.

## Ce qui est vérifié

| Thème | Contrôles |
|---|---|
| Poste | Version de Windows et date de fin de support, âge estimé, mémoire, disques, démarrage, mises à jour, dernier redémarrage, batterie, historique de fiabilité (indice de stabilité Windows, plantages des 30 derniers jours) |
| Sécurité | Antivirus et Defender, pare-feu, administrateurs, comptes sans mot de passe, Bureau à distance, UAC, BitLocker, SMBv1 |
| Internet et Wi-Fi | Latence, pertes, débits descendant et montant, signal Wi-Fi |

## Le plus simple : double-cliquer (aucune commande à taper)

1. Bouton vert **Code** > **Download ZIP**, puis clic droit sur le ZIP > **Extraire tout…**
2. Dans le dossier extrait, double-cliquez sur **Lancer le bilan**.  
   Si Windows affiche « Windows a protégé votre ordinateur » (le fichier vient d'Internet) : **Informations complémentaires** > **Exécuter quand même**.
3. Une fenêtre s'ouvre : nom du client, cases à cocher (administrateur, rapport détaillé, hors ligne), bouton **Lancer le bilan**.
4. Le rapport s'ouvre tout seul à la fin (Ctrl+P pour en faire un PDF).

Le blocage des scripts de Windows n'est levé que pour ce lancement : rien n'est modifié sur le PC.

## En ligne de commande

1. Téléchargez le script : **[Bilan-Express.ps1 (lien direct)](https://raw.githubusercontent.com/sebastienmastain/bilan-express/main/Bilan-Express.ps1)** (clic droit > « Enregistrer le lien sous »), ou bouton « Download raw file » sur la page du fichier.  
   ⚠️ Ne faites pas « Enregistrer sous » sur la page GitHub du fichier : vous obtiendriez la page web, pas le script (erreurs « Jeton inattendu » au lancement).  
   Copiez-le sur une clé USB ou dans `C:\Pactio` sur le PC à analyser.
2. Ouvrez PowerShell (en administrateur si possible : le bilan est plus complet).
3. Lancez :

```powershell
cd C:\Pactio
Set-ExecutionPolicy -Scope Process Bypass -Force
.\Bilan-Express.ps1 -Client "Boulangerie Martin"
```

4. Ouvrez `Bilan_Boulangerie Martin\Rapport_Bilan_Sante.html`, puis Ctrl+P pour en faire un PDF.

**Ou en une commande**, depuis la [PowerShell Gallery](https://www.powershellgallery.com/packages/Bilan-Express) :

```powershell
Install-Script -Name Bilan-Express -Scope CurrentUser
Set-ExecutionPolicy -Scope Process Bypass -Force
Bilan-Express.ps1 -Client "Boulangerie Martin"
```

Installé ainsi, le rapport s'enregistre sur le Bureau.

`Set-ExecutionPolicy -Scope Process` ne vaut que pour la fenêtre ouverte.

Options :

- `-Detaille` ajoute au rapport une annexe **« Détail des vérifications »** : chaque contrôle effectué, la valeur relevée, le seuil appliqué et le résultat (OK, à surveiller, à corriger), y compris tout ce qui est en ordre. C'est la preuve, pour le client, de ce qui a été vérifié. Avec cette option, l'annexe liste aussi les 5 derniers plantages de l'historique de fiabilité (date, programme, type).
- `-SansDebit` ou `-SansReseau` : **aucune connexion réseau** pendant le bilan (ni débit, ni temps de réponse, ni résolution de noms, ni recherche de l'opérateur). La note Internet est alors « non mesurée ».

Sans droits d'administrateur, BitLocker, SMBv1 et la santé des disques ne peuvent pas toujours être lus : ils sont notés **« non vérifié (lancez en administrateur) »**, le rapport dit combien de points n'ont pas pu être vérifiés, et la note ne peut pas atteindre 100/100 tant qu'il en reste.

```powershell
.\Bilan-Express.ps1 -Client "Boulangerie Martin" -Detaille
```

Prérequis : Windows 10 ou 11, PowerShell 5.1. Aucun module à installer. Le guide de démarrage illustré est dans `Bilan-Express_Demarrage.pdf`.

## Aller plus loin

Le Bilan express est limité à un PC. Le **[Pack TPE](https://pactiofr.gumroad.com/l/pack-tpe)** (39 €) ajoute :

- la tournée de tous les PC du client, réunis dans un seul rapport ;
- le scan du réseau (box, NAS, imprimantes, caméras, ports à risque) ;
- l'option serveur et domaine Active Directory ;
- la migration vers un nouveau PC (fichiers, navigateurs, Outlook, imprimantes, logiciels) ;
- votre logo et vos couleurs sur le rapport, et des procédures PDF illustrées.

Les autres outils Pactio (GPO pour TPE, audit Microsoft 365 et Intune, contrats de maintenance) : **[pactiofr.gumroad.com](https://pactiofr.gumroad.com)**

## Licence

Gratuit, usage libre y compris chez vos clients. Revente et redistribution interdites (détail dans `LICENCE.txt`). Fourni en l'état, à tester sur un périmètre restreint avant un usage général.

Pactio est un nom commercial de Sébastien Mastain EI, administrateur systèmes et réseaux depuis 27 ans (Isère).

## Historique

- **1.1.6 (18/12/2026)** : poste sans carte sans fil (ou sans service Wi-Fi) : le bilan finissait avec le code de sortie 1, et un outil qui le lance (RMM, tâche planifiée) croyait à un échec. Maintenant : code 0, et la ligne Wi-Fi dit « pas de carte sans fil » (sans objet).
- **1.1.5c (16/12/2026)** : « Lancer le bilan.cmd » appelle PowerShell par son chemin complet (`%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe`), aucun script de bilan modifié.
- **1.1.5 (13/12/2026)** : correction d'un faux 100/100 en compte standard. Un point illisible sans droits d'administrateur (BitLocker, SMBv1, santé des disques) est désormais « non vérifié (lancez en administrateur) », jamais en vert ; tant qu'un point n'est pas vérifié, ni 100/100 ni « Bon état général », et la page de synthèse dit combien de points n'ont pas pu être vérifiés. Avec `-SansReseau` ou `-SansDebit`, plus aucune connexion réseau. Lanceur : case « Hors ligne (aucune connexion Internet) ». Guide `Bilan-Express_Demarrage.pdf` mis à jour (option hors ligne).

- **19/11/2026** : mention de copyright dans les fichiers et ajout de `LICENCE.txt` (aucun changement du bilan).
- **Lanceur 1.1.2 (02/11/2026)** : le lanceur ouvre désormais le bilan dans une fenêtre PowerShell visible, sans commande encodée. L'ancienne version pouvait être signalée à tort par Windows Defender (faux positif). Merci à NINJAMC sur r/Sysadmin_Fr pour le signalement.

---
© 2026 Sébastien Mastain. Tous droits réservés. Diffusé sous la marque Pactio.
