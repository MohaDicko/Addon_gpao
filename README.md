# Addon GPAO — Suivi Production (SAP Business One / SAP HANA)

Implémentation complète des règles de gestion **RG-SP-01 à RG-SP-19** pour l’écran **« Entrée en stock des produits fabriqués » (`OIGN` / Form `65214`)** et les adaptations de l’**« Ordre de production » (`OWOR` / Form `65211`)**.

## Architecture de la solution

- **`src/Gaselia.Gpao.Core`** (`netstandard2.0`) :
  - `Models/` : Modèles métier, référentiels (`ProductionLineRef`, `ProductionOrderRef`, `ItemMasterRef`, `ShiftSchedule`, `InterferenceRow`), structures par unité (`Common`, `CO₂`, `Plasturgie`, `BG`, `Siroperie`).
  - `Services/ProductionValidationService.cs` : Tous les contrôles bloquants (`RG-SP-01` à `RG-SP-06`, `RG-SP-11`, `RG-SP-12/13` CO₂, `RG-SP-13/14` Plasturgie, `RG-SP-15` BG, `RG-SP-16` Siroperie, `RG-SP-17` Interférences).
  - `Services/ProductionCalculationService.cs` : Tous les calculs et automatismes (`RG-SP-07` Total conforme, `RG-SP-08` Écart conditionnement, `RG-SP-09` Dates/heures de quart avec bascule minuit +1j, calculs par unité, `RG-SP-18` TRS / TRG / Débit bon global).
  - `Services/TabVisibilityService.cs` : Affichage conditionnel des onglets, champs obligatoires, libellés dynamiques Plasturgie (`Carton`/`Caisse`/`Big bag`), quarts autorisés par unité (`CO₂` = 2 quarts, autres = 3 quarts).
  - `Sap/HanaProductionRepository.cs` : Requêtes SQL SAP HANA (`OWOR`, `WOR1`, `OITM`, `ITT1`, `@GAS_LIGNE_PROD`, `@GAS_LIGNE_OP`).

- **`src/Gaselia.Gpao.SapAddon`** (`.NET Framework 4.8`, x64 — Addon SAP B1 UI/DI API) :
  - `Program.cs` : Connexion SSO UI/DI API, initialisation schéma, routage des événements.
  - `Infrastructure/SapMetadataInstaller.cs` : Création automatique des UDT (`@GAS_LIGNE_PROD`, `@GAS_LIGNE_OP`, `@GAS_INTERF_CAT`, `@GAS_MACHINE`, `@GAS_SP_INTERF`, `@GAS_SP_SIROP_MP`) et UDF (`OIGN`, `OWOR`, `OITM`).
  - `Forms/ReceiptFromProductionFormHandler.cs` : Gestion de l'écran `65214` (onglets dédiés, champs grisés en lecture seule, recalcul temps réel, blocage sur bouton OK).
  - `Forms/ProductionOrderFormHandler.cs` : Gestion de l'écran `65211` (renommage Date d'ouverture / Date de fin, ajout Heure d'ouverture / Heure de fin / Quart filtré).

- **`hana/`** :
  - `SBO_SP_TransactionNotification_GPAO.sql` : Filet de sécurité côté serveur SAP HANA (`ObjectType = '59'`) bloquant toute saisie incohérente même hors UI.
  - `01_views_trs_trg_hana.sql` : Vue analytique `V_GAS_SUIVI_PRODUCTION_TRS` pour le reporting TRS/TRG.

- **`tests/Gaselia.Gpao.Tests`** (`net9.0`, xUnit) :
  - Suite de tests unitaires couvrant `RG-SP-01` à `RG-SP-19` dont la reproduction exacte du document exemple **n° 7686** (Annexe page 8).

## Exécution des tests et déploiement

```powershell
# Lancer la suite de tests métier
dotnet test Gaselia.Gpao.sln
```

Pour compiler l'exécutable de l'addon sur le serveur/poste équipé du **SAP Business One SDK** :
1. Ouvrir `src/Gaselia.Gpao.SapAddon/Gaselia.Gpao.SapAddon.csproj` dans Visual Studio (vérifier les chemins `SAPbouiCOM.dll` et `SAPbobsCOM.dll`).
2. Compiler en `Release | x64` et packager via Extension Manager / Add-on Registration Wizard.
3. Déployer les scripts SQL du dossier `hana/` sur votre schéma SAP HANA.
