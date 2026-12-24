# Cahier des Charges — Addon GPAO SAP Business One (Gaselia)

Sources de référence officielles :
1. **Règles de Gestion V1** (06 août 2026) — `RG-SP-01` à `RG-SP-13` (Écran `OIGN` / `65214`)
2. **Maquettes V3** (18 novembre 2026) — `RG-SP-10` à `RG-SP-19` (Écrans `OIGN` / `65214` et `OWOR` / `65211`)
3. **Règles de gestion V3 client** — [document source](./client-references/Regles%20de%20gestion%20GPAO%20SAP%20-%20BG%20Siroperie%20Plasturgie%20CO2%20V3.docx)
4. **Compte rendu de revue client du 24 décembre 2026** — [transcription source](./client-references/Echanges%20sur%20les%20règles%20de%20gestion%20de%20l%27Addon%20GPAO.docx)

Les deux documents client sont conservés dans `docs/client-references/`. La revue précise que les paramètres et données métier annoncés comme « à fournir » ou « à valider » restent à confirmer ; elle identifie également le socle commun et BG comme première étape de recette.

---

## 1. Écran Ordre de Production (`OWOR` / FormTypeEx = `65211`) — Slide 7

- Renommer **« Date de lancement »** → **« Date d'ouverture »**
- Renommer **« Date de clôture réelle »** → **« Date de fin »**
- Ajouter **« Ligne de production »** (`U_GAS_LIGNE`)
- Ajouter **« Heure d'ouverture »** (`U_GAS_H_OUV`)
- Ajouter **« Heure de fin »** (`U_GAS_H_FIN`)
- Ajouter **« Quart »** (`U_GAS_QUART`) filtré selon le type de production :
  - Siroperie : `3` quarts (Matin, Après-Midi, Nuit)
  - Plasturgie Préforme : `3` quarts (Matin, Après-Midi, Nuit)
  - Plasturgie Bouchon : `3` quarts (Matin, Après-Midi, Nuit)
  - CO₂ : `2` quarts (**Matin, Nuit** — pas Après-Midi)
  - Conditionnement : `3` quarts (Matin, Après-Midi, Nuit)

---

## 2. Écran Entrée en stock des produits fabriqués (`OIGN` / FormTypeEx = `65214`)

### 2.1 Onglet 1 : Socle commun / Suivi Production (`RG-SP-01` à `RG-SP-09`, `RG-SP-12 v3`)
**Champs :**
- Équipe (`U_GAS_EQUIPE`)
- Code Chef Équipe (`U_GAS_CHEF_EQ`)
- Nom Chef Équipe (`U_GAS_NOM_CHEF`)
- Quart (`U_GAS_QUART`)
- Date Début (`U_GAS_DATE_DEB`, lecture seule)
- Heure Début (`U_GAS_HEURE_DEB`, lecture seule)
- Date Fin (`U_GAS_DATE_FIN`, lecture seule, +1j si nuit à cheval sur minuit)
- Heure Fin (`U_GAS_HEURE_FIN`, lecture seule)
- Cadence Opératoire (`U_GAS_CADENCE_OP`, `<= Cadence nominale`)
- Nb Moule Fonctionnel (`U_GAS_NB_MOULES`, `<= Nb moules nominal`)
- Nb Vanne Fonctionnelle (`U_GAS_NB_VANNES`, `<= Nb vannes nominal`)
- Préforme chargée (`U_GAS_PREF_CHARG`, `<= Préformes planifiées OF`)
- Préforme Soufflée (`U_GAS_PREF_SOUF`)
- Préforme Conso. Compteur (`U_GAS_PREF_CONSO`)
- Bouteille Soutirée (`U_GAS_BTLE_SOUT`)
  - Chaîne décroissante (`RG-SP-04`) : `Préformes chargées > Préformes soufflées > Préformes conso. compteur > Bouteilles soutirées`
- Blocage Produit (Pack) (`U_GAS_BLOCAGE_PK`, facultatif, accepte `0`)
- Total Conforme Bout de Ligne (Pack) (`U_GAS_TOT_CONF_PK`, lecture seule, `<= Bouteilles soutirées / Nb btle par pack`)
- Écart de conditionnement (Pack) (`U_GAS_ECART_PK`, lecture seule, `= (Bouteilles soutirées / Nb btle par pack) - Quantité Contenu`)
- **Tableau des interférences** (`@GAS_SP_INTERF`) + **Bloc complet Temps & Indicateurs TRS / TRG** (`RG-SP-18`)

### 2.2 Onglet 2 : `CO₂` (`RG-SP-13 v3` — Slide 3)
- Socle commun rappel : Équipe, Quart (Matin / Nuit), Nom Chef Équipe, Cadence Opératoire
- Relevés de compteur du quart :
  - Qté début production (`U_GAS_CO2_QTE_DEB`) — `< Qté fin`
  - Qté fin production (`U_GAS_CO2_QTE_FIN`) — `> Qté début`
  - Quantité produite (`U_GAS_CO2_QTE_PRD`, calculé `= Qté fin - Qté début`)
  - Quantité stockée (`U_GAS_CO2_QTE_STK`, repris de Contenu, `<= Qté produite`)
  - Écart / Perte CO₂ (`U_GAS_CO2_ECART`, calculé `= Qté produite - Qté stockée`)
  - Cycle de production (`U_GAS_CO2_CYCLE`, NB Slide 3)
- **Tableau des interférences** (avec `N°`, `Machine`, `Début`, `Fin`, `Catégorie`, `Libellé`, `Durée`, `N° d'appel`)
- **Bloc complet Temps & Indicateurs TRS / TRG**

### 2.3 Onglet 3 : `Plasturgie` (`RG-SP-14 v3` — Slide 4)
- Identification et conditionnement :
  - Type (`U_GAS_PL_TYPE`, liste déroulante : `Bouchon` / `Préforme`)
  - Couleur (`U_GAS_PL_COULEUR`, **liste déroulante**)
  - Grammage (`U_GAS_PL_GRAMMAGE`, **liste déroulante**, ex: `18,7 g`)
  - Numéro de lot matière (`U_GAS_PL_LOT_MAT`)
  - Stockage (`U_GAS_PL_STOCKAGE`, liste déroulante : `Carton` / `Caisse` / `Big bag`)
  - Qté par unité de stockage (`U_GAS_PL_QTE_UNIT`)
  - N° 1er carton / caisse / BB (`U_GAS_PL_NUM_DEB`, libellé dynamique selon Stockage)
  - N° dernier carton / caisse / BB (`U_GAS_PL_NUM_FIN`, `>= N° 1er`, libellé dynamique)
- Champs calculés (Maquette V3 — sans *Quantité fin production*) :
  - Nombre de cartons / caisses / BB (`U_GAS_PL_NB_UNIT`, `= N° dernier - N° 1er`)
  - Quantité produite (`U_GAS_PL_QTE_PRD`, `= Nb unités * Qté par unité`)
- Production et performance :
  - Cadence opératoire (`U_GAS_PL_CADENCE`, `<= Cadence standard`)
  - Compteur début (`U_GAS_PL_CPT_DEB`)
  - Compteur fin (`U_GAS_PL_CPT_FIN`, `> Compteur début`)
- Pertes matière (Kg) :
  - Purge matière (Kg) (`U_GAS_PL_PURGE_KG`)
  - Déchet (Kg) (`U_GAS_PL_DECHET_KG`)
  - Produit trié (Kg) (`U_GAS_PL_TRIE_KG`)
  - Quantité silo (Kg) (`U_GAS_PL_SILO_KG`)
- **Tableau des interférences** + **Bloc complet Temps & Indicateurs TRS / TRG**

### 2.4 Onglet 4 : `BG — Boissons Gazeuses` (`RG-SP-15 v3` — Slide 5)
- Identification du quart : Ligne, Jour, Code Production, Produit, Format, Type de préforme, Type de bouchon
- Paramètres de ligne : N° de Lot, Cadence réglée (`btle/h`), Nombre de moules, Contenu net (`ml`), Nombre de vannes
- Réalisation du quart : Total Palette, Pack vrac, Échantillon Labo (`Btle`), Rebut production (`Btle`), Total Pack (`= Total Palette * Nb packs/pal + Pack vrac`)
- Consommation matières premières : Préforme consommée (`u`), Bouchon consommé (`u`), Étiquette consommée (`u`), Boisson soutirée (`L`), CO₂ consommé (`Kg`), Film rétractable (`Kg`), Film étirable (`Kg`), Colle consommée (`u`)
- Déchets de production (Kg) : Déchet Préformes, Déchet Bouteilles vides, Déchet Bouchons
- **Tableau des interférences** + **Bloc complet Temps & Indicateurs TRS / TRG**

### 2.5 Onglet 5 : `Conditionnement` (Slide 2)
- Onglet prévu dans la structure, contenu non encore défini (renvoie vers *Suivi Prod.*).

### 2.6 Onglet 6 : `Siroperie` (`RG-SP-16 v3` — Slide 6)
- Identification de la préparation : N° de cuve, N° de lot sirop, Produit, Type de sirop (`Simple` / `Composé`), Technicien, Équipe fabrication, Quart fabrication, Nb unités fabriquées, Début/Fin fabrication, Début/Fin pasteurisation, Début/Fin mélange
- Matières premières consommées (`@GAS_SP_SIROP_MP`) : liée à la nomenclature des parfums SAP avec référence lot et date de péremption (`Article`, `Désignation`, `Qté Nom.`, `Qté Réelle`, `UdM`, `N° Lot MP`, `Péremption`)
- Paramètres process : Brix sirop simple (°Bx), Brix sirop fini (°Bx), pH sirop fini, Température de dissolution (°C), Temps de dissolution (Min), Densité sirop fini (kg/L)
- Réalisation de la préparation : Volume sirop simple (L), Eau dilution (L), Volume sirop fini produit (L), Volume transféré (L), Volume résiduel cuve (L), Pertes et purges (L)
- **Tableau des interférences** + **Bloc complet Temps & Indicateurs TRS / TRG**

---

## 3. Catégories d'interférence (`RG-SP-17` — Slide 8) & Calcul TRS / TRG (`RG-SP-18` — Slide 9)

### Catégories (`@GAS_INTERF_CAT`) :
1. `Temps non requis` → alimente *Temps non requis*
2. `Panne` (avec N° d'appel GMAO) → alimente *Perte de disponibilité*
3. `Réglage` → alimente *Perte de disponibilité*
4. `Changement` → alimente *Perte de disponibilité*
5. `Attente` (amont ou aval) → alimente *Perte de disponibilité*
6. `Manque matière` → alimente *Temps non requis (TRG seulement, suivi à part)*

### Indicateurs Temps & TRS/TRG (19 champs en lecture seule sur tous les onglets) :
1. Temps d'ouverture (TO) (`U_GAS_TPS_OUV`) = `Fin du quart - Début du quart`
2. Temps non requis (`U_GAS_TPS_NREQ`) = `Σ (Temps non requis + Manque matière)`
3. Dont manque matière (`U_GAS_TPS_MANQ`) = `Σ Manque matière`
4. Temps requis (`U_GAS_TPS_REQ`) = `TO - Temps non requis`
5. Perte de disponibilité (`U_GAS_PERTE_DISP`) = `Σ (Panne + Réglage + Changement + Attente)`
6. Temps de marche (`U_GAS_TPS_MARCHE`) = `Temps requis - Perte de disponibilité`
7. Temps net (`U_GAS_TPS_NET`) = `Quantité produite / Cadence nominale * 60`
8. Perte opératoire (`U_GAS_PERTE_VIT`) = `Temps de marche - Temps net`
9. Perte qualité (`U_GAS_PERTE_QUAL`) = `(Rebut + Échantillon labo) / Cadence nominale * 60`
10. Temps utile (`U_GAS_TPS_UTILE`) = `Temps net - Perte qualité`
11. Temps d'arrêt total (`U_GAS_TPS_ARR`) = `Σ toutes interférences`
12. Quantité produite (`U_GAS_QTE_PROD`)
13. Quantité bonne (`U_GAS_QTE_BONNE`)
14. Taux de disponibilité (`U_GAS_TX_DISP`) = `Temps de marche / Temps requis`
15. Taux de performance (`U_GAS_TX_PERF`) = `Temps net / Temps de marche`
16. Taux de qualité (`U_GAS_TX_QUAL`) = `Temps utile / Temps net`
17. TRS (`U_GAS_TRS`) = `Temps utile / Temps requis`
18. TRG (`U_GAS_TRG`) = `Temps utile / TO`
19. Débit bon global (`U_GAS_DEBIT_BON`) = `Quantité bonne / TO * 60`

---

## 4. Retours client validés (23/12/2026)

1. **Ordre de production (`OWOR` / `65211`)** :
   - Supprimer le champ *Ligne de production* (doublon avec *Code Ligne* déjà existant).
   - Retirer le champ *Quart* (ne doit pas figurer sur l'ordre de production).
   - Garder uniquement *Heure d'ouverture* et *Heure de fin* sans chevaucher les champs de droite, et ouverture instantanée (renommage via `GetAsXML()` sans boucle COM lente).
2. **Entrée en stock (`OIGN` / `65214`) — Socle commun** :
   - Transformer *Équipe* en liste déroulante (`Équipe A`, `Équipe B`, `Équipe C`, `Équipe D`).
   - Faire figurer les 8 champs du socle commun (*Équipe*, *Code Chef Équipe*, *Nom Chef Équipe*, *Quart*, *Date Début*, *Heure Début*, *Date Fin*, *Heure Fin*) sur **chacun des onglets** (`CO₂`, `Plasturgie`, `BG`, `Siroperie`).
3. **Onglet BG & suppression d'onglets** :
   - Supprimer les onglets *Suivi Prod.* (`tabSP`) et *Conditionnement* (`tabCOND`).
   - Ajouter sur l'onglet `BG` les 10 champs : *Cadence Opératoire*, *Nb Moule Fonctionnel*, *Nb Vanne Fonctionnelle*, *Préforme chargée*, *Préforme Soufflée*, *Préforme Conso. Compteur*, *Bouteille Soutirée*, *Blocage Produit (Pack)*, *Total Conforme (Pack)*, *Écart Conditionnement*.
4. **Onglet CO₂** :
   - Inclure la partie *Gestion du temps de production* (Temps de fonctionnement / marche, Temps d'arrêt total, Temps utile, Perte de vitesse / opératoire, et indicateurs TRS / TRG).
