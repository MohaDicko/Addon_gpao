-- ============================================================================
-- SAP Business One (SAP HANA) — Filet de sécurité serveur GPAO Suivi Production
-- À intégrer dans SBO_SP_TransactionNotification (ObjectType = '59' : OIGN)
-- Couvre les contrôles bloquants RG-SP-01 à RG-SP-06, CO2, Plasturgie, Siroperie
-- ============================================================================

-- Déclarations locales à placer en haut de SBO_SP_TransactionNotification si absentes :
-- DECLARE v_UnitType NVARCHAR(20);
-- DECLARE v_CadenceOp DECIMAL(19,6);
-- DECLARE v_CadenceNom DECIMAL(19,6);
-- DECLARE v_MoulesOp INT;
-- DECLARE v_MoulesNom INT;
-- DECLARE v_VannesOp INT;
-- DECLARE v_VannesNom INT;
-- DECLARE v_PrefCharg DECIMAL(19,6);
-- DECLARE v_PrefSouf DECIMAL(19,6);
-- DECLARE v_PrefConso DECIMAL(19,6);
-- DECLARE v_BtleSout DECIMAL(19,6);
-- DECLARE v_TotConfPk DECIMAL(19,6);
-- DECLARE v_BtleParPack INT;
-- DECLARE v_PrefPlanOF DECIMAL(19,6);
-- DECLARE v_Co2Deb DECIMAL(19,6);
-- DECLARE v_Co2Fin DECIMAL(19,6);
-- DECLARE v_Co2Stk DECIMAL(19,6);
-- DECLARE v_PlNumDeb INT;
-- DECLARE v_PlNumFin INT;
-- DECLARE v_PlCptDeb DECIMAL(19,6);
-- DECLARE v_PlCptFin DECIMAL(19,6);
-- DECLARE v_SiVolFini DECIMAL(19,6);
-- DECLARE v_SiVolTran DECIMAL(19,6);

IF :object_type = '59' AND (:transaction_type = 'A' OR :transaction_type = 'U') THEN

    SELECT
        IFNULL(LP."U_UNIT_TYPE", 'CONDITIONNEMENT'),
        IFNULL(H."U_GAS_CADENCE_OP", 0),
        IFNULL(LP."U_CAD_NOM", 0),
        IFNULL(H."U_GAS_NB_MOULES", 0),
        IFNULL(LP."U_MOULES_NOM", 0),
        IFNULL(H."U_GAS_NB_VANNES", 0),
        IFNULL(LP."U_VANNES_NOM", 0),
        IFNULL(H."U_GAS_PREF_CHARG", 0),
        IFNULL(H."U_GAS_PREF_SOUF", 0),
        IFNULL(H."U_GAS_PREF_CONSO", 0),
        IFNULL(H."U_GAS_BTLE_SOUT", 0),
        IFNULL(L."Quantity", 0),
        CASE WHEN IFNULL(I."U_GAS_BTLE_PK", 0) > 0 THEN I."U_GAS_BTLE_PK" ELSE IFNULL(LP."U_BTLE_PACK", 0) END,
        IFNULL((
            SELECT SUM(W1."PlannedQty")
            FROM "WOR1" W1
            INNER JOIN "OITM" I1 ON I1."ItemCode" = W1."ItemCode"
            WHERE W1."DocEntry" = L."BaseEntry"
              AND IFNULL(I1."U_GAS_TYPE_COMP", '') = 'PREFORME'
        ), 0),
        IFNULL(H."U_GAS_CO2_QTE_DEB", 0),
        IFNULL(H."U_GAS_CO2_QTE_FIN", 0),
        IFNULL(H."U_GAS_CO2_QTE_STK", L."Quantity"),
        IFNULL(H."U_GAS_PL_NUM_DEB", 0),
        IFNULL(H."U_GAS_PL_NUM_FIN", 0),
        IFNULL(H."U_GAS_PL_CPT_DEB", 0),
        IFNULL(H."U_GAS_PL_CPT_FIN", 0),
        IFNULL(H."U_GAS_SI_VOL_FIN", 0),
        IFNULL(H."U_GAS_SI_VOL_TR", 0)
    INTO
        v_UnitType, v_CadenceOp, v_CadenceNom, v_MoulesOp, v_MoulesNom,
        v_VannesOp, v_VannesNom, v_PrefCharg, v_PrefSouf, v_PrefConso,
        v_BtleSout, v_TotConfPk, v_BtleParPack, v_PrefPlanOF,
        v_Co2Deb, v_Co2Fin, v_Co2Stk,
        v_PlNumDeb, v_PlNumFin, v_PlCptDeb, v_PlCptFin,
        v_SiVolFini, v_SiVolTran
    FROM "OIGN" H
    INNER JOIN "IGN1" L ON L."DocEntry" = H."DocEntry" AND L."LineNum" = 0
    LEFT JOIN "OWOR" OF1 ON OF1."DocEntry" = L."BaseEntry" AND L."BaseType" = 202
    LEFT JOIN "@GAS_LIGNE_PROD" LP ON LP."Code" = OF1."U_GAS_LIGNE"
    LEFT JOIN "OITM" I ON I."ItemCode" = L."ItemCode"
    WHERE H."DocEntry" = TO_INT(:list_of_cols_val_tab_del);

    -- Uniquement pour les entrées issues d'un Ordre de Production (BaseType = 202)
    IF EXISTS (SELECT 1 FROM "IGN1" WHERE "DocEntry" = TO_INT(:list_of_cols_val_tab_del) AND "BaseType" = 202) THEN

        -- Contrôles embouteillage / conditionnement (Conditionnement & BG)
        IF UPPER(:v_UnitType) IN ('CONDITIONNEMENT', 'BG') THEN

            -- RG-SP-01 : Cadence opératoire <= Cadence nominale
            IF :v_CadenceNom > 0 AND :v_CadenceOp > :v_CadenceNom THEN
                error := 90001;
                error_message := 'RG-SP-01 : La cadence opératoire ne peut pas dépasser la cadence nominale de la ligne.';
            END IF;

            -- RG-SP-02 : Moules et vannes plafonnés
            IF :error = 0 AND :v_MoulesNom > 0 AND :v_MoulesOp > :v_MoulesNom THEN
                error := 90002;
                error_message := 'RG-SP-02 : Le nombre de moules fonctionnels (' || TO_NVARCHAR(:v_MoulesOp) || ') dépasse la capacité nominale de la ligne.';
            END IF;

            IF :error = 0 AND :v_VannesNom > 0 AND :v_VannesOp > :v_VannesNom THEN
                error := 90003;
                error_message := 'RG-SP-02 : Le nombre de vannes fonctionnelles (' || TO_NVARCHAR(:v_VannesOp) || ') dépasse la capacité nominale de la ligne.';
            END IF;

            -- RG-SP-03 : Préformes chargées <= Préformes planifiées (OF)
            IF :error = 0 AND :v_PrefPlanOF > 0 AND :v_PrefCharg > :v_PrefPlanOF THEN
                error := 90004;
                error_message := 'RG-SP-03 : Les préformes chargées dépassent la quantité planifiée sur l''ordre de production.';
            END IF;

            -- RG-SP-04 (a/b/c/d) : Chaîne de consommation décroissante
            IF :error = 0 AND (:v_PrefCharg <= :v_PrefSouf OR :v_PrefSouf <= :v_PrefConso OR :v_PrefConso <= :v_BtleSout) THEN
                error := 90005;
                error_message := 'RG-SP-04 : Chaîne de consommation incohérente (Préformes chargées > Soufflées > Conso. compteur > Bouteilles soutirées).';
            END IF;

            -- RG-SP-05 : Plafond total conforme bout de ligne
            IF :error = 0 AND :v_BtleParPack > 0 AND :v_TotConfPk > FLOOR(:v_BtleSout / :v_BtleParPack) THEN
                error := 90006;
                error_message := 'RG-SP-05 : Le total conforme bout de ligne dépasse le potentiel théorique de packs.';
            END IF;

            -- RG-SP-06 : Valeurs strictement > 0 (Blocage Produit Pack facultatif)
            IF :error = 0 AND (:v_CadenceOp <= 0 OR :v_MoulesOp <= 0 OR :v_VannesOp <= 0 OR :v_PrefCharg <= 0 OR :v_PrefSouf <= 0 OR :v_PrefConso <= 0 OR :v_BtleSout <= 0) THEN
                error := 90007;
                error_message := 'RG-SP-06 : Tous les champs de suivi production actifs doivent être renseignés et strictement supérieurs à zéro.';
            END IF;

        -- Contrôles CO2 (RG-SP-12 / RG-SP-13)
        ELSEIF UPPER(:v_UnitType) = 'CO2' THEN
            IF :v_Co2Deb <= 0 OR :v_Co2Fin <= :v_Co2Deb THEN
                error := 90012;
                error_message := 'RG-SP-12 : La quantité fin production CO2 doit être strictement supérieure à la quantité début.';
            ELSEIF :v_Co2Stk > (:v_Co2Fin - :v_Co2Deb) THEN
                error := 90013;
                error_message := 'RG-SP-12 : La quantité stockée CO2 ne peut pas dépasser la quantité produite.';
            END IF;

        -- Contrôles Plasturgie (RG-SP-13 / RG-SP-14)
        ELSEIF UPPER(:v_UnitType) = 'PLASTURGIE' THEN
            IF :v_PlNumFin < :v_PlNumDeb THEN
                error := 90014;
                error_message := 'RG-SP-13 : Le N° dernière unité de stockage doit être supérieur ou égal au N° 1ère unité.';
            ELSEIF :v_PlCptFin <= :v_PlCptDeb THEN
                error := 90015;
                error_message := 'RG-SP-13 : Le compteur fin doit être strictement supérieur au compteur début.';
            END IF;

        -- Contrôles Siroperie (RG-SP-16)
        ELSEIF UPPER(:v_UnitType) = 'SIROPERIE' THEN
            IF :v_SiVolTran > :v_SiVolFini THEN
                error := 90016;
                error_message := 'RG-SP-16 : Le volume transféré ne peut pas dépasser le volume de sirop fini produit.';
            END IF;
        END IF;

    END IF;
END IF;
