-- ============================================================================
-- SAP HANA — Vue analytique Suivi Production, Interférences, TRS / TRG (RG-SP-18)
-- ============================================================================

CREATE OR REPLACE VIEW "V_GAS_SUIVI_PRODUCTION_TRS" AS
SELECT
    H."DocEntry",
    H."DocNum",
    H."DocDate",
    OF1."DocNum" AS "OF_DocNum",
    OF1."U_GAS_LIGNE" AS "LigneCode",
    LP."Name" AS "LigneNom",
    LP."U_UNIT_TYPE" AS "UniteProduction",
    L."ItemCode",
    I."ItemName",
    I."U_GAS_FORMAT" AS "Format",
    I."U_GAS_PARFUM" AS "Parfum",
    H."U_GAS_EQUIPE" AS "Equipe",
    H."U_GAS_NOM_CHEF" AS "ChefEquipe",
    H."U_GAS_QUART" AS "Quart",
    H."U_GAS_DATE_DEB" AS "DateDebut",
    H."U_GAS_HEURE_DEB" AS "HeureDebut",
    H."U_GAS_DATE_FIN" AS "DateFin",
    H."U_GAS_HEURE_FIN" AS "HeureFin",
    L."Quantity" AS "QuantiteContenu",
    H."U_GAS_TOT_CONF_PK" AS "TotalConformePack",
    H."U_GAS_ECART_PK" AS "EcartConditionnementPack",
    H."U_GAS_TPS_OUV" AS "TempsOuvertureMin",
    H."U_GAS_TPS_ARR" AS "TempsArretTotalMin",
    H."U_GAS_TPS_UTILE" AS "TempsUtileMin",
    H."U_GAS_PERTE_VIT" AS "PerteOperatoireMin",
    H."U_GAS_TRS" AS "TRS_Pct",
    H."U_GAS_TRG" AS "TRG_Pct",
    H."U_GAS_DEBIT_BON" AS "DebitBonGlobal",
    IFNULL((
        SELECT SUM(INTF."U_DUREE_MIN")
        FROM "@GAS_SP_INTERF" INTF
        WHERE INTF."U_OIGN_ENTRY" = H."DocEntry"
          AND INTF."U_CATEGORIE" = 'MANQUE_MATIERE'
    ), 0) AS "TempsManqueMatiereMin",
    IFNULL((
        SELECT SUM(INTF."U_DUREE_MIN")
        FROM "@GAS_SP_INTERF" INTF
        WHERE INTF."U_OIGN_ENTRY" = H."DocEntry"
          AND INTF."U_CATEGORIE" IN ('PANNE', 'REGLAGE', 'CHANGEMENT', 'ATTENTE')
    ), 0) AS "PerteDisponibiliteMin"
FROM "OIGN" H
INNER JOIN "IGN1" L ON L."DocEntry" = H."DocEntry" AND L."LineNum" = 0
LEFT JOIN "OWOR" OF1 ON OF1."DocEntry" = L."BaseEntry" AND L."BaseType" = 202
LEFT JOIN "@GAS_LIGNE_PROD" LP ON LP."Code" = OF1."U_GAS_LIGNE"
LEFT JOIN "OITM" I ON I."ItemCode" = L."ItemCode"
WHERE L."BaseType" = 202;
