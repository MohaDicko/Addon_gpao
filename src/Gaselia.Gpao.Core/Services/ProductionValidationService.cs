using System;
using System.Linq;
using Gaselia.Gpao.Core.Models;

namespace Gaselia.Gpao.Core.Services
{
    /// <summary>
    /// Implémente l'ensemble des contrôles de cohérence bloquants :
    /// RG-SP-01 à RG-SP-06, RG-SP-11, RG-SP-12/13 (CO2), RG-SP-13/14 (Plasturgie),
    /// RG-SP-15 (BG), RG-SP-16 (Siroperie), RG-SP-17 (Interférences) et grille des quarts (Slide 7).
    /// </summary>
    public class ProductionValidationService
    {
        private readonly TabVisibilityService _visibilityService;

        public ProductionValidationService(TabVisibilityService visibilityService = null)
        {
            _visibilityService = visibilityService ?? new TabVisibilityService();
        }

        public ValidationResult Validate(ProductionTrackingDocument doc)
        {
            var result = new ValidationResult();
            if (doc == null)
            {
                result.AddError("RG-SP-00", "Document", "Le document de suivi production est null.");
                return result;
            }

            var unitType = doc.Line?.UnitType ?? ProductionUnitType.Conditionnement;
            if (unitType == ProductionUnitType.Aucune)
            {
                return result;
            }
            var visibility = _visibilityService.ResolveForUnit(unitType);

            ValidateCommonHeader(doc, visibility, result);

            if (visibility.EnableBottlingFlowControls)
            {
                ValidateBottlingFlowRules(doc, result);
            }

            switch (unitType)
            {
                case ProductionUnitType.Co2:
                    ValidateCo2(doc, result);
                    break;
                case ProductionUnitType.Plasturgie:
                    ValidatePlasturgie(doc, result);
                    break;
                case ProductionUnitType.Bg:
                    ValidateBg(doc, result);
                    break;
                case ProductionUnitType.Siroperie:
                    ValidateSiroperie(doc, result);
                    break;
            }

            ValidateInterferences(doc, result);

            return result;
        }

        private void ValidateCommonHeader(
            ProductionTrackingDocument doc,
            TabVisibilityConfig visibility,
            ValidationResult result)
        {
            if (string.IsNullOrWhiteSpace(doc.Common.Team))
            {
                result.AddError("RG-SP-06", "Equipe", "Le champ Équipe est obligatoire.");
            }

            if (string.IsNullOrWhiteSpace(doc.Common.TeamLeaderCode))
            {
                result.AddError("RG-SP-06", "ChefEquipe", "Le champ Chef Équipe est obligatoire.");
            }

            if (!doc.Common.Shift.HasValue)
            {
                result.AddError("RG-SP-06", "Quart", "Le champ Quart est obligatoire.");
            }
            else if (!visibility.AllowedShifts.Contains(doc.Common.Shift.Value))
            {
                result.AddError(
                    "RG-SP-11",
                    "Quart",
                    $"Le quart '{doc.Common.Shift.Value}' n'est pas autorisé pour l'unité {visibility.UnitType}.");
            }

            // Exception RG-SP-06 : Blocage Produit (Pack) accepte 0 et demeure facultatif, mais ne peut pas être négatif.
            if (doc.Common.BlockedProductPacks.HasValue && doc.Common.BlockedProductPacks.Value < 0m)
            {
                result.AddError("RG-SP-06", "BlocageProduitPack", "Le champ Blocage Produit (Pack) ne peut pas être négatif.");
            }
        }

        private void ValidateBottlingFlowRules(ProductionTrackingDocument doc, ValidationResult result)
        {
            var c = doc.Common;
            var line = doc.Line;
            var of = doc.ProductionOrder;

            // RG-SP-06 : Saisie obligatoire et valeurs strictement > 0
            RequireStrictlyPositive(c.OperatingCadence, "CadenceOperatoire", "Cadence opératoire", result);
            RequireStrictlyPositive(c.FunctionalMolds, "NbMoulesFonctionnels", "Nb Moule Fonctionnel", result);
            RequireStrictlyPositive(c.FunctionalValves, "NbVannesFonctionnelles", "Nb Vanne Fonctionnelle", result);
            RequireStrictlyPositive(c.LoadedPreforms, "PreformesChargees", "Préforme chargée", result);
            RequireStrictlyPositive(c.BlownPreforms, "PreformesSoufflees", "Préforme soufflée", result);
            RequireStrictlyPositive(c.MeterConsumedPreforms, "PreformesConsoCompteur", "Préforme conso. compteur", result);
            RequireStrictlyPositive(c.FilledBottles, "BouteillesSoutirees", "Bouteille soutirée", result);

            // RG-SP-01 : Cadence opératoire <= Cadence nominale (ligne)
            if (c.OperatingCadence.HasValue && line.NominalCadence > 0m && c.OperatingCadence.Value > line.NominalCadence)
            {
                result.AddError(
                    "RG-SP-01",
                    "CadenceOperatoire",
                    "La cadence opératoire ne peut pas dépasser la cadence nominale de la ligne.");
            }

            // RG-SP-02 : Moules et vannes plafonnés
            if (c.FunctionalMolds.HasValue && line.NominalMolds > 0 && c.FunctionalMolds.Value > line.NominalMolds)
            {
                result.AddError(
                    "RG-SP-02",
                    "NbMoulesFonctionnels",
                    $"Le nombre de moules fonctionnels ({c.FunctionalMolds.Value}) dépasse la capacité nominale de la ligne.");
            }

            if (c.FunctionalValves.HasValue && line.NominalValves > 0 && c.FunctionalValves.Value > line.NominalValves)
            {
                result.AddError(
                    "RG-SP-02",
                    "NbVannesFonctionnelles",
                    $"Le nombre de vannes fonctionnelles ({c.FunctionalValves.Value}) dépasse la capacité nominale de la ligne.");
            }

            // RG-SP-03 : Préformes chargées <= Préformes planifiées (OF) & Quantité selon nomenclature
            if (c.LoadedPreforms.HasValue)
            {
                if (of.PlannedPreformsQty > 0m && c.LoadedPreforms.Value > of.PlannedPreformsQty)
                {
                    result.AddError(
                        "RG-SP-03",
                        "PreformesChargees",
                        $"Les préformes chargées ({c.LoadedPreforms.Value}) dépassent la quantité planifiée sur l'OF ({of.PlannedPreformsQty}).");
                }

                if (of.BomPreformsForReceiptQty > 0m && c.LoadedPreforms.Value > of.BomPreformsForReceiptQty)
                {
                    result.AddError(
                        "RG-SP-03",
                        "PreformesChargees",
                        $"Les préformes chargées ({c.LoadedPreforms.Value}) dépassent la quantité autorisée par la nomenclature ({of.BomPreformsForReceiptQty}).");
                }
            }

            // RG-SP-04 : Chaîne de consommation décroissante
            // RG-SP-04a : Préformes chargées > Préformes soufflées
            if (c.LoadedPreforms.HasValue && c.BlownPreforms.HasValue && c.LoadedPreforms.Value <= c.BlownPreforms.Value)
            {
                result.AddError(
                    "RG-SP-04a",
                    "PreformesChargees",
                    $"Incohérence RG-SP-04a : Préformes chargées ({c.LoadedPreforms.Value}) doit être strictement supérieur à Préformes soufflées ({c.BlownPreforms.Value}).");
            }

            // RG-SP-04b : Préformes chargées > Préformes conso. Compteur
            if (c.LoadedPreforms.HasValue && c.MeterConsumedPreforms.HasValue && c.LoadedPreforms.Value <= c.MeterConsumedPreforms.Value)
            {
                result.AddError(
                    "RG-SP-04b",
                    "PreformesChargees",
                    $"Incohérence RG-SP-04b : Préformes chargées ({c.LoadedPreforms.Value}) doit être strictement supérieur à Préformes conso. compteur ({c.MeterConsumedPreforms.Value}).");
            }

            // RG-SP-04c : Préformes soufflées > Préformes conso. Compteur
            if (c.BlownPreforms.HasValue && c.MeterConsumedPreforms.HasValue && c.BlownPreforms.Value <= c.MeterConsumedPreforms.Value)
            {
                result.AddError(
                    "RG-SP-04c",
                    "PreformesSoufflees",
                    $"Incohérence RG-SP-04c : Préformes soufflées ({c.BlownPreforms.Value}) doit être strictement supérieur à Préformes conso. compteur ({c.MeterConsumedPreforms.Value}).");
            }

            // RG-SP-04d : Préformes conso. Compteur > Bouteilles soutirées
            if (c.MeterConsumedPreforms.HasValue && c.FilledBottles.HasValue && c.MeterConsumedPreforms.Value <= c.FilledBottles.Value)
            {
                result.AddError(
                    "RG-SP-04d",
                    "PreformesConsoCompteur",
                    $"Incohérence RG-SP-04d : Préformes conso. compteur ({c.MeterConsumedPreforms.Value}) doit être strictement supérieur à Bouteilles soutirées ({c.FilledBottles.Value}).");
            }

            // RG-SP-05 : Total conforme bout de ligne (pack) <= floor(Bouteilles soutirées / Nb bouteilles par pack)
            int bottlesPerPack = ProductionCalculationService.ResolveBottlesPerPack(doc);
            if (bottlesPerPack <= 0)
            {
                result.AddError(
                    "RG-SP-05",
                    "NbBouteillesParPack",
                    "Le nombre de bouteilles par pack est introuvable sur la fiche article (Conditionnement). Impossible de vérifier le plafond du total conforme.");
            }
            else if (c.FilledBottles.HasValue)
            {
                decimal maxTheoreticalPacks = Math.Floor(c.FilledBottles.Value / bottlesPerPack);
                decimal actualPacks = c.TotalConformEndOfLinePacks > 0m ? c.TotalConformEndOfLinePacks : doc.ContentTabQuantity;
                if (actualPacks <= 0m)
                {
                    result.AddError(
                        "RG-SP-06",
                        "TotalConformeBoutDeLigne",
                        "La quantité déclarée dans l'onglet Contenu (Total conforme bout de ligne) doit être strictement supérieure à zéro.");
                }
                else if (actualPacks > maxTheoreticalPacks)
                {
                    result.AddError(
                        "RG-SP-05",
                        "TotalConformeBoutDeLigne",
                        $"Le total conforme bout de ligne ({actualPacks} packs) dépasse le potentiel théorique ({maxTheoreticalPacks} packs).");
                }
            }
        }

        private void ValidateCo2(ProductionTrackingDocument doc, ValidationResult result)
        {
            var co2 = doc.Co2;
            RequireStrictlyPositive(co2.StartProductionQty, "Co2StartQty", "Quantité début production", result);
            RequireStrictlyPositive(co2.EndProductionQty, "Co2EndQty", "Quantité fin production", result);

            if (co2.StartProductionQty.HasValue && co2.EndProductionQty.HasValue)
            {
                if (co2.StartProductionQty.Value >= co2.EndProductionQty.Value)
                {
                    result.AddError(
                        "RG-SP-12",
                        "Co2EndQty",
                        "La quantité fin production doit être strictement supérieure à la quantité début production.");
                }
                else
                {
                    decimal produced = co2.EndProductionQty.Value - co2.StartProductionQty.Value;
                    decimal stored = co2.StoredQty > 0m ? co2.StoredQty : doc.ContentTabQuantity;
                    if (stored > produced)
                    {
                        result.AddError(
                            "RG-SP-12",
                            "Co2StoredQty",
                            $"La quantité stockée ({stored}) ne peut pas dépasser la quantité produite ({produced}).");
                    }
                }
            }
        }

        private void ValidatePlasturgie(ProductionTrackingDocument doc, ValidationResult result)
        {
            var pl = doc.Plasturgie;

            if (!pl.ProductType.HasValue)
                result.AddError("RG-SP-06", "PlasturgieType", "Le champ Type (Bouchon / Préforme) est obligatoire.");
            if (string.IsNullOrWhiteSpace(pl.Color))
                result.AddError("RG-SP-06", "PlasturgieColor", "Le champ Couleur est obligatoire.");
            if (string.IsNullOrWhiteSpace(pl.Grammage))
                result.AddError("RG-SP-06", "PlasturgieGrammage", "Le champ Grammage est obligatoire.");
            if (string.IsNullOrWhiteSpace(pl.MaterialBatchNumber))
                result.AddError("RG-SP-06", "PlasturgieBatch", "Le champ Numéro de lot matière est obligatoire.");
            if (!pl.Storage.HasValue)
                result.AddError("RG-SP-06", "PlasturgieStorage", "Le champ Stockage est obligatoire.");

            RequireStrictlyPositive(pl.QtyPerStorageUnit, "PlasturgieQtyPerUnit", "Quantité par unité de stockage", result);
            RequireStrictlyPositive(pl.FirstStorageUnitNumber, "PlasturgieFirstNum", "N° 1ère unité de stockage", result);
            RequireStrictlyPositive(pl.LastStorageUnitNumber, "PlasturgieLastNum", "N° dernière unité de stockage", result);
            RequireStrictlyPositive(pl.OperatingCadence, "PlasturgieCadence", "Cadence opératoire", result);
            RequireStrictlyPositive(pl.StartCounter, "PlasturgieStartCounter", "Compteur début", result);
            RequireStrictlyPositive(pl.EndCounter, "PlasturgieEndCounter", "Compteur fin", result);

            // Pertes matière en Kg (RG-SP-06 + section 5.4)
            RequireStrictlyPositive(pl.MaterialPurgeKg, "PlasturgiePurgeKg", "Purge matière (Kg)", result);
            RequireStrictlyPositive(pl.ScrapKg, "PlasturgieScrapKg", "Déchet (Kg)", result);
            RequireStrictlyPositive(pl.SortedProductKg, "PlasturgieSortedKg", "Produit trié (Kg)", result);
            RequireStrictlyPositive(pl.SiloQtyKg, "PlasturgieSiloKg", "Quantité silo (Kg)", result);

            if (pl.FirstStorageUnitNumber.HasValue && pl.LastStorageUnitNumber.HasValue &&
                pl.LastStorageUnitNumber.Value < pl.FirstStorageUnitNumber.Value)
            {
                result.AddError(
                    "RG-SP-13",
                    "PlasturgieLastNum",
                    "Le N° dernier carton/caisse/big bag doit être supérieur ou égal au N° 1er.");
            }

            if (pl.OperatingCadence.HasValue && doc.Line.NominalCadence > 0m &&
                pl.OperatingCadence.Value > doc.Line.NominalCadence)
            {
                result.AddError(
                    "RG-SP-01",
                    "PlasturgieCadence",
                    "La cadence opératoire ne peut pas dépasser la cadence nominale de la ligne.");
            }

            if (pl.StartCounter.HasValue && pl.EndCounter.HasValue && pl.EndCounter.Value <= pl.StartCounter.Value)
            {
                result.AddError(
                    "RG-SP-13",
                    "PlasturgieEndCounter",
                    "Le compteur fin doit être strictement supérieur au compteur début.");
            }
        }

        private void ValidateBg(ProductionTrackingDocument doc, ValidationResult result)
        {
            var bg = doc.Bg;

            // RG-SP-06 : Tous les champs de saisie de l'onglet BG doivent être remplis et > 0 (sauf Blocage Produit)
            if (string.IsNullOrWhiteSpace(bg.ProductionCode))
                result.AddError("RG-SP-06", "BgCodeProduction", "Le champ « Code Production » est obligatoire.");
            if (string.IsNullOrWhiteSpace(bg.PreformType))
                result.AddError("RG-SP-06", "BgTypePreforme", "Le champ « Type de préforme » est obligatoire.");
            if (string.IsNullOrWhiteSpace(bg.CapType))
                result.AddError("RG-SP-06", "BgTypeBouchon", "Le champ « Type de bouchon » est obligatoire.");
            if (string.IsNullOrWhiteSpace(bg.BatchNumber))
                result.AddError("RG-SP-06", "BgNumLot", "Le champ « N° de Lot » est obligatoire.");

            RequireStrictlyPositive(bg.TotalPalettes, "BgTotalPalette", "Total Palette", result);
            RequireStrictlyPositive(bg.LoosePacks, "BgPackVrac", "Pack vrac", result);
            RequireStrictlyPositive(bg.LabSampleBottles, "BgEchantillonLabo", "Échantillon Labo (Btle)", result);
            RequireStrictlyPositive(bg.ProductionScrapBottles, "BgRebutProduction", "Rebut production (Btle)", result);

            RequireStrictlyPositive(bg.ConsumedPreforms, "BgPreformeConso", "Préforme consommée (u)", result);
            RequireStrictlyPositive(bg.ConsumedCaps, "BgBouchonConso", "Bouchon consommé (u)", result);
            RequireStrictlyPositive(bg.ConsumedLabels, "BgEtiquetteConso", "Étiquette consommée (u)", result);
            RequireStrictlyPositive(bg.FilledBeverageLiters, "BgBoissonSoutiree", "Boisson soutirée (L)", result);
            RequireStrictlyPositive(bg.ConsumedCo2Kg, "BgCo2Conso", "CO2 consommé (Kg)", result);
            RequireStrictlyPositive(bg.ShrinkFilmKg, "BgFilmRetractable", "Film rétractable (Kg)", result);
            RequireStrictlyPositive(bg.StretchFilmKg, "BgFilmEtirable", "Film étirable (Kg)", result);
            RequireStrictlyPositive(bg.ConsumedGlueUnits, "BgColleConso", "Colle consommée (u)", result);

            RequireStrictlyPositive(bg.ScrapPreformsKg, "BgDechetPreformes", "Déchet Préformes (Kg)", result);
            RequireStrictlyPositive(bg.ScrapCapsKg, "BgDechetBouchons", "Déchet Bouchons (Kg)", result);
            RequireStrictlyPositive(bg.ScrapEmptyBottlesKg, "BgDechetBouteillesVides", "Déchet Bouteilles vides (Kg)", result);
        }

        private void ValidateSiroperie(ProductionTrackingDocument doc, ValidationResult result)
        {
            var s = doc.Siroperie;
            if (string.IsNullOrWhiteSpace(s.TankNumber))
                result.AddError("RG-SP-06", "SiroperieTank", "Le N° de cuve est obligatoire.");
            if (string.IsNullOrWhiteSpace(s.SyrupBatchNumber))
                result.AddError("RG-SP-06", "SiroperieBatch", "Le N° de lot sirop est obligatoire.");
            if (!s.SyrupType.HasValue)
                result.AddError("RG-SP-06", "SiroperieType", "Le Type de sirop est obligatoire.");

            RequireStrictlyPositive(s.FinishedSyrupBrix, "SiroperieBrixFini", "Brix sirop fini (°Bx)", result);
            RequireStrictlyPositive(s.FinishedSyrupProducedVolumeL, "SiroperieVolFini", "Volume sirop fini produit (L)", result);
            RequireStrictlyPositive(s.TransferredVolumeL, "SiroperieVolTransfere", "Volume transféré (L)", result);
            RequireNonNegative(s.TankResidualVolumeL, "SiroperieVolResiduel", "Volume résiduel cuve (L)", result);
            RequireNonNegative(s.LossesAndPurgesL, "SiroperiePertes", "Pertes et purges (L)", result);

            // RG-SI-23/25 : Les écarts au référentiel recette demandent confirmation.
            if (s.FinishedSyrupBrix.HasValue && doc.Item != null)
            {
                if (doc.Item.TargetBrixMin.HasValue && s.FinishedSyrupBrix.Value < doc.Item.TargetBrixMin.Value)
                {
                    result.AddWarning(
                        "RG-SI-25",
                        "SiroperieBrixFini",
                        $"Le Brix sirop fini ({s.FinishedSyrupBrix.Value} °Bx) est inférieur à la tolérance minimale ({doc.Item.TargetBrixMin.Value} °Bx).");
                }
                if (doc.Item.TargetBrixMax.HasValue && s.FinishedSyrupBrix.Value > doc.Item.TargetBrixMax.Value)
                {
                    result.AddWarning(
                        "RG-SI-25",
                        "SiroperieBrixFini",
                        $"Le Brix sirop fini ({s.FinishedSyrupBrix.Value} °Bx) dépasse la tolérance maximale ({doc.Item.TargetBrixMax.Value} °Bx).");
                }
            }

            if (s.SimpleSyrupBrix.HasValue && s.FinishedSyrupBrix.HasValue &&
                s.FinishedSyrupBrix.Value > s.SimpleSyrupBrix.Value)
            {
                result.AddWarning(
                    "RG-SI-25",
                    "SiroperieBrixFini",
                    "Le Brix sirop fini dépasse le Brix du sirop simple.");
            }

            // RG-SP-16 : Volume transféré <= Volume sirop fini produit
            if (s.TransferredVolumeL.HasValue && s.FinishedSyrupProducedVolumeL.HasValue &&
                s.TransferredVolumeL.Value > s.FinishedSyrupProducedVolumeL.Value)
            {
                result.AddError(
                    "RG-SP-16",
                    "SiroperieVolTransfere",
                    $"Le volume transféré ({s.TransferredVolumeL.Value} L) ne peut pas dépasser le volume de sirop fini produit ({s.FinishedSyrupProducedVolumeL.Value} L).");
            }

            if (s.TransferredVolumeL.HasValue &&
                s.TankResidualVolumeL.HasValue &&
                s.FinishedSyrupProducedVolumeL.HasValue &&
                s.TankResidualVolumeL.Value > s.FinishedSyrupProducedVolumeL.Value - s.TransferredVolumeL.Value)
            {
                result.AddError(
                    "RG-SI-32",
                    "SiroperieVolResiduel",
                    "Le volume résiduel cuve ne peut pas dépasser le volume sirop fini moins le volume transféré.");
            }

            if (s.FinishedSyrupProducedVolumeL.HasValue &&
                s.TransferredVolumeL.HasValue &&
                s.TankResidualVolumeL.HasValue &&
                s.LossesAndPurgesL.HasValue &&
                s.FinishedSyrupProducedVolumeL.Value !=
                    s.TransferredVolumeL.Value + s.TankResidualVolumeL.Value + s.LossesAndPurgesL.Value)
            {
                result.AddWarning(
                    "RG-SI-33",
                    "SiroperieVolFini",
                    "Le volume sirop fini doit être égal au volume transféré + volume résiduel cuve + pertes et purges.");
            }
        }

        private void ValidateInterferences(ProductionTrackingDocument doc, ValidationResult result)
        {
            if (doc.Interferences == null) return;

            for (int i = 0; i < doc.Interferences.Count; i++)
            {
                var row = doc.Interferences[i];
                int line = row.LineNum > 0 ? row.LineNum : i + 1;

                if (string.IsNullOrWhiteSpace(row.Machine))
                {
                    result.AddError("RG-SP-17", $"Interference[{line}].Machine", $"Interférence ligne {line} : la machine est obligatoire.");
                }

                if (row.DurationMinutes <= 0m)
                {
                    result.AddError("RG-SP-17", $"Interference[{line}].Duration", $"Interférence ligne {line} : la durée doit être strictement supérieure à 0.");
                }

                if (string.IsNullOrWhiteSpace(row.Label))
                {
                    result.AddError("RG-SP-17", $"Interference[{line}].Label", $"Interférence ligne {line} : le libellé est obligatoire.");
                }
            }
        }

        private static void RequireStrictlyPositive(decimal? value, string fieldName, string label, ValidationResult result)
        {
            if (!value.HasValue || value.Value <= 0m)
            {
                result.AddError("RG-SP-06", fieldName, $"Le champ « {label} » est obligatoire et doit être strictement supérieur à zéro.");
            }
        }

        private static void RequireStrictlyPositive(int? value, string fieldName, string label, ValidationResult result)
        {
            if (!value.HasValue || value.Value <= 0)
            {
                result.AddError("RG-SP-06", fieldName, $"Le champ « {label} » est obligatoire et doit être strictement supérieur à zéro.");
            }
        }

        private static void RequireNonNegative(decimal? value, string fieldName, string label, ValidationResult result)
        {
            if (!value.HasValue || value.Value < 0m)
            {
                result.AddError("RG-SI-32", fieldName, $"Le champ « {label} » est obligatoire et ne peut pas être négatif.");
            }
        }
    }
}
