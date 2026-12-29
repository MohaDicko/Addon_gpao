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
            ValidateTrsCoherence(doc, result);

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
            else if (string.IsNullOrWhiteSpace(doc.Common.TeamLeaderName))
            {
                result.AddError(
                    "RG-BG-03",
                    "ChefEquipe",
                    $"Le code Chef Équipe « {doc.Common.TeamLeaderCode} » est inconnu dans le référentiel employés SAP (OHEM).");
            }

            if (!doc.Common.Shift.HasValue)
            {
                result.AddError("RG-SP-06", "Quart", "Le champ Quart est obligatoire.");
            }
            else
            {
                if (!visibility.AllowedShifts.Contains(doc.Common.Shift.Value))
                {
                    result.AddError(
                        "RG-SP-11",
                        "Quart",
                        $"Le quart '{doc.Common.Shift.Value}' n'est pas autorisé pour l'unité {visibility.UnitType}.");
                }
                else if (doc.Line != null && doc.Line.ShiftSchedules != null && doc.Line.ShiftSchedules.Count > 0 &&
                         (!doc.Common.StartTime.HasValue || !doc.Common.EndTime.HasValue))
                {
                    var sched = doc.Line.ShiftSchedules.FirstOrDefault(s => s.Shift == doc.Common.Shift.Value);
                    if (sched == null)
                    {
                        result.AddError(
                            "RG-BG-06",
                            "HeureDebut",
                            $"Les horaires du quart '{doc.Common.Shift.Value}' ne sont pas définis pour la ligne '{doc.Line.Code}'.");
                    }
                }

                if (doc.DuplicateShiftDetected)
                {
                    result.AddWarning(
                        "RG-BG-02",
                        "Quart",
                        "Une saisie existe déjà pour la même ligne, date, quart et OP. Confirmez-vous l'enregistrement ?");
                }
            }

            // Exception RG-SP-06 / RG-BG-16 : Blocage Produit (Pack) accepte 0 et demeure facultatif, mais ne peut pas être négatif ni dépasser Total Pack.
            if (doc.Common.BlockedProductPacks.HasValue && doc.Common.BlockedProductPacks.Value < 0m)
            {
                result.AddError("RG-SP-06", "BlocageProduitPack", "Le champ Blocage Produit (Pack) ne peut pas être négatif.");
            }
            if (doc.Line?.UnitType == ProductionUnitType.Bg &&
                doc.Common.BlockedProductPacks.HasValue &&
                doc.Bg.TotalPacks > 0 &&
                doc.Common.BlockedProductPacks.Value > doc.Bg.TotalPacks)
            {
                result.AddError(
                    "RG-BG-16",
                    "BlocageProduitPack",
                    $"Le Blocage Produit ({doc.Common.BlockedProductPacks.Value} packs) ne peut pas dépasser Total Pack ({doc.Bg.TotalPacks} packs).");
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

            var parms = doc.Parameters ?? new GpaoParameters();

            // RG-SP-01 / RG-BG-09 : Cadence opératoire <= Cadence nominale (paramétrable dans @GAS_PARAM)
            if (c.OperatingCadence.HasValue && line.NominalCadence > 0m && c.OperatingCadence.Value > line.NominalCadence)
            {
                const string msg = "La cadence opératoire ne peut pas dépasser la cadence nominale de la ligne.";
                if (parms.BlockCadenceOverNominal)
                    result.AddError("RG-SP-01", "CadenceOperatoire", msg);
                else
                    result.AddWarning("RG-BG-09", "CadenceOperatoire", msg);
            }

            // RG-SP-02 / RG-BG-10 & 11 : Moules et vannes plafonnés (paramétrable dans @GAS_PARAM)
            if (c.FunctionalMolds.HasValue && line.NominalMolds > 0 && c.FunctionalMolds.Value > line.NominalMolds)
            {
                string msg = $"Le nombre de moules fonctionnels ({c.FunctionalMolds.Value}) dépasse la capacité nominale de la ligne.";
                if (parms.BlockMoldsValvesOverNominal)
                    result.AddError("RG-SP-02", "NbMoulesFonctionnels", msg);
                else
                    result.AddWarning("RG-BG-10", "NbMoulesFonctionnels", msg);
            }

            if (c.FunctionalValves.HasValue && line.NominalValves > 0 && c.FunctionalValves.Value > line.NominalValves)
            {
                string msg = $"Le nombre de vannes fonctionnelles ({c.FunctionalValves.Value}) dépasse la capacité nominale de la ligne.";
                if (parms.BlockMoldsValvesOverNominal)
                    result.AddError("RG-SP-02", "NbVannesFonctionnelles", msg);
                else
                    result.AddWarning("RG-BG-11", "NbVannesFonctionnelles", msg);
            }

            // RG-SP-03 / RG-BG-12 : Préformes chargées (cumul des quarts <= OF, <= Nomenclature, >= Qté Contenu x nomenclature, + alerte taux de perte > BG_TOL_PREF_PCT)
            if (c.LoadedPreforms.HasValue)
            {
                decimal cumulativeLoaded = of.AlreadyLoadedPreformsOnOrder + c.LoadedPreforms.Value;
                if (of.PlannedPreformsQty > 0m && cumulativeLoaded > of.PlannedPreformsQty)
                {
                    result.AddError(
                        "RG-SP-03",
                        "PreformesChargees",
                        $"Les préformes chargées ({cumulativeLoaded}) dépassent la quantité prévue sur l'ordre de production ({of.PlannedPreformsQty}).");
                }

                if (of.BomPreformsForReceiptQty > 0m && c.LoadedPreforms.Value > of.BomPreformsForReceiptQty)
                {
                    result.AddError(
                        "RG-SP-03",
                        "PreformesChargees",
                        $"Les préformes chargées ({c.LoadedPreforms.Value}) dépassent la quantité autorisée par la nomenclature ({of.BomPreformsForReceiptQty}).");
                }

                if (parms.PreformLossTolerancePercent > 0m && c.LoadedPreforms.Value > 0m && c.FilledBottles.HasValue && c.FilledBottles.Value > 0m)
                {
                    decimal lossPct = (c.LoadedPreforms.Value - c.FilledBottles.Value) / c.LoadedPreforms.Value * 100m;
                    if (lossPct > parms.PreformLossTolerancePercent)
                    {
                        result.AddWarning(
                            "RG-BG-12",
                            "PreformesChargees",
                            $"Le taux de perte préformes ({lossPct:0.##}%) dépasse la tolérance configurée ({parms.PreformLossTolerancePercent:0.##}%).");
                    }
                }

                if (of.BasePreformsPerUnit > 0m && doc.ContentTabQuantity > 0m)
                {
                    decimal minRequired = doc.ContentTabQuantity * of.BasePreformsPerUnit;
                    if (c.LoadedPreforms.Value < minRequired)
                    {
                        result.AddError(
                            "RG-BG-12",
                            "PreformesChargees",
                            $"Les préformes chargées ({c.LoadedPreforms.Value}) sont inférieures au minimum requis par la nomenclature ({minRequired}).");
                    }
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
                        $"Le total conforme ({actualPacks} packs) dépasse le maximum possible avec les bouteilles soutirées ({maxTheoreticalPacks} packs).");
                }

                // RG-BG-18 : Alerte si Écart de conditionnement dépasse le seuil paramétrable
                decimal variance = Math.Abs(maxTheoreticalPacks - actualPacks);
                if (parms.BgPackagingVarianceAlertThreshold > 0m && variance > parms.BgPackagingVarianceAlertThreshold)
                {
                    result.AddWarning(
                        "RG-BG-18",
                        "EcartConditionnement",
                        $"L'écart de conditionnement ({maxTheoreticalPacks - actualPacks} packs) dépasse le seuil d'alerte ({parms.BgPackagingVarianceAlertThreshold} packs).");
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
            int packsPerPalette = ProductionCalculationService.ResolvePacksPerPalette(doc);
            bool isNonCarbonated = string.Equals(doc.Line?.RawLineType, "EAU", StringComparison.OrdinalIgnoreCase)
                || string.Equals(doc.Line?.RawLineType, "JUS", StringComparison.OrdinalIgnoreCase);

            // Identification (RG-BG-22 à 26) — N° de Lot (RG-BG-26) n'est pas exigé avant la fenêtre de gestion des lots SAP
            if (string.IsNullOrWhiteSpace(bg.ProductionCode))
                result.AddError("RG-BG-23", "BgCodeProduction", "Le champ « Code Production » est obligatoire.");
            if (string.IsNullOrWhiteSpace(bg.PreformType))
                result.AddError("RG-BG-22", "BgTypePreforme", "Le champ « Type de préforme » est obligatoire.");
            if (string.IsNullOrWhiteSpace(bg.CapType))
                result.AddError("RG-BG-24", "BgTypeBouchon", "Le champ « Type de bouchon » est obligatoire.");

            // Réalisation (RG-BG-31 à 35)
            RequireStrictlyPositive(bg.TotalPalettes, "BgTotalPalette", "Total Palette", result);
            RequireNonNegativeInt(bg.LoosePacks, "RG-BG-33", "BgPackVrac", "Pack vrac", result);
            if (packsPerPalette > 0 && bg.LoosePacks.HasValue && bg.LoosePacks.Value >= packsPerPalette)
            {
                result.AddWarning("RG-BG-33", "BgPackVrac", $"Le nombre de packs vrac ({bg.LoosePacks.Value}) atteint ou dépasse une palette complète ({packsPerPalette} packs).");
            }

            // RG-BG-34 : Total Pack - Blocage Produit == Quantité Contenu (bloquant si Nb packs/palette paramétré)
            if (packsPerPalette > 0)
            {
                decimal blocked = doc.Common.BlockedProductPacks ?? 0m;
                decimal expectedTotalPack = doc.ContentTabQuantity + blocked;
                if (bg.TotalPacks != expectedTotalPack)
                {
                    result.AddError(
                        "RG-BG-34",
                        "BgTotalPack",
                        $"Le total pack ({bg.TotalPacks}) doit être égal au total conforme plus les packs bloqués ({expectedTotalPack}).");
                }
            }

            // RG-BG-32, 35, 36, 37, 38 : Rebuts, échantillons labo et déchets acceptent 0 avec alerte à confirmer
            RequireNonNegativeIntWithZeroWarning(bg.ProductionScrapBottles, "RG-BG-32", "BgRebutProduction", "Rebut production (Btle)", result);
            RequireNonNegativeIntWithZeroWarning(bg.LabSampleBottles, "RG-BG-35", "BgEchantillonLabo", "Échantillon Labo (Btle)", result);
            RequireNonNegativeDecimalWithZeroWarning(bg.ScrapPreformsKg, "RG-BG-36", "BgDechetPreformes", "Déchet Préformes (Kg)", result);
            RequireNonNegativeDecimalWithZeroWarning(bg.ScrapCapsKg, "RG-BG-37", "BgDechetBouchons", "Déchet Bouchons (Kg)", result);
            RequireNonNegativeDecimalWithZeroWarning(bg.ScrapEmptyBottlesKg, "RG-BG-38", "BgDechetBouteillesVides", "Déchet Bouteilles vides (Kg)", result);

            // Consommation de matières premières (RG-BG-39 à 46)
            RequireStrictlyPositive(bg.ConsumedPreforms, "BgPreformeConso", "Préforme consommée (u)", result);
            if (bg.ConsumedPreforms.HasValue && doc.Common.LoadedPreforms.HasValue && bg.ConsumedPreforms.Value > doc.Common.LoadedPreforms.Value)
            {
                result.AddWarning("RG-BG-39", "BgPreformeConso", $"La préforme consommée ({bg.ConsumedPreforms.Value}) dépasse la préforme chargée ({doc.Common.LoadedPreforms.Value}).");
            }

            RequireStrictlyPositive(bg.ConsumedCaps, "BgBouchonConso", "Bouchon consommé (u)", result);
            RequireStrictlyPositive(bg.ConsumedLabels, "BgEtiquetteConso", "Étiquette consommée (u)", result);
            RequireStrictlyPositive(bg.FilledBeverageLiters, "BgBoissonSoutiree", "Boisson soutirée (L)", result);

            // RG-BG-43 : CO2 consommé > 0 pour BG, mais 0 accepté pour EAU et JUS
            if (isNonCarbonated)
            {
                RequireNonNegative(bg.ConsumedCo2Kg, "BgCo2Conso", "CO2 consommé (Kg)", result);
            }
            else
            {
                RequireStrictlyPositive(bg.ConsumedCo2Kg, "BgCo2Conso", "CO2 consommé (Kg)", result);
            }

            RequireStrictlyPositive(bg.ShrinkFilmKg, "BgFilmRetractable", "Film rétractable (Kg)", result);
            RequireStrictlyPositive(bg.StretchFilmKg, "BgFilmEtirable", "Film étirable (Kg)", result);
            RequireStrictlyPositive(bg.ConsumedGlueUnits, "BgColleConso", "Colle consommée (u)", result);

            // RG-BG-39 à 46 : Alertes d'écart de consommation matières premières par rapport à la nomenclature de l'OF
            var bom = doc.ProductionOrder?.BomBaseQtyByMaterial;
            if (bom != null && bom.Count > 0 && doc.ContentTabQuantity > 0m)
            {
                decimal tolPct = doc.Parameters?.BgMaterialTolerancePercent ?? 10m;
                WarnIfBelowBom(bg.ConsumedPreforms, "PREFORME", "RG-BG-39", "BgPreformeConso", "Préforme consommée", doc.ContentTabQuantity, bom, result);
                WarnIfBelowBom(bg.ConsumedCaps, "BOUCHON", "RG-BG-40", "BgBouchonConso", "Bouchon consommé", doc.ContentTabQuantity, bom, result);
                WarnIfBelowBom(bg.ConsumedLabels, "ETIQUETTE", "RG-BG-41", "BgEtiquetteConso", "Étiquette consommée", doc.ContentTabQuantity, bom, result);
                WarnIfBelowBom(bg.FilledBeverageLiters, "BOISSON", "RG-BG-42", "BgBoissonSoutiree", "Boisson soutirée", doc.ContentTabQuantity, bom, result);

                if (!isNonCarbonated)
                    WarnIfOutsideBomTolerance(bg.ConsumedCo2Kg, "CO2", "RG-BG-43", "BgCo2Conso", "CO2 consommé", doc.ContentTabQuantity, bom, tolPct, result);
                WarnIfOutsideBomTolerance(bg.ShrinkFilmKg, "FILM_RET", "RG-BG-44", "BgFilmRetractable", "Film rétractable", doc.ContentTabQuantity, bom, tolPct, result);
                WarnIfOutsideBomTolerance(bg.StretchFilmKg, "FILM_ETI", "RG-BG-45", "BgFilmEtirable", "Film étirable", doc.ContentTabQuantity, bom, tolPct, result);
                WarnIfOutsideBomTolerance(bg.ConsumedGlueUnits, "COLLE", "RG-BG-46", "BgColleConso", "Colle consommée", doc.ContentTabQuantity, bom, tolPct, result);
            }
        }

        private static void WarnIfBelowBom(
            decimal? actual,
            string bomKey,
            string ruleCode,
            string fieldName,
            string label,
            decimal contentQty,
            System.Collections.Generic.Dictionary<string, decimal> bom,
            ValidationResult result)
        {
            if (!actual.HasValue || !bom.TryGetValue(bomKey, out decimal baseQty) || baseQty <= 0m) return;
            decimal expected = Math.Round(contentQty * baseQty, 2);
            if (actual.Value < expected)
            {
                result.AddWarning(ruleCode, fieldName, $"{label} ({actual.Value}) est inférieure à la quantité nomenclature attendue ({expected}).");
            }
        }

        private static void WarnIfOutsideBomTolerance(
            decimal? actual,
            string bomKey,
            string ruleCode,
            string fieldName,
            string label,
            decimal contentQty,
            System.Collections.Generic.Dictionary<string, decimal> bom,
            decimal tolPct,
            ValidationResult result)
        {
            if (!actual.HasValue || !bom.TryGetValue(bomKey, out decimal baseQty) || baseQty <= 0m) return;
            decimal expected = Math.Round(contentQty * baseQty, 2);
            if (expected <= 0m) return;
            decimal diffPct = Math.Abs(actual.Value - expected) / expected * 100m;
            if (diffPct > tolPct)
            {
                result.AddWarning(ruleCode, fieldName, $"{label} ({actual.Value}) présente un écart de {diffPct:0.#} % par rapport à la nomenclature ({expected}, tolérance ±{tolPct:0.#} %).");
            }
        }

        private static void ValidateTrsCoherence(ProductionTrackingDocument doc, ValidationResult result)
        {
            if (doc.Line == null || doc.Line.NominalCadence <= 0m || !doc.Common.StartTime.HasValue || !doc.Common.EndTime.HasValue)
                return;

            var calc = new ProductionCalculationService();
            var trs = calc.CalculateTrsTrg(doc);

            if (trs.OperatingLossMin < 0m)
            {
                result.AddWarning(
                    "RG-BG-62",
                    "PerteOperatoire",
                    $"La perte opératoire calculée est négative ({trs.OperatingLossMin:0.##} min). Vérifiez la cadence ou les quantités.");
            }

            if (trs.PerformanceRate > 1m)
            {
                result.AddWarning(
                    "RG-BG-69",
                    "TauxPerformance",
                    $"Le taux de performance calculé dépasse 100 % ({trs.PerformanceRate * 100m:0.##} %). Vérifiez la cadence ou les arrêts.");
            }

            if (doc.Line.UnitType == ProductionUnitType.Bg &&
                doc.Common.FilledBottles.HasValue &&
                trs.ProducedQuantityUnits > doc.Common.FilledBottles.Value)
            {
                result.AddWarning(
                    "RG-BG-65",
                    "QuantiteProduite",
                    $"La quantité produite ({trs.ProducedQuantityUnits}) dépasse le nombre de bouteilles soutirées ({doc.Common.FilledBottles.Value}).");
            }
        }

        private void ValidateSiroperie(ProductionTrackingDocument doc, ValidationResult result)
        {
            var s = doc.Siroperie;
            if (string.IsNullOrWhiteSpace(s.TankNumber))
                result.AddError("RG-SI-09", "SiroperieTank", "Le N° de cuve est obligatoire.");
            if (string.IsNullOrWhiteSpace(s.SyrupBatchNumber))
                result.AddError("RG-SI-10", "SiroperieBatch", "Le N° de lot sirop est obligatoire.");

            if (s.SimpleSyrupBrix.HasValue && (s.SimpleSyrupBrix.Value < 0m || s.SimpleSyrupBrix.Value > 100m))
                result.AddError("RG-SI-23", "SiroperieBrixSimple", "Le Brix sirop simple doit être compris entre 0 et 100 °Bx.");
            if (s.FinishedSyrupPh.HasValue && (s.FinishedSyrupPh.Value < 0m || s.FinishedSyrupPh.Value > 14m))
                result.AddError("RG-SI-27", "SiroperiePh", "Le pH sirop fini doit être compris entre 0 et 14.");
            if (s.FinishedSyrupDensityKgPerL.HasValue && s.FinishedSyrupDensityKgPerL.Value <= 0m)
                result.AddError("RG-SI-28", "SiroperieDensite", "La densité du sirop fini doit être strictement supérieure à 0.");

            RequireStrictlyPositive(s.FinishedSyrupBrix, "SiroperieBrixFini", "Brix sirop fini (°Bx)", result);
            RequireStrictlyPositive(s.FinishedSyrupProducedVolumeL, "SiroperieVolFini", "Volume sirop fini produit (L)", result);
            RequireStrictlyPositive(s.TransferredVolumeL, "SiroperieVolTransfere", "Volume transféré (L)", result);
            RequireNonNegative(s.TankResidualVolumeL, "SiroperieVolResiduel", "Volume résiduel cuve (L)", result);
            RequireNonNegativeDecimalWithZeroWarning(s.LossesAndPurgesL, "RG-SI-34", "SiroperiePertes", "Pertes et purges (L)", result);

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
            if (doc.Interferences == null || doc.Interferences.Count == 0) return;

            bool hasShiftBounds = doc.Common.StartTime.HasValue && doc.Common.EndTime.HasValue;
            int shiftStartMin = hasShiftBounds ? (int)doc.Common.StartTime.Value.TotalMinutes : 0;
            int shiftEndMin = hasShiftBounds ? (int)doc.Common.EndTime.Value.TotalMinutes : 0;
            if (hasShiftBounds && shiftEndMin <= shiftStartMin) shiftEndMin += 1440;

            var intervals = new System.Collections.Generic.List<(int Line, int Start, int End)>();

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

                if (hasShiftBounds && row.DurationMinutes > 0m)
                {
                    int rStart = (int)row.StartTime.TotalMinutes;
                    int rEnd = (int)row.EndTime.TotalMinutes;
                    if (shiftEndMin > 1440 && rStart < shiftStartMin) rStart += 1440;
                    if (rEnd <= rStart) rEnd += 1440;

                    if (rStart < shiftStartMin || rEnd > shiftEndMin)
                    {
                        result.AddError(
                            "RG-BG-49",
                            $"Interference[{line}].ShiftBounds",
                            $"L'arrêt n° {line} ({row.StartTime:hh\\:mm}–{row.EndTime:hh\\:mm}) est hors des horaires du quart ({doc.Common.StartTime.Value:hh\\:mm}–{doc.Common.EndTime.Value:hh\\:mm}).");
                    }
                    else
                    {
                        foreach (var prev in intervals)
                        {
                            if (rStart < prev.End && prev.Start < rEnd)
                            {
                                result.AddError(
                                    "RG-BG-50",
                                    $"Interference[{line}].Overlap",
                                    $"L'arrêt n° {line} chevauche l'arrêt n° {prev.Line}.");
                            }
                        }
                        intervals.Add((line, rStart, rEnd));
                    }
                }
            }
        }

        private static void RequireNonNegativeInt(int? value, string ruleCode, string fieldName, string label, ValidationResult result)
        {
            if (!value.HasValue || value.Value < 0)
            {
                result.AddError(ruleCode, fieldName, $"Le champ « {label} » est obligatoire et ne peut pas être négatif.");
            }
        }

        private static void RequireNonNegativeIntWithZeroWarning(int? value, string ruleCode, string fieldName, string label, ValidationResult result)
        {
            if (!value.HasValue || value.Value < 0)
            {
                result.AddError(ruleCode, fieldName, $"Le champ « {label} » est obligatoire et ne peut pas être négatif.");
            }
            else if (value.Value == 0)
            {
                result.AddWarning(ruleCode, fieldName, $"Le champ « {label} » est à 0. Confirmez-vous cette valeur ?");
            }
        }

        private static void RequireNonNegativeDecimalWithZeroWarning(decimal? value, string ruleCode, string fieldName, string label, ValidationResult result)
        {
            if (!value.HasValue || value.Value < 0m)
            {
                result.AddError(ruleCode, fieldName, $"Le champ « {label} » est obligatoire et ne peut pas être négatif.");
            }
            else if (value.Value == 0m)
            {
                result.AddWarning(ruleCode, fieldName, $"Le champ « {label} » est à 0. Confirmez-vous cette valeur ?");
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

        /// <summary>
        /// Contrôle léger exécuté immédiatement à la sortie d'un champ (et_LOST_FOCUS) pour avertir
        /// l'opérateur sans bloquer la saisie ; le contrôle bloquant complet reste exécuté sur Créer.
        /// </summary>
        public ValidationError GetFieldExitWarning(ProductionTrackingDocument doc, string itemUid)
        {
            if (doc == null || string.IsNullOrEmpty(itemUid)) return null;
            var line = doc.Line ?? new ProductionLineRef();
            var of = doc.ProductionOrder ?? new ProductionOrderRef();
            var c = doc.Common ?? new CommonTrackingData();
            var parms = doc.Parameters ?? new GpaoParameters();

            switch (itemUid)
            {
                case "tBgCadO":
                    if (c.OperatingCadence.HasValue && line.NominalCadence > 0m && c.OperatingCadence.Value > line.NominalCadence)
                        return new ValidationError("RG-SP-01", "CadenceOperatoire", $"Cadence opératoire ({c.OperatingCadence.Value}) > cadence nominale de la ligne ({line.NominalCadence}).");
                    break;

                case "tBgMoulF":
                    if (c.FunctionalMolds.HasValue && line.NominalMolds > 0 && c.FunctionalMolds.Value > line.NominalMolds)
                        return new ValidationError("RG-SP-02", "NbMoulesFonctionnels", $"Nb moules fonctionnels ({c.FunctionalMolds.Value}) > capacité nominale de la ligne ({line.NominalMolds}).");
                    break;

                case "tBgVanF":
                    if (c.FunctionalValves.HasValue && line.NominalValves > 0 && c.FunctionalValves.Value > line.NominalValves)
                        return new ValidationError("RG-SP-02", "NbVannesFonctionnelles", $"Nb vannes fonctionnelles ({c.FunctionalValves.Value}) > capacité nominale de la ligne ({line.NominalValves}).");
                    break;

                case "tBgPrfCh":
                    if (c.LoadedPreforms.HasValue)
                    {
                        decimal cumul = of.AlreadyLoadedPreformsOnOrder + c.LoadedPreforms.Value;
                        if (of.PlannedPreformsQty > 0m && cumul > of.PlannedPreformsQty)
                            return new ValidationError("RG-SP-03", "PreformesChargees", $"Préformes chargées ({cumul}) > quantité prévue sur l'OF ({of.PlannedPreformsQty}).");
                        if (of.BomPreformsForReceiptQty > 0m && c.LoadedPreforms.Value > of.BomPreformsForReceiptQty)
                            return new ValidationError("RG-SP-03", "PreformesChargees", $"Préformes chargées ({c.LoadedPreforms.Value}) > plafond nomenclature ({of.BomPreformsForReceiptQty}).");
                        if (c.BlownPreforms.HasValue && c.BlownPreforms.Value > 0m && c.LoadedPreforms.Value <= c.BlownPreforms.Value)
                            return new ValidationError("RG-SP-04a", "PreformesChargees", $"Préformes chargées ({c.LoadedPreforms.Value}) doit être strictement supérieur à Préformes soufflées ({c.BlownPreforms.Value}).");
                    }
                    break;

                case "tBgPrfSf":
                    if (c.BlownPreforms.HasValue && c.BlownPreforms.Value > 0m)
                    {
                        if (c.LoadedPreforms.HasValue && c.LoadedPreforms.Value > 0m && c.BlownPreforms.Value >= c.LoadedPreforms.Value)
                            return new ValidationError("RG-SP-04a", "PreformesSoufflees", $"Préformes soufflées ({c.BlownPreforms.Value}) doit être inférieur à Préformes chargées ({c.LoadedPreforms.Value}).");
                        if (c.MeterConsumedPreforms.HasValue && c.MeterConsumedPreforms.Value > 0m && c.BlownPreforms.Value <= c.MeterConsumedPreforms.Value)
                            return new ValidationError("RG-SP-04c", "PreformesSoufflees", $"Préformes soufflées ({c.BlownPreforms.Value}) doit être supérieur à Préformes conso. compteur ({c.MeterConsumedPreforms.Value}).");
                    }
                    break;

                case "tBgPrfCn":
                    if (c.MeterConsumedPreforms.HasValue && c.MeterConsumedPreforms.Value > 0m)
                    {
                        if (c.BlownPreforms.HasValue && c.BlownPreforms.Value > 0m && c.MeterConsumedPreforms.Value >= c.BlownPreforms.Value)
                            return new ValidationError("RG-SP-04c", "PreformesConsoCompteur", $"Préformes conso. compteur ({c.MeterConsumedPreforms.Value}) doit être inférieur à Préformes soufflées ({c.BlownPreforms.Value}).");
                        if (c.FilledBottles.HasValue && c.FilledBottles.Value > 0m && c.MeterConsumedPreforms.Value <= c.FilledBottles.Value)
                            return new ValidationError("RG-SP-04d", "PreformesConsoCompteur", $"Préformes conso. compteur ({c.MeterConsumedPreforms.Value}) doit être supérieur à Bouteilles soutirées ({c.FilledBottles.Value}).");
                    }
                    break;

                case "tBgBtlS":
                    if (c.FilledBottles.HasValue && c.FilledBottles.Value > 0m)
                    {
                        if (c.MeterConsumedPreforms.HasValue && c.MeterConsumedPreforms.Value > 0m && c.FilledBottles.Value >= c.MeterConsumedPreforms.Value)
                            return new ValidationError("RG-SP-04d", "BouteillesSoutirees", $"Bouteilles soutirées ({c.FilledBottles.Value}) doit être inférieur à Préformes conso. compteur ({c.MeterConsumedPreforms.Value}).");
                        int bpp = ProductionCalculationService.ResolveBottlesPerPack(doc);
                        if (bpp > 0)
                        {
                            decimal maxPacks = Math.Floor(c.FilledBottles.Value / bpp);
                            if (doc.ContentTabQuantity > maxPacks)
                                return new ValidationError("RG-SP-05", "TotalConformeBoutDeLigne", $"Total conforme ({doc.ContentTabQuantity} packs) > maximum possible avec les bouteilles soutirées ({maxPacks} packs).");
                            decimal diff = Math.Abs(maxPacks - doc.ContentTabQuantity);
                            if (parms.BgPackagingVarianceAlertThreshold > 0m && diff > parms.BgPackagingVarianceAlertThreshold)
                                return new ValidationError("RG-BG-18", "EcartConditionnement", $"Écart de conditionnement ({maxPacks - doc.ContentTabQuantity} packs) > seuil d'alerte ({parms.BgPackagingVarianceAlertThreshold} packs).");
                        }
                    }
                    break;

                case "tBgBlcP":
                case "tBgPal":
                case "tBgVrac":
                    if (c.BlockedProductPacks.HasValue && c.BlockedProductPacks.Value < 0m)
                        return new ValidationError("RG-SP-06", "BlocageProduitPack", "Blocage Produit (Pack) ne peut pas être négatif.");
                    int ppp = ProductionCalculationService.ResolvePacksPerPalette(doc);
                    if (ppp > 0 && doc.Bg != null)
                    {
                        int totalPacks = ((doc.Bg.TotalPalettes ?? 0) * ppp) + (doc.Bg.LoosePacks ?? 0);
                        decimal expected = doc.ContentTabQuantity + (c.BlockedProductPacks ?? 0m);
                        if (totalPacks > 0 && totalPacks != expected)
                            return new ValidationError("RG-BG-34", "BgTotalPack", $"Total Pack ({totalPacks}) différent de Total Conforme + Blocage ({expected}).");
                    }
                    break;

                case "tCo2Fin":
                    if (doc.Co2 != null && doc.Co2.StartProductionQty.HasValue && doc.Co2.EndProductionQty.HasValue)
                    {
                        if (doc.Co2.EndProductionQty.Value <= doc.Co2.StartProductionQty.Value)
                            return new ValidationError("RG-SP-12", "Co2EndQty", "Quantité fin production CO₂ doit être supérieure à Quantité début.");
                        decimal prod = doc.Co2.EndProductionQty.Value - doc.Co2.StartProductionQty.Value;
                        if (doc.ContentTabQuantity > prod)
                            return new ValidationError("RG-SP-12", "Co2StoredQty", $"Quantité stockée ({doc.ContentTabQuantity}) > Quantité produite ({prod}).");
                    }
                    break;

                case "tPlCad":
                    if (doc.Plasturgie?.OperatingCadence.HasValue == true && line.NominalCadence > 0m && doc.Plasturgie.OperatingCadence.Value > line.NominalCadence)
                        return new ValidationError("RG-SP-13", "PlasturgieCadence", $"Cadence opératoire ({doc.Plasturgie.OperatingCadence.Value}) > cadence nominale ({line.NominalCadence}).");
                    break;

                case "tPlCptF":
                    if (doc.Plasturgie?.StartCounter.HasValue == true && doc.Plasturgie?.EndCounter.HasValue == true && doc.Plasturgie.EndCounter.Value <= doc.Plasturgie.StartCounter.Value)
                        return new ValidationError("RG-SP-13", "PlasturgieEndCounter", "Le compteur fin doit être strictement supérieur au compteur début.");
                    break;

                case "tSiVolT":
                    if (doc.Siroperie?.TransferredVolumeL.HasValue == true && doc.Siroperie?.FinishedSyrupProducedVolumeL.HasValue == true &&
                        doc.Siroperie.TransferredVolumeL.Value > doc.Siroperie.FinishedSyrupProducedVolumeL.Value)
                        return new ValidationError("RG-SP-16", "SiroperieVolTransfere", $"Volume transféré ({doc.Siroperie.TransferredVolumeL.Value} L) > volume sirop fini ({doc.Siroperie.FinishedSyrupProducedVolumeL.Value} L).");
                    break;

                case "tSiBrxF":
                    if (doc.Siroperie?.FinishedSyrupBrix.HasValue == true && doc.Item != null)
                    {
                        if ((doc.Item.TargetBrixMin.HasValue && doc.Siroperie.FinishedSyrupBrix.Value < doc.Item.TargetBrixMin.Value) ||
                            (doc.Item.TargetBrixMax.HasValue && doc.Siroperie.FinishedSyrupBrix.Value > doc.Item.TargetBrixMax.Value))
                            return new ValidationError("RG-SI-25", "SiroperieBrixFini", $"Brix sirop fini ({doc.Siroperie.FinishedSyrupBrix.Value} °Bx) hors plage cible.");
                    }
                    break;
            }

            return null;
        }
    }
}
