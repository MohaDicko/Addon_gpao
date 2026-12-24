using System;
using System.Globalization;
using System.Linq;
using Gaselia.Gpao.Core.Models;

namespace Gaselia.Gpao.Core.Services
{
    /// <summary>
    /// Implémente tous les champs calculés et automatismes :
    /// RG-SP-07, RG-SP-08, RG-SP-09, RG-SP-12/13 (CO2), RG-SP-13/14 (Plasturgie),
    /// RG-SP-15 (BG), RG-SP-16 (Siroperie), RG-SP-17/18 (Interférences, TRS, TRG, Débit bon).
    /// </summary>
    public class ProductionCalculationService
    {
        /// <summary>
        /// Recalcule l'ensemble des champs automatiques du document en place et retourne le bilan TRS/TRG.
        /// </summary>
        public TrsTrgResult RecalculateAll(
            ProductionTrackingDocument doc,
            bool includeLabSampleInQualityLoss = true)
        {
            if (doc == null) throw new ArgumentNullException(nameof(doc));

            // RG-SP-09 : Dates et heures de quart
            doc.Common.StartDate = doc.DocumentDate.Date;
            doc.Common.EndDate = doc.DocumentDate.Date;
            if (doc.Common.Shift.HasValue)
            {
                var period = CalculateShiftPeriod(doc.DocumentDate, doc.Line, doc.Common.Shift.Value);
                if (period != null)
                {
                    doc.Common.StartDate = period.StartDate;
                    doc.Common.StartTime = period.StartTime;
                    doc.Common.EndDate = period.EndDate;
                    doc.Common.EndTime = period.EndTime;
                }
                else
                {
                    doc.Common.StartTime = null;
                    doc.Common.EndTime = null;
                }
            }
            else
            {
                doc.Common.StartTime = null;
                doc.Common.EndTime = null;
            }

            // RG-SP-07 : Total conforme bout de ligne (Pack) = Quantité onglet Contenu
            doc.Common.TotalConformEndOfLinePacks = doc.ContentTabQuantity;

            // RG-SP-08 : Écart de conditionnement (Pack)
            int bottlesPerPack = ResolveBottlesPerPack(doc);
            if (doc.Common.FilledBottles.HasValue && bottlesPerPack > 0)
            {
                doc.Common.PackagingVariancePacks = CalculatePackagingVariance(
                    doc.Common.FilledBottles.Value,
                    bottlesPerPack,
                    doc.ContentTabQuantity);
            }
            else
            {
                doc.Common.PackagingVariancePacks = 0m;
            }

            // Recalculs spécifiques par unité
            switch (doc.Line.UnitType)
            {
                case ProductionUnitType.Co2:
                    RecalculateCo2(doc);
                    break;
                case ProductionUnitType.Plasturgie:
                    RecalculatePlasturgie(doc);
                    break;
                case ProductionUnitType.Bg:
                    RecalculateBg(doc);
                    break;
                case ProductionUnitType.Siroperie:
                    RecalculateSiroperie(doc);
                    break;
            }

            // RG-SP-18 : Calcul TRS / TRG / Débit bon
            return CalculateTrsTrg(doc, includeLabSampleInQualityLoss);
        }

        /// <summary>
        /// RG-SP-08 : Écart de conditionnement = (Bouteilles soutirées / Nb bouteilles par pack) - Quantité (Contenu).
        /// Utilise l'arrondi à l'entier inférieur cohérent avec RG-SP-05, signe conservé.
        /// </summary>
        public decimal CalculatePackagingVariance(decimal filledBottles, int bottlesPerPack, decimal contentTabPacks)
        {
            if (bottlesPerPack <= 0) return 0m;
            decimal theoreticalPacks = Math.Floor(filledBottles / bottlesPerPack);
            return theoreticalPacks - contentTabPacks;
        }

        /// <summary>
        /// RG-SP-09 : Alimentation automatique des dates et heures de quart.
        /// Incrémente la date de fin de +1 jour si l'heure de fin est antérieure à l'heure de début (quart de nuit).
        /// </summary>
        public ShiftPeriodResult CalculateShiftPeriod(DateTime documentDate, ProductionLineRef line, ShiftType shift)
        {
            var schedule = line?.ShiftSchedules?.FirstOrDefault(s => s.Shift == shift);
            if (schedule == null) return null;

            DateTime startDate = documentDate.Date;
            bool crossesMidnight = schedule.EndTime < schedule.StartTime;
            DateTime endDate = crossesMidnight ? startDate.AddDays(1) : startDate;

            return new ShiftPeriodResult
            {
                StartDate = startDate,
                StartTime = schedule.StartTime,
                EndDate = endDate,
                EndTime = schedule.EndTime,
                CrossesMidnight = crossesMidnight
            };
        }

        /// <summary>
        /// RG-SP-12 / RG-SP-13 : Calculs de l'onglet CO2.
        /// </summary>
        public void RecalculateCo2(ProductionTrackingDocument doc)
        {
            if (doc.Co2.StartProductionQty.HasValue && doc.Co2.EndProductionQty.HasValue)
            {
                doc.Co2.ProducedQty = doc.Co2.EndProductionQty.Value - doc.Co2.StartProductionQty.Value;
            }
            doc.Co2.StoredQty = doc.ContentTabQuantity;
        }

        /// <summary>
        /// RG-SP-13 / RG-SP-14 : Calculs de l'onglet Plasturgie.
        /// </summary>
        public void RecalculatePlasturgie(ProductionTrackingDocument doc)
        {
            if (doc.Plasturgie.FirstStorageUnitNumber.HasValue && doc.Plasturgie.LastStorageUnitNumber.HasValue)
            {
                doc.Plasturgie.StorageUnitCount = doc.Plasturgie.LastStorageUnitNumber.Value - doc.Plasturgie.FirstStorageUnitNumber.Value;
            }

            if (doc.Plasturgie.QtyPerStorageUnit.HasValue)
            {
                doc.Plasturgie.ProducedQty = doc.Plasturgie.StorageUnitCount * doc.Plasturgie.QtyPerStorageUnit.Value;
            }

            doc.Plasturgie.EndOfProductionQty = doc.ContentTabQuantity;
        }

        /// <summary>
        /// RG-SP-15 : Calculs de l'onglet BG — Boissons Gazeuses.
        /// </summary>
        public void RecalculateBg(ProductionTrackingDocument doc)
        {
            var french = CultureInfo.GetCultureInfo("fr-FR");
            string dayName = doc.DocumentDate.ToString("dddd", french);
            doc.Bg.DayName = string.IsNullOrEmpty(dayName)
                ? string.Empty
                : char.ToUpper(dayName[0], french) + dayName.Substring(1);

            if (!string.IsNullOrEmpty(doc.Line?.Code))
            {
                doc.Bg.LineCode = doc.Line.Code;
            }
            if (!string.IsNullOrEmpty(doc.Item?.ItemName))
            {
                doc.Bg.ProductName = doc.Item.ItemName;
            }
            if (!string.IsNullOrEmpty(doc.Item?.Format))
            {
                doc.Bg.Format = doc.Item.Format;
            }
            else if (!string.IsNullOrEmpty(doc.ProductionOrder?.LineFormat))
            {
                doc.Bg.Format = doc.ProductionOrder.LineFormat;
            }

            if (doc.Item != null && doc.Item.NetContentMl > 0)
            {
                doc.Bg.NetContentMl = doc.Item.NetContentMl;
            }
            else if (!string.IsNullOrEmpty(doc.Bg.Format))
            {
                decimal parsedMl = Sap.HanaProductionRepository.ParseFormatToMl(doc.Bg.Format);
                if (parsedMl > 0m) doc.Bg.NetContentMl = parsedMl;
            }

            if (doc.Line != null)
            {
                if (doc.Line.NominalCadence > 0m) doc.Bg.SetCadenceBtlePerHour = doc.Line.NominalCadence;
                if (doc.Line.NominalMolds > 0) doc.Bg.MoldCount = doc.Line.NominalMolds;
                if (doc.Line.NominalValves > 0) doc.Bg.ValveCount = doc.Line.NominalValves;
            }

            if (doc.ProductionOrder != null)
            {
                if (string.IsNullOrWhiteSpace(doc.Bg.ProductionCode) && doc.ProductionOrder.DocNum > 0)
                    doc.Bg.ProductionCode = doc.ProductionOrder.DocNum.ToString(CultureInfo.InvariantCulture);
                if (string.IsNullOrWhiteSpace(doc.Bg.PreformType) && !string.IsNullOrWhiteSpace(doc.ProductionOrder.PreformItemName))
                    doc.Bg.PreformType = doc.ProductionOrder.PreformItemName;
                if (string.IsNullOrWhiteSpace(doc.Bg.CapType) && !string.IsNullOrWhiteSpace(doc.ProductionOrder.CapItemName))
                    doc.Bg.CapType = doc.ProductionOrder.CapItemName;
            }

            int packsPerPalette = ResolvePacksPerPalette(doc);
            int palettes = doc.Bg.TotalPalettes ?? 0;
            int loosePacks = doc.Bg.LoosePacks ?? 0;
            if (packsPerPalette > 0)
            {
                doc.Bg.TotalPacks = (palettes * packsPerPalette) + loosePacks;
            }
            else
            {
                doc.Bg.TotalPacks = (int)Math.Round(doc.ContentTabQuantity);
            }
        }

        /// <summary>
        /// RG-SP-16 : Calculs de l'onglet Siroperie.
        /// Le volume sirop fini est saisi par l'opérateur et contrôlé lors de la validation.
        /// </summary>
        public void RecalculateSiroperie(ProductionTrackingDocument doc)
        {
            if (!string.IsNullOrEmpty(doc.Line?.Name))
            {
                doc.Siroperie.TankNumber = doc.Line.Name;
            }
            if (!string.IsNullOrEmpty(doc.Item?.ItemName))
            {
                doc.Siroperie.ProductName = doc.Item.ItemName;
            }
        }

        /// <summary>
        /// RG-SP-18 (Slide 9) : Calcul complet du TRS, TRG, pertes et débit bon global.
        /// </summary>
        public TrsTrgResult CalculateTrsTrg(
            ProductionTrackingDocument doc,
            bool includeLabSampleInQualityLoss = true)
        {
            var result = new TrsTrgResult();

            // 1. Temps d'ouverture (TO) en minutes
            if (doc.Common.StartTime.HasValue && doc.Common.EndTime.HasValue)
            {
                var diff = doc.Common.EndTime.Value - doc.Common.StartTime.Value;
                if (diff < TimeSpan.Zero)
                {
                    diff = diff.Add(TimeSpan.FromHours(24));
                }
                result.OpeningTimeMin = (decimal)diff.TotalMinutes;
            }

            // 2. Classement des interférences (RG-SP-17)
            var interferences = doc.Interferences ?? Enumerable.Empty<InterferenceRow>();
            decimal nonReqDirect = 0m;
            decimal materialShortage = 0m;
            decimal availabilityLoss = 0m;

            foreach (var row in interferences)
            {
                decimal d = row.DurationMinutes;
                switch (row.Category)
                {
                    case InterferenceCategory.TempsNonRequis:
                        nonReqDirect += d;
                        break;
                    case InterferenceCategory.ManqueMatiere:
                        materialShortage += d;
                        break;
                    case InterferenceCategory.Panne:
                    case InterferenceCategory.Reglage:
                    case InterferenceCategory.Changement:
                    case InterferenceCategory.Attente:
                        availabilityLoss += d;
                        break;
                }
            }

            result.MaterialShortageTimeMin = materialShortage;
            result.NonRequiredTimeMin = nonReqDirect + materialShortage;
            result.RequiredTimeMin = Math.Max(0m, result.OpeningTimeMin - result.NonRequiredTimeMin);
            result.AvailabilityLossMin = availabilityLoss;
            result.TotalDowntimeMin = nonReqDirect + materialShortage + availabilityLoss;
            result.OperatingTimeMin = Math.Max(0m, result.RequiredTimeMin - result.AvailabilityLossMin);
            result.UsefulTimeSimpleMin = Math.Max(0m, result.OpeningTimeMin - result.TotalDowntimeMin);

            // 3. Quantités produites, bonnes et rebuts selon l'unité
            decimal nominalCadence = doc.Line?.NominalCadence ?? 0m;
            decimal goodQty = 0m;
            decimal scrapAndSampleQty = 0m;

            switch (doc.Line?.UnitType)
            {
                case ProductionUnitType.Bg:
                    int btlePerPack = ResolveBottlesPerPack(doc);
                    decimal totalPacks = doc.Bg.TotalPacks > 0 ? doc.Bg.TotalPacks : doc.ContentTabQuantity;
                    decimal blockedBottles = (doc.Parameters?.IncludeBlockedPacksInQualityLoss ?? false)
                        ? Math.Max(0m, doc.Common.BlockedProductPacks ?? 0m) * btlePerPack
                        : 0m;
                    goodQty = Math.Max(0m, (totalPacks * btlePerPack) - blockedBottles);
                    decimal scrap = doc.Bg.ProductionScrapBottles ?? 0;
                    decimal labSample = includeLabSampleInQualityLoss ? (doc.Bg.LabSampleBottles ?? 0) : 0;
                    scrapAndSampleQty = scrap + labSample + blockedBottles;
                    break;

                case ProductionUnitType.Co2:
                    // Slide 9 / RG-CO-31 & RG-CO-35 : CO2 = kg stockés (ou produits si paramètre perte qualité = NON)
                    bool co2LossAsQuality = doc.Parameters?.IncludeCo2VarianceInQualityLoss ?? true;
                    goodQty = co2LossAsQuality ? doc.Co2.StoredQty : doc.Co2.ProducedQty;
                    scrapAndSampleQty = co2LossAsQuality ? Math.Max(0m, doc.Co2.ProducedQty - doc.Co2.StoredQty) : 0m;
                    break;

                case ProductionUnitType.Siroperie:
                    // RG-SI-61/62 : les quantités de sirop sont exprimées en litres.
                    decimal syrupLosses = Math.Max(0m, doc.Siroperie.LossesAndPurgesL ?? 0m);
                    goodQty = Math.Max(0m, (doc.Siroperie.FinishedSyrupProducedVolumeL ?? 0m) - syrupLosses);
                    scrapAndSampleQty = syrupLosses;
                    break;

                case ProductionUnitType.Plasturgie:
                    // Slide 9 : Plasturgie = pièces bonnes
                    goodQty = doc.Plasturgie.EndOfProductionQty > 0
                        ? doc.Plasturgie.EndOfProductionQty
                        : doc.Plasturgie.ProducedQty;
                    scrapAndSampleQty = Math.Max(0m, doc.Plasturgie.ProducedQty - goodQty);
                    break;

                default:
                    int bpp = ResolveBottlesPerPack(doc);
                    goodQty = doc.ContentTabQuantity * (bpp > 0 ? bpp : 1);
                    scrapAndSampleQty = 0m;
                    break;
            }

            result.GoodQuantityUnits = goodQty;
            result.ProducedQuantityUnits = goodQty + scrapAndSampleQty;

            // 4. Temps net, perte opératoire, perte qualité, temps utile
            if (nominalCadence > 0m)
            {
                result.NetTimeMin = Math.Round((result.ProducedQuantityUnits / nominalCadence) * 60m, 4);
                result.QualityLossMin = Math.Round((scrapAndSampleQty / nominalCadence) * 60m, 4);
            }

            result.OperatingLossMin = Math.Round(result.OperatingTimeMin - result.NetTimeMin, 4);
            result.UsefulTimeMin = Math.Round(result.NetTimeMin - result.QualityLossMin, 4);

            // 5. Indicateurs TRS, TRG, Taux & Débit bon global
            if (result.RequiredTimeMin > 0m)
            {
                result.AvailabilityRate = Math.Round(result.OperatingTimeMin / result.RequiredTimeMin, 4);
                result.Trs = Math.Round(result.UsefulTimeMin / result.RequiredTimeMin, 4);
            }

            if (result.OperatingTimeMin > 0m)
            {
                result.PerformanceRate = Math.Round(result.NetTimeMin / result.OperatingTimeMin, 4);
            }

            if (result.NetTimeMin > 0m)
            {
                result.QualityRate = Math.Round(result.UsefulTimeMin / result.NetTimeMin, 4);
            }

            if (result.OpeningTimeMin > 0m)
            {
                result.Trg = Math.Round(result.UsefulTimeMin / result.OpeningTimeMin, 4);
                result.GoodOutputRatePerHour = Math.Round((result.GoodQuantityUnits / result.OpeningTimeMin) * 60m, 2);
            }

            return result;
        }

        /// <summary>
        /// Contrôle du type de changement sur Produit et Format (Slide 8).
        /// </summary>
        public ChangeoverType ClassifyChangeover(ItemMasterRef previousItem, ItemMasterRef currentItem)
        {
            if (previousItem == null || currentItem == null) return ChangeoverType.Aucun;

            if (!string.Equals(previousItem.Format, currentItem.Format, StringComparison.OrdinalIgnoreCase))
            {
                return ChangeoverType.ChangementFormat;
            }

            if (!string.Equals(previousItem.Flavor, currentItem.Flavor, StringComparison.OrdinalIgnoreCase))
            {
                return ChangeoverType.ChangementParfum;
            }

            return ChangeoverType.Aucun;
        }

        /// <summary>
        /// Conversion des déchets préformes (Kg) en nombre de pièces via le grammage article (RG-SP-19).
        /// </summary>
        public decimal ConvertPreformScrapKgToUnits(decimal scrapKg, decimal preformGrammageGrams)
        {
            if (preformGrammageGrams <= 0m) return 0m;
            return Math.Round((scrapKg * 1000m) / preformGrammageGrams, 0);
        }

        public static int ResolveBottlesPerPack(ProductionTrackingDocument doc)
        {
            if (doc.Item != null && doc.Item.BottlesPerPack > 0) return doc.Item.BottlesPerPack;
            if (doc.Line != null && doc.Line.BottlesPerPack > 0) return doc.Line.BottlesPerPack;
            return 0;
        }

        public static int ResolvePacksPerPalette(ProductionTrackingDocument doc)
        {
            if (doc.Item != null && doc.Item.PacksPerPalette > 0) return doc.Item.PacksPerPalette;
            if (doc.Line != null && doc.Line.PacksPerPalette > 0) return doc.Line.PacksPerPalette;
            return 0;
        }
    }
}
