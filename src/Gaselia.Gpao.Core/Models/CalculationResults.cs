using System;
using System.Collections.Generic;

namespace Gaselia.Gpao.Core.Models
{
    /// <summary>
    /// Résultat du calcul automatique des dates et heures de quart (RG-SP-09).
    /// </summary>
    public class ShiftPeriodResult
    {
        public DateTime StartDate { get; set; }
        public TimeSpan StartTime { get; set; }
        public DateTime EndDate { get; set; }
        public TimeSpan EndTime { get; set; }
        public bool CrossesMidnight { get; set; }
    }

    /// <summary>
    /// Résultat des calculs de temps, TRS, TRG et Débit bon (RG-SP-18 / Slide 9).
    /// </summary>
    public class TrsTrgResult
    {
        /// <summary>Temps d'ouverture TO (min) = Fin du quart - Début du quart.</summary>
        public decimal OpeningTimeMin { get; set; }

        /// <summary>Temps non requis (min) = Somme(Temps non requis + Manque matière).</summary>
        public decimal NonRequiredTimeMin { get; set; }

        /// <summary>Dont manque matière (min) = Somme(Manque matière), suivi à part.</summary>
        public decimal MaterialShortageTimeMin { get; set; }

        /// <summary>Temps requis (min) = TO - Temps non requis.</summary>
        public decimal RequiredTimeMin { get; set; }

        /// <summary>Perte de disponibilité (min) = Somme(Panne + Réglage + Changement + Attente).</summary>
        public decimal AvailabilityLossMin { get; set; }

        /// <summary>Temps d'arrêt total (min) = Somme de toutes les interférences.</summary>
        public decimal TotalDowntimeMin { get; set; }

        /// <summary>Temps de marche (min) = Temps requis - Perte de disponibilité.</summary>
        public decimal OperatingTimeMin { get; set; }

        /// <summary>Temps utile affiché sur les maquettes = Temps fonctionnement - Temps arrêt total.</summary>
        public decimal UsefulTimeSimpleMin { get; set; }

        /// <summary>Temps net (min) = Quantité produite / Cadence nominale * 60.</summary>
        public decimal NetTimeMin { get; set; }

        /// <summary>Perte opératoire (min) = Temps de marche - Temps net.</summary>
        public decimal OperatingLossMin { get; set; }

        /// <summary>Perte qualité (min) = (Rebut + [Échantillon labo]) / Cadence nominale * 60.</summary>
        public decimal QualityLossMin { get; set; }

        /// <summary>Temps utile TRS (min) = Temps net - Perte qualité.</summary>
        public decimal UsefulTimeMin { get; set; }

        public decimal ProducedQuantityUnits { get; set; }
        public decimal GoodQuantityUnits { get; set; }

        /// <summary>Taux de disponibilité = Temps de marche / Temps requis (0..1).</summary>
        public decimal AvailabilityRate { get; set; }

        /// <summary>Taux de performance = Temps net / Temps de marche (0..1).</summary>
        public decimal PerformanceRate { get; set; }

        /// <summary>Taux de qualité = Temps utile / Temps net (0..1).</summary>
        public decimal QualityRate { get; set; }

        /// <summary>TRS = Temps utile / Temps requis (0..1).</summary>
        public decimal Trs { get; set; }

        /// <summary>TRG = Temps utile / TO (0..1).</summary>
        public decimal Trg { get; set; }

        /// <summary>Débit bon global (unités/h) = Quantité bonne / TO * 60.</summary>
        public decimal GoodOutputRatePerHour { get; set; }
    }

    /// <summary>
    /// Configuration dynamique d'affichage des onglets et champs obligatoires (RG-SP-10 / RG-SP-11).
    /// </summary>
    public class TabVisibilityConfig
    {
        public ProductionUnitType UnitType { get; set; }
        public bool ShowCommonTab { get; set; } = true;
        public bool ShowCo2Tab { get; set; }
        public bool ShowPlasturgieTab { get; set; }
        public bool ShowBgTab { get; set; }
        public bool ShowSiroperieTab { get; set; }
        public bool ShowConditionnementTab { get; set; }

        /// <summary>Indique si les contrôles de flux préformes/soufflage/soutirage s'appliquent.</summary>
        public bool EnableBottlingFlowControls { get; set; }

        public HashSet<string> RequiredFieldIds { get; set; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public List<ShiftType> AllowedShifts { get; set; } = new List<ShiftType>();
    }

    /// <summary>
    /// Erreur de validation bloquante identifiée par son code règle (ex: RG-SP-01).
    /// </summary>
    public class ValidationError
    {
        public string RuleCode { get; set; } = string.Empty;
        public string FieldName { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;

        public ValidationError(string ruleCode, string fieldName, string message)
        {
            RuleCode = ruleCode;
            FieldName = fieldName;
            Message = message;
        }
    }

    /// <summary>
    /// Paramètres métier configurables dans @GAS_PARAM (Chapitre 2.1 & réunion du 24/12/2026).
    /// </summary>
    public class GpaoParameters
    {
        public bool BlockCadenceOverNominal { get; set; } = true;
        public bool BlockMoldsValvesOverNominal { get; set; } = true;
        public decimal PreformLossTolerancePercent { get; set; } = 5m;
        public bool IncludeBlockedPacksInQualityLoss { get; set; } = false;
        public decimal BgPackagingVarianceAlertThreshold { get; set; } = 50m;
        public decimal BgMaterialTolerancePercent { get; set; } = 10m;
        public bool IncludeCo2VarianceInQualityLoss { get; set; } = true;
        public decimal Co2LossAlertThresholdKg { get; set; } = 10m;
        public bool BlockExpiredBatch { get; set; } = false;
        public decimal SiroperieMaterialTolerancePercent { get; set; } = 10m;
    }

    /// <summary>
    /// Résultat agrégé d'une validation de document.
    /// </summary>
    public class ValidationResult
    {
        public List<ValidationError> Errors { get; } = new List<ValidationError>();
        public List<ValidationError> Warnings { get; } = new List<ValidationError>();
        public bool IsValid => Errors.Count == 0;
        public bool HasWarnings => Warnings.Count > 0;

        public void AddError(string ruleCode, string fieldName, string message)
        {
            Errors.Add(new ValidationError(ruleCode, fieldName, message));
        }

        public void AddWarning(string ruleCode, string fieldName, string message)
        {
            Warnings.Add(new ValidationError(ruleCode, fieldName, message));
        }
    }
}
