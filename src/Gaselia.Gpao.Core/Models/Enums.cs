namespace Gaselia.Gpao.Core.Models
{
    /// <summary>
    /// Unités et étapes de production (RG-SP-10 / RG-SP-11).
    /// </summary>
    public enum ProductionUnitType
    {
        Conditionnement = 0,
        Co2 = 1,
        Plasturgie = 2,
        Bg = 3,
        Siroperie = 4,
        Aucune = 5
    }

    /// <summary>
    /// Quarts de travail (Table Ligne OP, RG-SP-09, Slide 7).
    /// </summary>
    public enum ShiftType
    {
        Matin = 1,
        ApresMidi = 2,
        Nuit = 3
    }

    /// <summary>
    /// Sous-type Plasturgie (Slide 3 : menu déroulant Type = Bouchon / Préforme).
    /// </summary>
    public enum PlasturgieProductType
    {
        Preforme = 1,
        Bouchon = 2
    }

    /// <summary>
    /// Type d'unité de stockage Plasturgie (RG-SP-13 / Slide 3).
    /// </summary>
    public enum StorageType
    {
        Carton = 1,
        Caisse = 2,
        BigBag = 3
    }

    /// <summary>
    /// Type de sirop Siroperie (RG-SP-16 / Slide 5).
    /// </summary>
    public enum SyrupType
    {
        Simple = 1,
        Compose = 2
    }

    /// <summary>
    /// Catégories d'interférence (RG-SP-17 / Slide 8).
    /// </summary>
    public enum InterferenceCategory
    {
        /// <summary>Pause, nettoyage programmé, préventif, pas de programme -> Temps non requis.</summary>
        TempsNonRequis = 1,
        /// <summary>Panne machine (N° d'appel GMAO si intervention) -> Perte de disponibilité.</summary>
        Panne = 2,
        /// <summary>Réglage, démarrage -> Perte de disponibilité.</summary>
        Reglage = 3,
        /// <summary>Changement de parfum ou de format -> Perte de disponibilité.</summary>
        Changement = 4,
        /// <summary>Attente amont ou aval -> Perte de disponibilité.</summary>
        Attente = 5,
        /// <summary>Manque matière -> Temps non requis (TRG seulement, exclu du TRS).</summary>
        ManqueMatiere = 6
    }

    /// <summary>
    /// Type de changement déduit sur Produit et Format (Slide 8).
    /// </summary>
    public enum ChangeoverType
    {
        Aucun = 0,
        ChangementParfum = 1,
        ChangementFormat = 2
    }
}
