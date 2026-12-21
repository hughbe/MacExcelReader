using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// The words and letters a release of Excel reads and writes in formulas, values and formats: its function names,
/// TRUE and FALSE, error values, the General format and the format letters, the R1C1 letters, the punctuation of
/// array constants, the built-in names and formats, and the codes of print headers. A translated Excel 1.x keeps all
/// of them in its resources, so the same code reads <c>=SOMME(1,2)</c> in the French 1.01 where the English releases
/// read <c>=SUM(1,2)</c> (docs/Calculation.md, "Translated releases").
/// </summary>
/// <remarks>
/// A language only translates: the bytes a document stores are the same in every language. Build one from an Excel
/// application's resource fork with <see cref="FromResources"/>, take <see cref="English"/> or <see cref="French"/>,
/// or change one with <c>with</c>. Anything a language leaves out is the English.
/// </remarks>
public sealed record ExcelLanguage
{
    /// <summary>The number of error values (spec §12.4).</summary>
    private const int ErrorCount = 7;

    private string?[] _functionNames = [];
    private string[] _errorTexts = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"];
    private ExcelNumberFormat[] _builtInFormats = [.. ExcelNumberFormat.BuiltIn];
    private string _headerCodes = EnglishHeaderCodes;
    private FunctionIndex? _index;

    private const string EnglishHeaderCodes = "LCRPDTFBI";

    // The characters of number formats, STR 484 (STR 479 in 1.5): the English releases' and the French 1.01's, whose
    // 14th is a slash where English has a point, and whose letters are its own.
    private const string EnglishFormatCharacters = ";#0.%,:/ -+().\\*ymdhmsE/\"";
    private const string FrenchFormatCharacters = ";#0.%,:/ -+()/\\*amjhmsE/\"";

    // Where the System's characters go in that string (04.0d in 1.01): the decimal point, the thousands separator, the
    // time separator and the date separator.
    internal const int FormatDecimalIndex = 3, FormatThousandsIndex = 5, FormatTimeIndex = 6, FormatDateIndex = 7;

    private string _baseFormatCharacters = EnglishFormatCharacters;

    // The French 1.01's STR# 257, by function number.
    private static readonly string?[] s_frenchFunctions =
    [
        "NB", "SI", "LNA", "ERREUR", "SOMME", "MOYENNE", "MIN", "MAX", "LIGNE", "COLONNE", "NA", "VAN", "ECARTYPE",
        "MONNAIE", "CTXT", "SIN", "COS", "TAN", "ATAN", "PI", "RACINE", "EXP", "LOG", "LOG10", "ABS", "ENT", "SIGNE",
        "ARRONDI", "CHERCHE", "INDEX", "REPT", "STXT", "NBCAR", "CNUM", "VRAI", "FAUX", "ET", "OU", "NON", "MOD",
        "BDNB", "BDSOMME", "BDMOYENNE", "BDMIN", "BDMAX", "BDECARTYPE", "VAR", "BDVAR", "TEXTE", "DROITEREG",
        "TENDANCE", "LOGREG", "CROISSANCE", "ALLER", "ARRETER", "RETOUR", "LARGEUR.COLONNE", "FORMULE", "VA", "VC",
        "NBPM", "VPM", "TAUX", "TRIM", "TRI", "ALEA", "EQUIV", "DATE", "TEMPS", "JOUR", "MOIS", "ANNEE", "JOURSEM",
        "HEURE", "MINUTE", "SECONDE", "MAINTENANT", "ZONES", "LIGNES", "COLONNES", "DECALER", "REFABS", "REFREL",
        "ARGUMENT", "RECHERCHE", "FORMAT.NOMBRE", "POSITION", "STYLE", "ENCADREMENT", "PROTECTION.CELLULE",
        "EFFACER", "SUPPRIMER.EDITION", "INSERER", "COUPER", "COPIER", "COLLER", "RECOPIER.DROITE", "RECOPIER.BAS",
        "TRANSPOSE", "CONTROLE", "SELECTIONNER", "PAS.A.PAS", "DEFINIR.NOM", "TYPE", "ECRAN", "NOUVEAU.DOCUMENT",
        "OUVRIR", "SUPPRIMER.NOM", "ENREGISTRER", "A1.L1C1", "SUPPRIMER.FICHIER", "CONFIGURATION.IMPRIMANTE",
        "NOUVELLE.FENETRE", "SELECTIONNER.DERNIERE.CELLULE", "CELLULE.ACTIVE", "AFFICHAGE", "CARACTERES", "ACTIVER",
        "FERMER", "POSER.NOM", "FONCTION.APPELANTE", "COLLAGE.SPECIAL", "OUVRIR.DOCUMENTS.LIES", "MISE.EN.PAGE",
        "IMPRIMER", "ANNULER", "CREER.NOM", "RECHERCHER.SELECTION", "RECHERCHER.DONNEES", "EXTRAIRE",
        "SUPPRIMER.DONNEES", "BASE.DE.DONNEES", "ZONE.DE.CRITERES", "TRIER", "SERIE.DONNEES", "TABLE",
        "CALCULER.MAINTENANT", "PRECISION", "MODE.DE.CALCUL", "PROTEGER.DOCUMENT", "ATTEINDRE.SELECTION",
        "ZONE.IMPRESSION", "IMPRESSION.TITRE", "SAUT.DE.PAGE", "SUPPRIMER.FORMAT", "EXECUTER", "DEREF",
        "AFFICHER.PRESSE-PAPIERS", "FENETRES", "MESSAGE", "LIGNEH", "SERIE", "SUPPRIMER.SAUT.DE.PAGE",
        "ENREGISTRER.SOUS", "DOCUMENTS", "DEFILEMENTV", "ACTIVER.SUIVANT", "ACTIVER.PRECEDENT",
        "RECHERCHER.SUIVANT.BD", "RECHERCHER.PRECEDENT.BD", "RECHERCHER.SUIVANT.SEL", "RECHERCHER.PRECEDENT.SEL",
        "PRESENTATION.AIRE", "PRESENTATION.COURBE", "PRESENTATION.NUAGE.DE.POINTS", "PRESENTATION.HISTOGRAMME",
        "PRESENTATION.BARRE", "PRESENTATION.SECTEUR", "COMBINAISON", "ACTIVER.CELLULE", "SELECTION", "RESULTAT",
        "GRAPHIQUE.PRINCIPAL", "GRAPHIQUE.SUPERPOSE", "COPIER.GRAPHIQUE", "COPIER.IMAGE", "7", "ATAN2", "ASIN",
        "ACOS", "CHOISIR", "CHERCHEH", "CHERCHEV", "LIAISON", "ALERTE", "ENTRER", "BIP", "REFERENCE", "LIRE.FORMULE",
        "LIRE.NOM", "LEGENDE", "GRAPHIQUE.STANDARD", "DEFILEMENTH", "PAGEV", "ENTRER.CELLULE", "FORMULE.MATRICIELLE",
        "COMPLETER.SELECTION", "SELECTIONNER.GRAPHIQUE", "PAGEH", "LIGNEV", "DEPLACER", "TAILLE", "PLEIN", "8", "9",
        "ANNULER.COPIE", "SUPPRIMER.PROTECTION.SUIVANT", "SUPPRIMER.PROTECTION.PRECEDENT",
    ];

    /// <summary>
    /// Gets the language of the English releases: Excel 1.00, 1.03, 1.04, 1.06 and 1.5.
    /// </summary>
    public static ExcelLanguage English { get; } = new();

    /// <summary>
    /// Gets the language of the French Excel 1.01, read from its resources: <c>STR#</c> 257, 259 and 261, <c>STR</c> 484,
    /// items 30–34, 116, 119 and 121 of <c>STR#</c> 256, and <c>FRMT</c> 256.
    /// </summary>
    public static ExcelLanguage French { get; } = new()
    {
        FunctionNames = s_frenchFunctions,
        ErrorTexts = ["#NUL!", "#DIV/0!", "#VALEUR!", "#REF!", "#NOM?", "#NOMBRE!", "#N/A"],
        General = "Standard",
        YearLetter = 'a',
        DayLetter = 'j',
        RowLetter = 'L',
        ArrayColumnSeparator = '.',
        DatabaseName = "Base_de_données",
        CriteriaName = "Critères",
        PrintAreaName = "Zone_d_impression",
        PrintTitlesName = "Impression_des_titres",
        RecorderName = "Enregistrement",
        BuiltInFormats = ExcelNumberFormat.FrenchBuiltIn,
        HeaderCodes = "GCDPJHNEI",
        _baseFormatCharacters = FrenchFormatCharacters,
        FormatCharacters = FrenchFormatCharacters,
    };

    /// <summary>
    /// Gets the language a release reads and writes: <see cref="French"/> for <see cref="ExcelVersion.Excel101"/>, the
    /// only 1.01, and <see cref="English"/> for every other release.
    /// </summary>
    public static ExcelLanguage For(ExcelVersion version) => version == ExcelVersion.Excel101 ? French : English;

    /// <summary>
    /// Gets the names of the functions, by function number (spec §15), as formulas show them; a number past the end
    /// or holding null has its English name. Function 34 is also the text of TRUE and 35 of FALSE.
    /// </summary>
    public IReadOnlyList<string?> FunctionNames
    {
        get => _functionNames;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            _functionNames = [.. value];
            _index = null;
        }
    }

    /// <summary>
    /// Gets the text of the seven error values, in the order of their codes: <c>#NULL!</c>, <c>#DIV/0!</c>,
    /// <c>#VALUE!</c>, <c>#REF!</c>, <c>#NAME?</c>, <c>#NUM!</c> and <c>#N/A</c> in English.
    /// </summary>
    public IReadOnlyList<string> ErrorTexts
    {
        get => _errorTexts;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Count != ErrorCount)
            {
                throw new ArgumentException($"A language has {ErrorCount} error texts.", nameof(value));
            }

            _errorTexts = [.. value];
        }
    }

    /// <summary>Gets the name of the General number format, as format text reads and shows it.</summary>
    public string General { get; init; } = "General";

    /// <summary>Gets the letter of a year in number formats: <c>y</c> in English, as in <c>d-mmm-yy</c>.</summary>
    public char YearLetter { get; init; } = 'y';

    /// <summary>Gets the letter of a day in number formats: <c>d</c> in English.</summary>
    public char DayLetter { get; init; } = 'd';

    /// <summary>Gets the letter of a row in R1C1 references: <c>R</c> in English, as in <c>R1C1</c>.</summary>
    public char RowLetter { get; init; } = 'R';

    /// <summary>Gets the letter of a column in R1C1 references: <c>C</c> in English.</summary>
    public char ColumnLetter { get; init; } = 'C';

    /// <summary>
    /// Gets the character between the columns of an array constant: the comma of <c>{1,2;3,4}</c> in English.
    /// </summary>
    public char ArrayColumnSeparator { get; init; } = ',';

    /// <summary>Gets the character between the rows of an array constant: the semicolon in English.</summary>
    public char ArrayRowSeparator { get; init; } = ';';

    /// <summary>
    /// Gets the international settings of the System this language runs on, which decide the decimal point, the
    /// thousands separator, the currency symbol, the order of typed dates and the names of months and days:
    /// <see cref="ExcelInternational.UnitedStates"/> unless given with <see cref="WithSystem"/>.
    /// </summary>
    public ExcelInternational International { get; private init; } = ExcelInternational.UnitedStates;

    /// <summary>
    /// Gets the character between a function's arguments: the comma of <c>SUM(1,2)</c> in Excel 1.00 and on an American
    /// System, the System's own list separator elsewhere (<see cref="WithSystem"/>).
    /// </summary>
    public char ListSeparator { get; private init; } = ',';

    /// <summary>
    /// Gets this language on a System with other international settings, as <paramref name="version"/> takes them when
    /// it starts (docs/Calculation.md, "The System's settings"). Excel 1.00 reads none of them, so for it the language
    /// is returned as it is. From 1.01 Excel takes the decimal point, the separators, the currency symbol, the order of
    /// dates and the names of months and days from the System, and puts the System's list separator between arguments
    /// except in the countries it keeps the comma for: the United States in 1.01; also Japan and French Canada from 1.03;
    /// also Britain and Australia from 1.04.
    /// </summary>
    public ExcelLanguage WithSystem(ExcelInternational international, ExcelVersion version)
    {
        ArgumentNullException.ThrowIfNull(international);
        if (version == ExcelVersion.Excel100)
        {
            return this;
        }

        return this with
        {
            International = international,
            ListSeparator = KeepsComma(international.Country, version) ? ',' : international.ListSeparator,
            FormatCharacters = string.Create(_baseFormatCharacters.Length, (_baseFormatCharacters, international), static (chars, state) =>
            {
                state._baseFormatCharacters.CopyTo(chars);
                chars[FormatDecimalIndex] = state.international.DecimalSeparator;
                chars[FormatThousandsIndex] = state.international.ThousandsSeparator;
                chars[FormatTimeIndex] = state.international.TimeSeparator;
                chars[FormatDateIndex] = state.international.DateSeparator;
            }),
        };
    }

    // The characters number formats are read and written with, each in its place: the language's, with the System's
    // decimal point, separators of thousands, times and dates. Format text is read by finding each character's first
    // place here, so on a System whose thousands separator is a point, a point is the thousands separator.
    internal string FormatCharacters { get; private init; } = EnglishFormatCharacters;

    // The countries whose list separator Excel replaces with a comma: 1.01 tests for the United States in its code, 1.03
    // and later read the list from STR 493 (STR 488 in 1.5).
    private static bool KeepsComma(byte country, ExcelVersion version) => country switch
    {
        UnitedStatesCountry => true,
        JapanCountry or FrenchCanadaCountry => version >= ExcelVersion.Excel103,
        BritainCountry or AustraliaCountry => version >= ExcelVersion.Excel104,
        _ => false,
    };

    private const byte UnitedStatesCountry = 0, BritainCountry = 2, FrenchCanadaCountry = 11, JapanCountry = 14, AustraliaCountry = 15;

    /// <summary>Gets the built-in name of a database's range, <c>Database</c> in English (spec §11).</summary>
    public string DatabaseName { get; init; } = "Database";

    /// <summary>Gets the built-in name of a database's criteria, <c>Criteria</c> in English.</summary>
    public string CriteriaName { get; init; } = "Criteria";

    /// <summary>Gets the built-in name of the print area, <c>Print_Area</c> in English.</summary>
    public string PrintAreaName { get; init; } = "Print_Area";

    /// <summary>Gets the built-in name of the print titles, <c>Print_Titles</c> in English.</summary>
    public string PrintTitlesName { get; init; } = "Print_Titles";

    /// <summary>Gets the built-in name of the macro recorder's range, <c>Recorder</c> in English.</summary>
    public string RecorderName { get; init; } = "Recorder";

    /// <summary>
    /// Gets the built-in names Excel gives every new document, in the order Excel keeps them (spec §11).
    /// </summary>
    public IReadOnlyList<string> BuiltInNames
    {
        get
        {
            string[] names = [DatabaseName, CriteriaName, PrintAreaName, PrintTitlesName, RecorderName];
            Array.Sort(names, static (a, b) => NameKey.Compare(a, b));
            return names;
        }
    }

    /// <summary>
    /// Gets the 19 built-in number formats, by index, as the application's <c>FRMT</c> 256 holds them; a file stores only
    /// the index (spec §7).
    /// </summary>
    public IReadOnlyList<ExcelNumberFormat> BuiltInFormats
    {
        get => _builtInFormats;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Count != ExcelNumberFormat.BuiltInCount)
            {
                throw new ArgumentException($"A language has {ExcelNumberFormat.BuiltInCount} built-in formats.", nameof(value));
            }

            _builtInFormats = [.. value];
        }
    }

    /// <summary>
    /// Gets the letters of the codes in print headers and footers, in this order: left, centre and right section, page
    /// number, date, time, file name, bold and italic; <c>LCRPDTFBI</c> in English, as in <c>&amp;LPage &amp;P</c>.
    /// </summary>
    public string HeaderCodes
    {
        get => _headerCodes;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Length != EnglishHeaderCodes.Length)
            {
                throw new ArgumentException("A language has nine header codes.", nameof(value));
            }

            _headerCodes = value;
        }
    }

    /// <summary>Gets the text of TRUE, the name of function 34.</summary>
    public string True => GetFunctionName((int)FunctionNumber.True);

    /// <summary>Gets the text of FALSE, the name of function 35.</summary>
    public string False => GetFunctionName((int)FunctionNumber.False);

    /// <summary>Gets the text of a logical value.</summary>
    public string BooleanText(bool value) => value ? True : False;

    /// <summary>
    /// Gets a value as text the way a cell shows it unformatted: a logical value or error in this language's words, and
    /// anything else as <see cref="ExcelValue.ToString()"/> gives it.
    /// </summary>
    public string ValueText(ExcelValue value) => value.Kind switch
    {
        ExcelValueKind.Boolean => BooleanText(value.Boolean),
        ExcelValueKind.Error => ErrorText(value.Error),
        _ => value.ToString(),
    };

    /// <summary>Gets a function's name, or its English name where this language has none.</summary>
    /// <returns>Null if no release has a function with that number.</returns>
    public string? FunctionName(int number)
        => (uint)number < (uint)_functionNames.Length && _functionNames[number] is { } name ? name : ExcelFunctions.Get(number)?.Name;

    private string GetFunctionName(int number) => FunctionName(number)!;

    /// <summary>Gets the text this language shows for an error value, such as <c>#N/A</c>.</summary>
    public string ErrorText(ExcelError error)
    {
        int index = ErrorIndex(error);
        return index >= 0 ? _errorTexts[index] : error.ToText();
    }

    /// <summary>
    /// Finds a function by its name in this language, ignoring case, among the functions <paramref name="version"/>
    /// has. A function this language names has only that name: the French 1.01 reads <c>SUM</c> as a name.
    /// </summary>
    /// <returns>True if the name is one of the release's functions.</returns>
    public bool TryFindFunction(ReadOnlySpan<char> name, ExcelVersion version, out int number)
    {
        if (Index.TryGetValue(name, out number) && ExcelFunctions.Get(number, version) is not null)
        {
            return true;
        }

        number = -1;
        return false;
    }

    /// <summary>Parses this language's TRUE or FALSE, ignoring case.</summary>
    public bool TryParseBoolean(ReadOnlySpan<char> text, out bool value)
    {
        value = text.Equals(True, StringComparison.OrdinalIgnoreCase);
        return value || text.Equals(False, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Parses this language's text of an error value, ignoring case.</summary>
    public bool TryParseError(ReadOnlySpan<char> text, out ExcelError error)
        => TryMatchError(text, out error, out int length) && length == text.Length;

    // Matches an error's text at the start of `text`, ignoring case, taking the longest that matches.
    internal bool TryMatchError(ReadOnlySpan<char> text, out ExcelError error, out int length)
    {
        error = default;
        length = 0;
        for (int i = 0; i < ErrorCount; i++)
        {
            string candidate = _errorTexts[i];
            if (candidate.Length > length && text.StartsWith(candidate, StringComparison.OrdinalIgnoreCase))
            {
                error = s_errors[i];
                length = candidate.Length;
            }
        }

        return length > 0;
    }

    // Whether a name is one of this language's built-in names, as Excel matches names.
    internal bool IsBuiltInName(ReadOnlySpan<char> name)
        => NameKey.Equal(name, DatabaseName) || NameKey.Equal(name, CriteriaName) || NameKey.Equal(name, PrintAreaName)
            || NameKey.Equal(name, PrintTitlesName) || NameKey.Equal(name, RecorderName);

    // The header code a letter stands for, as HeaderCodes orders them; '\0' for none.
    internal char HeaderCode(char letter)
    {
        int index = HeaderCodes.AsSpan().IndexOf(char.ToUpperInvariant(letter));
        return index < 0 ? '\0' : EnglishHeaderCodes[index];
    }

    /// <summary>
    /// Reads a language from the resource fork of an Excel 1.0x application, as that release loads it: function names
    /// from <c>STR#</c> 257, error values from <c>STR#</c> 259, General from <c>STR#</c> 261, the format letters from
    /// <c>STR</c> 484, the built-in names from items 30–34 of <c>STR#</c> 256 (counting from 1), the R1C1 letters from
    /// its item 116, the header codes from item 119, the array punctuation from item 121, and the built-in formats from
    /// <c>FRMT</c> 256.
    /// A resource the fork lacks leaves the English.
    /// </summary>
    /// <exception cref="ExcelFormatException">The fork or one of the resources is not well formed.</exception>
    public static ExcelLanguage FromResources(ReadOnlySpan<byte> resourceFork)
    {
        string[]? names = null, errors = null, words = null, strings = null;
        string? formatLetters = null;
        ExcelNumberFormat[]? formats = null;
        ResourceFork.ForEach(resourceFork, ResourceFork.Type("STR#"u8), (id, data) =>
        {
            switch (id)
            {
                case NamesId:
                    names = ReadStringList(data);
                    break;
                case ErrorsId:
                    errors = ReadStringList(data);
                    break;
                case FormatWordsId:
                    words = ReadStringList(data);
                    break;
                case StringsId:
                    strings = ReadStringList(data);
                    break;
            }
        });
        ResourceFork.ForEach(resourceFork, ResourceFork.Type("STR "u8), (id, data) =>
        {
            if (id == FormatCharactersId)
            {
                formatLetters = data.IsEmpty ? null : MacText.GetString(data.Slice(1, Math.Min(data[0], data.Length - 1)));
            }
        });
        ResourceFork.ForEach(resourceFork, ResourceFork.Type("FRMT"u8), (id, data) =>
        {
            if (id == BuiltInFormatsId)
            {
                formats = ExcelNumberFormat.ReadBuiltInResource(data);
            }
        });

        var language = English;
        if (names is not null)
        {
            language = language with { FunctionNames = FunctionNamesFromList(names) };
        }

        if (errors is not null)
        {
            if (errors.Length != ErrorCount)
            {
                throw new ExcelFormatException($"The list of error values has {errors.Length} strings, not {ErrorCount}.");
            }

            language = language with { ErrorTexts = errors };
        }

        if (words is { Length: > 0 })
        {
            language = language with { General = words[0] };
        }

        if (formatLetters is { Length: > FormatSecondIndex })
        {
            language = language with
            {
                YearLetter = formatLetters[FormatYearIndex],
                DayLetter = formatLetters[FormatDayIndex],
                _baseFormatCharacters = formatLetters,
                FormatCharacters = formatLetters,
            };
        }

        if (strings is { Length: > ArrayPunctuationIndex })
        {
            string letters = strings[R1C1LettersIndex], punctuation = strings[ArrayPunctuationIndex], codes = strings[HeaderCodesIndex];
            language = language with
            {
                DatabaseName = strings[BuiltInNamesIndex],
                CriteriaName = strings[BuiltInNamesIndex + 1],
                PrintAreaName = strings[BuiltInNamesIndex + 2],
                PrintTitlesName = strings[BuiltInNamesIndex + 3],
                RecorderName = strings[BuiltInNamesIndex + 4],
                RowLetter = letters.Length >= 2 ? letters[0] : 'R',
                ColumnLetter = letters.Length >= 2 ? letters[1] : 'C',
                ArrayColumnSeparator = punctuation.Length >= 6 ? punctuation[4] : ',',
                ArrayRowSeparator = punctuation.Length >= 6 ? punctuation[5] : ';',
                HeaderCodes = codes.Length == 10 && codes[0] == '&' ? codes[1..] : language.HeaderCodes,
            };
        }

        if (formats is not null)
        {
            if (formats.Length != ExcelNumberFormat.BuiltInCount)
            {
                throw new ExcelFormatException($"The FRMT resource has {formats.Length} formats, not {ExcelNumberFormat.BuiltInCount}.");
            }

            language = language with { BuiltInFormats = formats };
        }

        return language;
    }

    // The resources a language is read from, and the items it takes from them.
    private const short StringsId = 256, NamesId = 257, ErrorsId = 259, FormatWordsId = 261, FormatCharactersId = 484, BuiltInFormatsId = 256;
    // Indices into STR# 256's items, counting from 0 (the spec's items 30, 116, 119 and 121).
    private const int BuiltInNamesIndex = 29, R1C1LettersIndex = 115, HeaderCodesIndex = 118, ArrayPunctuationIndex = 120;
    private const int FormatYearIndex = 16, FormatDayIndex = 18, FormatSecondIndex = 21;

    // STR# 257 lists TRUE and FALSE, then every function by number but those two (34 and 35).
    private static string?[] FunctionNamesFromList(string[] list)
    {
        const int logicals = 2;
        var names = new string?[Math.Max(list.Length, (int)FunctionNumber.True + logicals)];
        for (int i = 0; i < list.Length; i++)
        {
            int number = i < logicals ? (int)FunctionNumber.True + i
                : i - logicals < (int)FunctionNumber.True ? i - logicals : i;
            names[number] = list[i];
        }

        return names;
    }

    // A STR# resource: a count, then that many strings, each a length byte and its Mac Roman text.
    private static string[] ReadStringList(ReadOnlySpan<byte> data)
    {
        if (data.Length < 2)
        {
            throw new ExcelFormatException("A string list is at least two bytes long.");
        }

        var list = new string[BinaryPrimitives.ReadUInt16BigEndian(data)];
        int p = 2;
        for (int i = 0; i < list.Length; i++)
        {
            if (p >= data.Length || p + 1 + data[p] > data.Length)
            {
                throw new ExcelFormatException("A string list runs past the end of its resource.");
            }

            list[i] = MacText.GetString(data.Slice(p + 1, data[p]));
            p += 1 + data[p];
        }

        return list;
    }

    private static readonly ExcelError[] s_errors =
    [
        ExcelError.Null, ExcelError.DivideByZero, ExcelError.Value, ExcelError.Reference, ExcelError.Name,
        ExcelError.Number, ExcelError.NotAvailable,
    ];

    private static int ErrorIndex(ExcelError error) => Array.IndexOf(s_errors, error);

    private FunctionIndex Index => _index ??= new FunctionIndex(this);

    // Function numbers by name: this language's names, and the English name of any function it does not name.
    private sealed class FunctionIndex
    {
        private readonly Dictionary<string, int>.AlternateLookup<ReadOnlySpan<char>> _lookup;

        public FunctionIndex(ExcelLanguage language)
        {
            var byName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int number = 0; number <= ExcelFunctions.MaxNumber; number++)
            {
                if (language.FunctionName(number) is { } name && number != (int)FunctionNumber.True && number != (int)FunctionNumber.False)
                {
                    byName.TryAdd(name, number);
                }
            }

            byName.TryAdd(language.True, (int)FunctionNumber.True);
            byName.TryAdd(language.False, (int)FunctionNumber.False);
            _lookup = byName.GetAlternateLookup<ReadOnlySpan<char>>();
        }

        public bool TryGetValue(ReadOnlySpan<char> name, out int number) => _lookup.TryGetValue(name, out number);
    }

}
