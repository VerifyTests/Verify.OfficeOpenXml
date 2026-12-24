public static class ModuleInitializer
{
    #region enable

    [ModuleInitializer]
    public static void Initialize() =>
        VerifyOfficeOpenXml.Initialize();

    #endregion

    // No rendering backend is referenced here, so these pin nothing today. They are set anyway so
    // that referencing one later cannot quietly start rendering from the machine's fonts, or on the
    // machine's paper.
    [ModuleInitializer]
    public static void InitializeRendering()
    {
        VerifyOfficeOpenXml.FontDirectory = ProjectFiles.ProjectDirectory + ".." + "Fonts";
        VerifyOfficeOpenXml.UseLetterPageSize = false;
    }

    [ModuleInitializer]
    public static void InitializeOther()
    {
        VerifierSettings.AddExtraSettings(_ => _.OmitTrailingIndentSpace = true);
        VerifierSettings.Inline(maxLines: 10, applyMaxLinesToExisting: true);
        VerifierSettings.InitializePlugins();
    }
}