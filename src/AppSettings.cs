using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace NumeradorWord
{
    /// <summary>
    /// Preferências de numeração lembradas entre execuções, gravadas como "chave=valor" em %APPDATA%.
    /// Arquivo ausente, ilegível ou com valores inválidos resulta nos padrões.
    /// </summary>
    public class AppSettings
    {
        public bool Remember { get; set; }
        public NumberingMode Mode { get; set; }
        public NumberPosition Position { get; set; }
        public HorizontalAlign Alignment { get; set; }
        public NumberFormatStyle FormatStyle { get; set; }
        public string CustomPrefix { get; set; }
        public string CustomSuffix { get; set; }
        public string FontName { get; set; }
        public int FontSize { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }

        public AppSettings()
        {
            var defaults = new NumberingOptions();
            Remember = true;
            Mode = defaults.Mode;
            Position = defaults.Position;
            Alignment = defaults.Alignment;
            FormatStyle = defaults.FormatStyle;
            CustomPrefix = defaults.CustomPrefix;
            CustomSuffix = defaults.CustomSuffix;
            FontName = defaults.FontName;
            FontSize = (int)defaults.FontSize;
            Bold = defaults.Bold;
            Italic = defaults.Italic;
        }

        public static string DefaultPath
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "NumeradorWord",
                    "preferencias.ini");
            }
        }

        public static AppSettings Load(string path)
        {
            var settings = new AppSettings();
            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                if (!File.Exists(path)) return settings;
                foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
                {
                    int eq = line.IndexOf('=');
                    if (eq > 0) values[line.Substring(0, eq).Trim()] = line.Substring(eq + 1);
                }
            }
            catch (Exception)
            {
                return settings;
            }

            settings.Remember = ReadBool(values, "Remember", settings.Remember);
            if (!settings.Remember) return new AppSettings { Remember = false };

            settings.Mode = ReadEnum(values, "Mode", settings.Mode);
            settings.Position = ReadEnum(values, "Position", settings.Position);
            settings.Alignment = ReadEnum(values, "Alignment", settings.Alignment);
            settings.FormatStyle = ReadEnum(values, "FormatStyle", settings.FormatStyle);
            settings.Bold = ReadBool(values, "Bold", settings.Bold);
            settings.Italic = ReadBool(values, "Italic", settings.Italic);

            string text;
            if (values.TryGetValue("CustomPrefix", out text)) settings.CustomPrefix = text;
            if (values.TryGetValue("CustomSuffix", out text)) settings.CustomSuffix = text;
            if (values.TryGetValue("FontName", out text) && text.Length > 0) settings.FontName = text;

            int size;
            if (values.TryGetValue("FontSize", out text) &&
                int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out size))
            {
                settings.FontSize = size;
            }
            return settings;
        }

        /// <summary>Grava as preferências. Falhas de disco são ignoradas: não devem impedir o fechamento do app.</summary>
        public void Save(string path)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                File.WriteAllLines(path, new[]
                {
                    "Remember=" + Remember,
                    "Mode=" + Mode,
                    "Position=" + Position,
                    "Alignment=" + Alignment,
                    "FormatStyle=" + FormatStyle,
                    "CustomPrefix=" + CustomPrefix,
                    "CustomSuffix=" + CustomSuffix,
                    "FontName=" + FontName,
                    "FontSize=" + FontSize.ToString(CultureInfo.InvariantCulture),
                    "Bold=" + Bold,
                    "Italic=" + Italic
                }, Encoding.UTF8);
            }
            catch (Exception)
            {
            }
        }

        private static bool ReadBool(Dictionary<string, string> values, string key, bool fallback)
        {
            string text;
            bool parsed;
            return values.TryGetValue(key, out text) && bool.TryParse(text, out parsed) ? parsed : fallback;
        }

        private static T ReadEnum<T>(Dictionary<string, string> values, string key, T fallback) where T : struct
        {
            string text;
            T parsed;
            return values.TryGetValue(key, out text) && Enum.TryParse(text, true, out parsed) && Enum.IsDefined(typeof(T), parsed)
                ? parsed
                : fallback;
        }
    }
}
