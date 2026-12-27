using System.Text.Json;

namespace MedyaStudyosu.Tests.Infrastructure;

public sealed record QualityThreshold(double MinSsim, double MinPsnrDb);

public static class QualityThresholds
{
    private static readonly Lazy<Dictionary<string, QualityThreshold>> Profiles = new(Load);

    public static QualityThreshold Get(string profileKey)
    {
        if (Profiles.Value.TryGetValue(profileKey, out var th))
            return th;
        throw new KeyNotFoundException($"Quality threshold profile not found: '{profileKey}'");
    }

    private static Dictionary<string, QualityThreshold> Load()
    {
        var path = Path.Combine(AppContext.BaseDirectory, "QualityThresholds.json");
        if (!File.Exists(path))
            throw new FileNotFoundException("QualityThresholds.json not found next to test assembly.", path);

        var json = File.ReadAllText(path);
        using var doc = JsonDocument.Parse(json);
        var map = new Dictionary<string, QualityThreshold>(StringComparer.OrdinalIgnoreCase);
        foreach (var prop in doc.RootElement.GetProperty("profiles").EnumerateObject())
        {
            var minSsim = prop.Value.GetProperty("minSsim").GetDouble();
            var minPsnr = prop.Value.GetProperty("minPsnrDb").GetDouble();
            map[prop.Name] = new QualityThreshold(minSsim, minPsnr);
        }
        return map;
    }
}
