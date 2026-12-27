using MedyaStudyosu.Services;
using MedyaStudyosu.Tests.Infrastructure;
using Xunit;

namespace MedyaStudyosu.Tests.Tests;

[Collection("FfmpegIntegration")]
[Trait("Category", "Integration")]
public sealed class AudioIntegrationTests
{
    private readonly TestMediaFixture _fx;

    public AudioIntegrationTests(TestMediaFixture fx) => _fx = fx;

    [Theory]
    [InlineData("mp3", "mp3")]
    [InlineData("m4a", "aac")]
    [InlineData("opus", "opus")]
    [InlineData("ogg", "vorbis")]
    [InlineData("flac", "flac")]
    [InlineData("wav", "pcm_s16le")]
    public async Task AudioConvert_WavToAllFormats_PassesIntegrityAndDuration(string targetFmt, string expectedCodec)
    {
        using var ws = new TestWorkspace(_fx, $"AudConv_{targetFmt}");
        var (src, hash) = await ws.RegisterSourceAsync(_fx.SampleAudioWav);
        var srcProbe = await ws.Verifier.ProbeJsonAsync(_fx.SampleAudioWav);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "audio",
            TargetFormat = targetFmt,
            AudioBitrate = "128k",
        });

        Assert.True(job.Status == "completed", job.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleAudioWav, hash, job.OutputPath!);

        var outProbe = await ws.Verifier.ProbeJsonAsync(job.OutputPath!);
        Assert.False(outProbe.HasVideo);
        Assert.True(outProbe.HasAudio);
        Assert.Equal(expectedCodec, outProbe.AudioCodec);
        Assert.Equal(2, outProbe.Channels);
        Assert.True(Math.Abs((outProbe.DurationSec ?? 0) - (srcProbe.DurationSec ?? 0)) <= 0.2,
            $"Duration drift too large: out={outProbe.DurationSec}, src={srcProbe.DurationSec}");

        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task AudioCompress_HighBitrateSources_AreStrictlySmaller()
    {
        using var ws = new TestWorkspace(_fx, nameof(AudioCompress_HighBitrateSources_AreStrictlySmaller));

        // WAV -> MP3 128k
        var (wavSrc, wavHash) = await ws.RegisterSourceAsync(_fx.HighBitrateAudioWav);
        var j1 = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { wavSrc.FileId },
            Category = "audio",
            TargetFormat = "mp3",
            AudioBitrate = "128k",
        });
        Assert.True(j1.Status == "completed", j1.Error);
        ws.Verifier.VerifyFileAndSize(_fx.HighBitrateAudioWav, wavHash, j1.OutputPath!, expectSmallerThanSource: true);
        await ws.Verifier.VerifyFullDecodeAsync(j1.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(j1.OutputPath!);

        // MP3 320k -> Opus 96k
        var (mp3Src, mp3Hash) = await ws.RegisterSourceAsync(_fx.HighBitrateAudioMp3);
        var j2 = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { mp3Src.FileId },
            Category = "audio",
            TargetFormat = "opus",
            AudioBitrate = "96k",
        });
        Assert.True(j2.Status == "completed", j2.Error);
        ws.Verifier.VerifyFileAndSize(_fx.HighBitrateAudioMp3, mp3Hash, j2.OutputPath!, expectSmallerThanSource: true);
        await ws.Verifier.VerifyFullDecodeAsync(j2.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(j2.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task AudioExtract_Mono_SampleRate_And_Concat()
    {
        using var ws = new TestWorkspace(_fx, nameof(AudioExtract_Mono_SampleRate_And_Concat));

        // Extract audio from video
        var (vidSrc, vidHash) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);
        var jExt = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { vidSrc.FileId },
            Category = "audio",
            TargetFormat = "mp3",
            AudioBitrate = "128k",
            AudioChannels = "1",
            SampleRate = 22050,
        });
        Assert.True(jExt.Status == "completed", jExt.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, vidHash, jExt.OutputPath!);
        var pExt = await ws.Verifier.ProbeJsonAsync(jExt.OutputPath!);
        Assert.Equal(1, pExt.Channels);
        Assert.Equal(22050, pExt.SampleRate);
        await ws.Verifier.VerifyFullDecodeAsync(jExt.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(jExt.OutputPath!);

        // Audio concat (2x 2.5s -> ~5.0s)
        var (a1, _) = await ws.RegisterSourceAsync(_fx.SampleAudioWav);
        var (a2, _) = await ws.RegisterSourceAsync(_fx.SampleAudioMp3);
        var jConcat = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { a1.FileId, a2.FileId },
            Category = "audio",
            Operation = "audio_concat",
            TargetFormat = "mp3",
            AudioBitrate = "128k",
        });
        Assert.True(jConcat.Status == "completed", jConcat.Error);
        var pConcat = await ws.Verifier.ProbeJsonAsync(jConcat.OutputPath!);
        Assert.True(Math.Abs((pConcat.DurationSec ?? 0) - 5.0) <= 0.3, $"Expected ~5.0s, got {pConcat.DurationSec}");
        await ws.Verifier.VerifyFullDecodeAsync(jConcat.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(jConcat.OutputPath!);

        ws.Succeeded = true;
    }
}
