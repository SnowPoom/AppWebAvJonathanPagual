using System.Text.Json.Serialization;

namespace MicroserviceSongControllerV5.DTOs;

/// <summary>
/// Payload returned by the API for every song.
/// This is the ONLY DTO that exposes ID_SONG, and it is read-only for clients.
/// </summary>
public class SongResponseDto
{
    /// <summary>
    /// Auto-generated identifier (column ID_SONG, IDENTITY(1,1)).
    /// </summary>
    [JsonPropertyName("ID_SONG")]
    public int IdSong { get; set; }

    /// <summary>
    /// Name of the song (column SONG_NAME).
    /// </summary>
    [JsonPropertyName("SONG_NAME")]
    public string SongName { get; set; } = string.Empty;

    /// <summary>
    /// Path of the audio file (column SONG_PATH).
    /// </summary>
    [JsonPropertyName("SONG_PATH")]
    public string SongPath { get; set; } = string.Empty;

    /// <summary>
    /// Number of plays (column PLAYS).
    /// </summary>
    [JsonPropertyName("PLAYS")]
    public int? Plays { get; set; }
}
