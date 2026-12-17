using System.ComponentModel.DataAnnotations;
using System.Text.Json.Serialization;

namespace MicroserviceSongControllerV5.DTOs;

/// <summary>
/// Payload accepted by <c>PUT /api/Song/{id}</c> to update an existing song.
/// The record is identified ONLY by the <c>id</c> route parameter (ID_SONG).
/// ID_SONG is intentionally NOT part of this DTO, so it can never be modified by the client.
/// </summary>
public class SongUpdateDto
{
    /// <summary>
    /// New name of the song (column SONG_NAME, varchar(50), required).
    /// </summary>
    [Required(ErrorMessage = "SONG_NAME is required.")]
    [StringLength(50, ErrorMessage = "SONG_NAME cannot exceed 50 characters.")]
    [JsonPropertyName("SONG_NAME")]
    public string SongName { get; set; } = string.Empty;

    /// <summary>
    /// New path of the audio file (column SONG_PATH, varchar(255), required).
    /// </summary>
    [Required(ErrorMessage = "SONG_PATH is required.")]
    [StringLength(255, ErrorMessage = "SONG_PATH cannot exceed 255 characters.")]
    [JsonPropertyName("SONG_PATH")]
    public string SongPath { get; set; } = string.Empty;

    /// <summary>
    /// New number of plays (column PLAYS, int NULL).
    /// </summary>
    [Range(0, int.MaxValue, ErrorMessage = "PLAYS cannot be negative.")]
    [JsonPropertyName("PLAYS")]
    public int? Plays { get; set; }
}
