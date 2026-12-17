using MicroserviceSongControllerV5.Data;
using MicroserviceSongControllerV5.DTOs;
using MicroserviceSongControllerV5.Exceptions;
using MicroserviceSongControllerV5.Interfaces;
using MicroserviceSongControllerV5.Models;
using Microsoft.EntityFrameworkCore;

namespace MicroserviceSongControllerV5.Services;

/// <summary>
/// Implementation of <see cref="IServicio"/>.
/// Contains ALL database access and business logic for <c>TBL_SONG</c>;
/// the controller only translates HTTP requests/responses to/from this service.
/// </summary>
public class Servicio : IServicio
{
    private readonly SongDbContext _context;
    private readonly ILogger<Servicio> _logger;

    // Constructor injection: the DbContext is provided by the DI container (AddDbContext, scoped).
    public Servicio(SongDbContext context, ILogger<Servicio> logger)
    {
        _context = context;
        _logger = logger;
    }

    /// <inheritdoc />
    public async Task<IReadOnlyList<SongResponseDto>> GetAllAsync(CancellationToken cancellationToken = default)
    {
        // AsNoTracking(): read-only query, EF Core does not keep the entities in the change tracker.
        // The projection selects only the mapped columns and builds the DTO directly in SQL.
        return await _context.Songs
            .AsNoTracking()
            .OrderBy(song => song.IdSong)
            .Select(song => new SongResponseDto
            {
                IdSong = song.IdSong,
                SongName = song.SongName,
                SongPath = song.SongPath,
                Plays = song.Plays
            })
            .ToListAsync(cancellationToken);
    }

    /// <inheritdoc />
    public async Task<SongResponseDto?> GetByIdAsync(int id, CancellationToken cancellationToken = default)
    {
        // Filter by the primary key ID_SONG; AsNoTracking because the result is not modified.
        return await _context.Songs
            .AsNoTracking()
            .Where(song => song.IdSong == id)
            .Select(song => new SongResponseDto
            {
                IdSong = song.IdSong,
                SongName = song.SongName,
                SongPath = song.SongPath,
                Plays = song.Plays
            })
            .FirstOrDefaultAsync(cancellationToken);
    }

    /// <inheritdoc />
    public async Task<SongResponseDto> CreateAsync(SongCreateDto dto, CancellationToken cancellationToken = default)
    {
        // ID_SONG is NOT assigned here on purpose: it is an IDENTITY(1,1) column and
        // SQL Server generates it. Because SongDbContext configures it with
        // ValueGeneratedOnAdd()/UseIdentityColumn(1,1), EF Core omits ID_SONG from the
        // generated INSERT statement, so SQL Server never receives an explicit identity value.
        var song = new Song
        {
            SongName = dto.SongName.Trim(),
            SongPath = dto.SongPath.Trim(),
            Plays = dto.Plays
        };

        _context.Songs.Add(song);

        try
        {
            await _context.SaveChangesAsync(cancellationToken);
        }
        catch (DbUpdateException ex)
        {
            // Log the technical detail and throw a neutral exception; the global exception
            // handler turns it into a generic HTTP 500 without leaking SQL Server details.
            _logger.LogError(ex, "Error inserting a new song into TBL_SONG.");
            throw new DataAccessException("The song could not be created.", ex);
        }

        // After SaveChangesAsync(), EF Core has already read back the identity value generated
        // by SQL Server (INSERT ... OUTPUT INSERTED.ID_SONG) and stored it in song.IdSong.
        // Returning the mapped entity therefore includes the generated ID_SONG.
        return ToResponse(song);
    }

    /// <inheritdoc />
    public async Task<bool> UpdateAsync(int id, SongUpdateDto dto, CancellationToken cancellationToken = default)
    {
        // Load the tracked entity identified ONLY by the route identifier (ID_SONG).
        // If it does not exist we return false: we never insert a new record from an UPDATE.
        var song = await _context.Songs.FirstOrDefaultAsync(s => s.IdSong == id, cancellationToken);
        if (song is null)
        {
            return false;
        }

        // Only the editable columns are modified.
        // song.IdSong is intentionally left untouched: the primary key is the identity column
        // and must never change. EF Core also marks it as read-only (store-generated key),
        // so the UPDATE statement only contains SET SONG_NAME, SONG_PATH, PLAYS WHERE ID_SONG = @id.
        song.SongName = dto.SongName.Trim();
        song.SongPath = dto.SongPath.Trim();
        song.Plays = dto.Plays;

        try
        {
            await _context.SaveChangesAsync(cancellationToken);
        }
        catch (DbUpdateConcurrencyException ex)
        {
            // The row was deleted by someone else between the SELECT and the UPDATE.
            _logger.LogWarning(ex, "Song with ID_SONG {IdSong} no longer exists during update.", id);
            return false;
        }
        catch (DbUpdateException ex)
        {
            _logger.LogError(ex, "Error updating song with ID_SONG {IdSong}.", id);
            throw new DataAccessException("The song could not be updated.", ex);
        }

        return true;
    }

    /// <inheritdoc />
    public async Task<bool> DeleteAsync(int id, CancellationToken cancellationToken = default)
    {
        // Locate the record by its primary key ID_SONG.
        var song = await _context.Songs.FirstOrDefaultAsync(s => s.IdSong == id, cancellationToken);
        if (song is null)
        {
            return false;
        }

        _context.Songs.Remove(song);

        try
        {
            await _context.SaveChangesAsync(cancellationToken);
        }
        catch (DbUpdateConcurrencyException ex)
        {
            // The row was already deleted by someone else.
            _logger.LogWarning(ex, "Song with ID_SONG {IdSong} no longer exists during delete.", id);
            return false;
        }
        catch (DbUpdateException ex)
        {
            _logger.LogError(ex, "Error deleting song with ID_SONG {IdSong}.", id);
            throw new DataAccessException("The song could not be deleted.", ex);
        }

        return true;
    }

    /// <summary>
    /// Maps a <see cref="Song"/> entity to its response DTO, exposing the generated ID_SONG.
    /// </summary>
    private static SongResponseDto ToResponse(Song song) => new()
    {
        IdSong = song.IdSong,
        SongName = song.SongName,
        SongPath = song.SongPath,
        Plays = song.Plays
    };
}
