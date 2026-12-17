using MicroserviceSongControllerV5.DTOs;
using MicroserviceSongControllerV5.Interfaces;
using Microsoft.AspNetCore.Mvc;

namespace MicroserviceSongControllerV5.Controllers;

/// <summary>
/// REST controller that exposes CRUD operations over the existing table TBL_SONG.
/// It only handles HTTP concerns (status codes, routing, response shape):
/// every database operation is delegated to <see cref="IServicio"/>.
/// </summary>
[ApiController]
[Route("api/[controller]")]
[Produces("application/json")]
public class SongController : ControllerBase
{
    private readonly IServicio _servicio;

    // Constructor injection: the DI container resolves IServicio -> Servicio (registered as Scoped).
    // The controller has no reference to SongDbContext or EF Core.
    public SongController(IServicio servicio)
    {
        _servicio = servicio;
    }

    /// <summary>
    /// Retrieves all songs from TBL_SONG.
    /// </summary>
    /// <returns>A collection of songs.</returns>
    /// <response code="200">Returns the list of songs (may be empty).</response>
    [HttpGet]
    [ProducesResponseType(typeof(IReadOnlyList<SongResponseDto>), StatusCodes.Status200OK)]
    public async Task<ActionResult<IReadOnlyList<SongResponseDto>>> GetAll(CancellationToken cancellationToken)
    {
        var songs = await _servicio.GetAllAsync(cancellationToken);
        return Ok(songs);
    }

    /// <summary>
    /// Retrieves a single song by its identifier (ID_SONG).
    /// </summary>
    /// <param name="id">The ID_SONG of the song.</param>
    /// <response code="200">Returns the song.</response>
    /// <response code="404">No song exists with the given ID_SONG.</response>
    [HttpGet("{id:int}")]
    [ProducesResponseType(typeof(SongResponseDto), StatusCodes.Status200OK)]
    [ProducesResponseType(typeof(ProblemDetails), StatusCodes.Status404NotFound)]
    public async Task<ActionResult<SongResponseDto>> GetById(int id, CancellationToken cancellationToken)
    {
        var song = await _servicio.GetByIdAsync(id, cancellationToken);
        if (song is null)
        {
            return NotFoundProblem(id);
        }

        return Ok(song);
    }

    /// <summary>
    /// Creates a new song. ID_SONG is generated automatically by SQL Server (IDENTITY(1,1)).
    /// </summary>
    /// <param name="dto">SONG_NAME, SONG_PATH and optionally PLAYS. ID_SONG must not be sent.</param>
    /// <response code="201">Song created. The response body includes the generated ID_SONG.</response>
    /// <response code="400">The request body is invalid.</response>
    [HttpPost]
    [ProducesResponseType(typeof(SongResponseDto), StatusCodes.Status201Created)]
    [ProducesResponseType(typeof(ValidationProblemDetails), StatusCodes.Status400BadRequest)]
    public async Task<ActionResult<SongResponseDto>> Create([FromBody] SongCreateDto dto, CancellationToken cancellationToken)
    {
        // The service inserts the entity without ID_SONG; SQL Server generates it and
        // the returned DTO contains the new ID_SONG.
        var created = await _servicio.CreateAsync(dto, cancellationToken);

        // 201 Created with the Location header pointing to GET /api/Song/{generatedId}.
        return CreatedAtAction(nameof(GetById), new { id = created.IdSong }, created);
    }

    /// <summary>
    /// Updates an existing song. The identifier is taken from the URL and ID_SONG is never modified.
    /// </summary>
    /// <param name="id">The ID_SONG of the song to update.</param>
    /// <param name="dto">The new values for SONG_NAME, SONG_PATH and PLAYS.</param>
    /// <response code="204">Song updated successfully.</response>
    /// <response code="400">The request body is invalid.</response>
    /// <response code="404">No song exists with the given ID_SONG (no record is inserted).</response>
    [HttpPut("{id:int}")]
    [ProducesResponseType(StatusCodes.Status204NoContent)]
    [ProducesResponseType(typeof(ValidationProblemDetails), StatusCodes.Status400BadRequest)]
    [ProducesResponseType(typeof(ProblemDetails), StatusCodes.Status404NotFound)]
    public async Task<IActionResult> Update(int id, [FromBody] SongUpdateDto dto, CancellationToken cancellationToken)
    {
        var updated = await _servicio.UpdateAsync(id, dto, cancellationToken);
        if (!updated)
        {
            return NotFoundProblem(id);
        }

        return NoContent();
    }

    /// <summary>
    /// Deletes a song by its identifier (ID_SONG).
    /// </summary>
    /// <param name="id">The ID_SONG of the song to delete.</param>
    /// <response code="204">Song deleted successfully.</response>
    /// <response code="404">No song exists with the given ID_SONG.</response>
    [HttpDelete("{id:int}")]
    [ProducesResponseType(StatusCodes.Status204NoContent)]
    [ProducesResponseType(typeof(ProblemDetails), StatusCodes.Status404NotFound)]
    public async Task<IActionResult> Delete(int id, CancellationToken cancellationToken)
    {
        var deleted = await _servicio.DeleteAsync(id, cancellationToken);
        if (!deleted)
        {
            return NotFoundProblem(id);
        }

        return NoContent();
    }

    /// <summary>
    /// Builds a consistent 404 ProblemDetails response for a missing song.
    /// </summary>
    private NotFoundObjectResult NotFoundProblem(int id) => NotFound(new ProblemDetails
    {
        Status = StatusCodes.Status404NotFound,
        Title = "Song not found",
        Detail = $"No song was found with ID_SONG {id}.",
        Instance = HttpContext.Request.Path
    });
}
