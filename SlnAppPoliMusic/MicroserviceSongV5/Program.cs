using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;
using Microsoft.EntityFrameworkCore;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddDbContext<SongDb>(o =>
    o.UseSqlServer(builder.Configuration.GetConnectionString("SongDb")));
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

var app = builder.Build();

app.UseSwagger();
app.UseSwaggerUI();

var songs = app.MapGroup("/songs");

songs.MapGet("", async (SongDb db) =>
    await db.Songs.AsNoTracking().ToListAsync());

songs.MapGet("/{id}", async (int id, SongDb db) =>
    await db.Songs.FindAsync(id) is Song song ? Results.Ok(song) : Results.NotFound());

songs.MapPost("", async (SongInput input, SongDb db) =>
{
    var song = new Song { SongName = input.SongName, SongPath = input.SongPath, Plays = input.Plays };
    db.Songs.Add(song);
    await db.SaveChangesAsync();
    return Results.Created($"/songs/{song.IdSong}", song);
});

songs.MapPut("/{id}", async (int id, SongInput input, SongDb db) =>
{
    var song = await db.Songs.FindAsync(id);
    if (song is null) return Results.NotFound();
    song.SongName = input.SongName;
    song.SongPath = input.SongPath;
    song.Plays = input.Plays;
    await db.SaveChangesAsync();
    return Results.NoContent();
});

songs.MapDelete("/{id}", async (int id, SongDb db) =>
{
    var song = await db.Songs.FindAsync(id);
    if (song is null) return Results.NotFound();
    db.Songs.Remove(song);
    await db.SaveChangesAsync();
    return Results.NoContent();
});

app.Run();

[Table("TBL_SONG")]
public class Song
{
    [Key, Column("ID_SONG"), DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    public int IdSong { get; set; }

    [Column("SONG_NAME", TypeName = "varchar(50)")]
    public string SongName { get; set; } = "";

    [Column("SONG_PATH", TypeName = "varchar(255)")]
    public string SongPath { get; set; } = "";

    [Column("PLAYS")]
    public int? Plays { get; set; }
}

public record SongInput(string SongName, string SongPath, int? Plays);

public class SongDb(DbContextOptions<SongDb> options) : DbContext(options)
{
    public DbSet<Song> Songs => Set<Song>();
}
