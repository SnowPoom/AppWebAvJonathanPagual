using MicroserviceSongControllerV5.Models;
using Microsoft.EntityFrameworkCore;

namespace MicroserviceSongControllerV5.Data;

/// <summary>
/// Entity Framework Core context for the existing database <c>BDD_PoliMusic_Song</c>.
/// The database and the table <c>TBL_SONG</c> already exist: this context only MAPS them,
/// it never creates, migrates or modifies the schema.
/// </summary>
public class SongDbContext : DbContext
{
    public SongDbContext(DbContextOptions<SongDbContext> options) : base(options)
    {
    }

    /// <summary>
    /// Represents the existing table <c>TBL_SONG</c>.
    /// </summary>
    public DbSet<Song> Songs => Set<Song>();

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        base.OnModelCreating(modelBuilder);

        // Fluent API mapping: entity -> existing table TBL_SONG.
        modelBuilder.Entity<Song>(entity =>
        {
            // The table already exists in SQL Server; no migration is generated for it.
            entity.ToTable("TBL_SONG");

            // Primary key: PK_TBL_SONG on ID_SONG.
            entity.HasKey(e => e.IdSong).HasName("PK_TBL_SONG");

            // ID_SONG: int IDENTITY(1,1).
            // ValueGeneratedOnAdd() tells EF Core that SQL Server generates the value on INSERT,
            // so EF Core:
            //   - excludes ID_SONG from the INSERT statement,
            //   - reads the generated value back after SaveChanges(),
            //   - excludes ID_SONG from the SET clause of any UPDATE,
            //   - never lets the application assign it manually.
            // UseIdentityColumn(1, 1) explicitly configures the SQL Server IDENTITY(1,1) seed/increment.
            entity.Property(e => e.IdSong)
                .HasColumnName("ID_SONG")
                .HasColumnType("int")
                .ValueGeneratedOnAdd()
                .UseIdentityColumn(1, 1);

            // SONG_NAME: varchar(50) NOT NULL.
            entity.Property(e => e.SongName)
                .HasColumnName("SONG_NAME")
                .HasColumnType("varchar(50)")
                .HasMaxLength(50)
                .IsRequired();

            // SONG_PATH: varchar(255) NOT NULL.
            entity.Property(e => e.SongPath)
                .HasColumnName("SONG_PATH")
                .HasColumnType("varchar(255)")
                .HasMaxLength(255)
                .IsRequired();

            // PLAYS: int NULL.
            entity.Property(e => e.Plays)
                .HasColumnName("PLAYS")
                .HasColumnType("int")
                .IsRequired(false);
        });
    }
}
