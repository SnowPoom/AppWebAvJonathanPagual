namespace MicroserviceSongControllerV5.Exceptions;

/// <summary>
/// Raised by the service layer when a database write fails.
/// It wraps the original EF Core / SQL Server exception so the controller layer
/// can return a generic HTTP 500 response without exposing database details.
/// </summary>
public class DataAccessException : Exception
{
    public DataAccessException(string message, Exception innerException)
        : base(message, innerException)
    {
    }
}
