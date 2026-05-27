using Npgsql;

namespace CiroServices;

public class ConnectionData
{
    #region Private Fields

    private string _connectionString = String.Empty; 

    #endregion Private Fields

    #region Public Constructors

    public ConnectionData()
    {
    }

    public ConnectionData(string connectionString)
    {
        ConnectionString = connectionString;
    }

    #endregion Public Constructors

    #region Public Properties

    public string ConnectionString
    {
        get => _connectionString;
        set
        {
            _connectionString = value;
            try
            {
                var sqlbuilder = new NpgsqlConnectionStringBuilder(value);
                if (string.IsNullOrEmpty(ConnectionString)) return;
                InitialCatalog = sqlbuilder.Database;
                DataSource = sqlbuilder.Host;
            }
            catch (Exception)
            {
                InitialCatalog = string.Empty;
                DataSource = string.Empty;
            }
        }
    }

    public string DataSource { get; private set; } = string.Empty;
    public string InitialCatalog { get; private set; } = string.Empty;

    #endregion Public Properties
}