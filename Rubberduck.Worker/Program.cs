using System;
using System.Data;
using System.Data.Common;
using System.Data.Odbc;
using System.Data.OleDb;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Text;

namespace Rubberduck.Worker
{
    /// <summary>
    /// Helper process of one Office process: it connects to the pipe the add-in created, answers one request at a time and ends
    /// when the pipe closes. Request: operation, argument count, arguments. Reply: success flag, text.
    /// Connection strings only travel through the pipe; nothing is stored or logged.
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            if (args.Length != 1)
            {
                return 2;
            }
            try
            {
                using (var pipe = new NamedPipeClientStream(".", args[0], PipeDirection.InOut, PipeOptions.None))
                using (var reader = new BinaryReader(pipe, Encoding.UTF8))
                using (var writer = new BinaryWriter(pipe, Encoding.UTF8))
                {
                    pipe.Connect(10000);
                    while (true)
                    {
                        var operation = reader.ReadString();
                        var arguments = Enumerable.Range(0, reader.ReadInt32()).Select(_ => reader.ReadString()).ToArray();
                        string reply;
                        var success = true;
                        try
                        {
                            reply = Execute(operation, arguments);
                        }
                        catch (Exception exception)
                        {
                            success = false;
                            reply = exception.Message;
                        }
                        writer.Write(success);
                        writer.Write(reply);
                        writer.Flush();
                    }
                }
            }
            catch (IOException)
            {
                return 0; // the add-in closed the pipe, or its process ended
            }
            catch (TimeoutException)
            {
                return 1;
            }
        }

        private static string Execute(string operation, string[] a)
        {
            switch (operation)
            {
                case "ping": return "pong";
                case "ai": return Ai.Ask(a);
                case "schema": return Schema(a[0]);
                case "query": return Query(a[0], a[1], int.Parse(a[2]));
                case "duplicates": return DuplicateCode.Find(a);
                default: throw new ArgumentException("Unknown operation.");
            }
        }

        private static DbConnection Open(string connectionString)
        {
            DbConnection connection;
            if (connectionString.IndexOf("Provider=", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                connection = new OleDbConnection(connectionString);
            }
            else
            {
                connection = new OdbcConnection(connectionString.StartsWith("ODBC;", StringComparison.OrdinalIgnoreCase) ? connectionString.Substring(5) : connectionString);
            }
            connection.Open();
            return connection;
        }

        private static string Schema(string connectionString)
        {
            using (var connection = Open(connectionString))
            {
                var text = new StringBuilder("Table\tColumn\tType\r\n");
                foreach (var row in connection.GetSchema("Columns").Rows.Cast<DataRow>())
                {
                    var type = row.Table.Columns.Contains("TYPE_NAME") ? row["TYPE_NAME"] : row["DATA_TYPE"];
                    text.Append($"{row["TABLE_NAME"]}\t{row["COLUMN_NAME"]}\t{type}\r\n");
                }
                return text.ToString();
            }
        }

        /// <summary>Runs a query in a transaction that is always rolled back.</summary>
        private static string Query(string connectionString, string sql, int maximum)
        {
            using (var connection = Open(connectionString))
            using (var transaction = connection.BeginTransaction())
            using (var command = connection.CreateCommand())
            {
                command.Transaction = transaction;
                command.CommandText = sql;
                var text = new StringBuilder();
                using (var reader = command.ExecuteReader())
                {
                    text.Append(string.Join("\t", Enumerable.Range(0, reader.FieldCount).Select(reader.GetName)) + "\r\n");
                    for (var rows = 0; rows < maximum && reader.Read(); rows++)
                    {
                        text.Append(string.Join("\t", Enumerable.Range(0, reader.FieldCount)
                            .Select(i => Convert.ToString(reader.GetValue(i)).Replace('\t', ' ').Replace("\r\n", " ").Replace('\n', ' '))) + "\r\n");
                    }
                }
                transaction.Rollback();
                return text.ToString();
            }
        }
    }
}
