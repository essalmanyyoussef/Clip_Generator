using System;
using System.Configuration;
using System.Data.SqlClient;

namespace ClipCSH
{
    internal class LogRepository
    {
        private readonly string _connString;

        public LogRepository()
        {
            _connString =
                ConfigurationManager
                .ConnectionStrings["LogDb"]
                .ConnectionString;
        }

        public void WriteAccessLog(
            string toolName,
            string toolVersion)
        {
            string host = Environment.MachineName;
            string user = Environment.UserName;
            DateTime now = DateTime.Now;

            using (SqlConnection conn =
                new SqlConnection(_connString))
            {
                conn.Open();

                string checkSql =
                    @"SELECT LogID,
                             ToolVersion,
                             TotalLaunches
                      FROM ToolUsageLog
                      WHERE HostName = @host
                      AND UserName = @user
                      AND ToolName = @tool";

                using (SqlCommand checkCmd =
                    new SqlCommand(checkSql, conn))
                {
                    checkCmd.Parameters.AddWithValue(
                        "@host", host);

                    checkCmd.Parameters.AddWithValue(
                        "@user", user);

                    checkCmd.Parameters.AddWithValue(
                        "@tool", toolName);

                    using (SqlDataReader reader =
                        checkCmd.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            int logId =
                                Convert.ToInt32(
                                    reader["LogID"]);

                            string oldVersion =
                                reader["ToolVersion"]
                                .ToString();

                            int launches =
                                Convert.ToInt32(
                                    reader["TotalLaunches"]);

                            reader.Close();

                            //--------------------------------------------------
                            // VERSION CHANGED
                            //--------------------------------------------------

                            if (!string.Equals(
                                oldVersion,
                                toolVersion,
                                StringComparison.OrdinalIgnoreCase))
                            {
                                string historySql =
                                    @"INSERT INTO ToolVersionHistory
                                      (
                                          HostName,
                                          UserName,
                                          ToolName,
                                          OldVersion,
                                          NewVersion,
                                          ChangeDate
                                      )
                                      VALUES
                                      (
                                          @host,
                                          @user,
                                          @tool,
                                          @oldVersion,
                                          @newVersion,
                                          @date
                                      )";

                                using (SqlCommand historyCmd =
                                    new SqlCommand(
                                        historySql,
                                        conn))
                                {
                                    historyCmd.Parameters.AddWithValue(
                                        "@host", host);

                                    historyCmd.Parameters.AddWithValue(
                                        "@user", user);

                                    historyCmd.Parameters.AddWithValue(
                                        "@tool", toolName);

                                    historyCmd.Parameters.AddWithValue(
                                        "@oldVersion", oldVersion);

                                    historyCmd.Parameters.AddWithValue(
                                        "@newVersion", toolVersion);

                                    historyCmd.Parameters.AddWithValue(
                                        "@date", now);

                                    historyCmd.ExecuteNonQuery();
                                }
                            }

                            //--------------------------------------------------
                            // UPDATE EXISTING USER
                            //--------------------------------------------------

                            string updateSql =
                                @"UPDATE ToolUsageLog
                                  SET LastAccessDate = @date,
                                      ToolVersion = @version,
                                      TotalLaunches = @launches
                                  WHERE LogID = @id";

                            using (SqlCommand updateCmd =
                                new SqlCommand(
                                    updateSql,
                                    conn))
                            {
                                updateCmd.Parameters.AddWithValue(
                                    "@date", now);

                                updateCmd.Parameters.AddWithValue(
                                    "@version", toolVersion);

                                updateCmd.Parameters.AddWithValue(
                                    "@launches",
                                    launches + 1);

                                updateCmd.Parameters.AddWithValue(
                                    "@id", logId);

                                updateCmd.ExecuteNonQuery();
                            }
                        }
                        else
                        {
                            reader.Close();

                            //--------------------------------------------------
                            // FIRST USE
                            //--------------------------------------------------

                            string insertSql =
                                @"INSERT INTO ToolUsageLog
                                  (
                                      HostName,
                                      UserName,
                                      ToolName,
                                      ToolVersion,
                                      FirstAccessDate,
                                      LastAccessDate,
                                      TotalLaunches
                                  )
                                  VALUES
                                  (
                                      @host,
                                      @user,
                                      @tool,
                                      @version,
                                      @date,
                                      @date,
                                      1
                                  )";

                            using (SqlCommand insertCmd =
                                new SqlCommand(
                                    insertSql,
                                    conn))
                            {
                                insertCmd.Parameters.AddWithValue(
                                    "@host", host);

                                insertCmd.Parameters.AddWithValue(
                                    "@user", user);

                                insertCmd.Parameters.AddWithValue(
                                    "@tool", toolName);

                                insertCmd.Parameters.AddWithValue(
                                    "@version", toolVersion);

                                insertCmd.Parameters.AddWithValue(
                                    "@date", now);

                                insertCmd.ExecuteNonQuery();
                            }
                        }
                    }
                }
            }
        }
    }
}