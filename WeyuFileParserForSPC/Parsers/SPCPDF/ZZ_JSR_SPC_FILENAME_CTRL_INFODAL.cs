using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Controls;
using WeyuSPCService;
using WeyuFileParserForSPC.Parsers.SPCPDF;
using System.Transactions;

namespace WeyuFileParserForSPC.Parsers.SPCPDF
{
    internal class ZZ_JSR_SPC_FILENAME_CTRL_INFODAL
    {
        private string StrConn = string.Empty;
        protected internal ZZ_JSR_SPC_FILENAME_CTRL_INFODAL() 
        {
            StrConn = ConfigurationManager.ConnectionStrings["WeYuConnection_QC"].ToString();
        }

        protected internal DataTable Get_CTRL_NAME(ZZ_JSR_SPC_FILENAME_CTRL_INFOModel model, LogEntry log) 
        {
            DataTable dt = new DataTable();
            try
            {
                string StrSelect = string.Format(@"SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO
                                        where EQP_NAME=@EQP_NAME AND SPC_GROUP_NAME=@SPC_GROUP_NAME 
                                        AND CTRL_NAME LIKE N'{0} um-{1}%' ORDER BY ZZ_JSR_SPC_FILENAME_CTRL_INFO_SID", model.CTRL_NAME, model.StrIMF);
                using (SqlConnection Con = new SqlConnection(StrConn)) 
                {
                    Con.Open();
                    using (SqlTransaction Tran = Con.BeginTransaction()) 
                    {
                        try
                        {
                            using (SqlDataAdapter da = new SqlDataAdapter(StrSelect,Con)) 
                            {
                                da.SelectCommand.Transaction = Tran;
                                da.SelectCommand.Parameters.Add(new SqlParameter("EQP_NAME", model.EQP_NAME));
                                da.SelectCommand.Parameters.Add(new SqlParameter("SPC_GROUP_NAME", model.SPC_GROUP_NAME));
                                da.Fill(dt);
                            }
                            Tran.Commit();
                        }
                        catch (Exception ex) 
                        {
                            Tran.Rollback();
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $@"{ex.Message.ToString()}",
                                Type = LogType.Error
                            });
                        }
                    }
                    Con.Close();
                    Con.Dispose();
                }
                return dt;
            }
            catch (Exception ex) 
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $@"{ex.Message.ToString()}",
                    Type = LogType.Error
                });
                throw;
            }
        }





    }
}
