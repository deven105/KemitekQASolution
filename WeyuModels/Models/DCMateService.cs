using Microsoft.Extensions.DependencyInjection;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using WeyuCore_H5.Models;
using WeyuCore_H5.Models.JSR;

namespace WeyuCore_H5.Models.DCMate
{
    public class DCMateService
    {
        private readonly WeyuDBContext _db;

        public DCMateService(WeyuDBContext db)
        {
            _db = db;
        }
        /// <summary>
        /// 產生 DCMateService 類別，並建立資料庫連線。
        /// </summary>
        /// <param name="connectionString">可選的連線字串，若為 null 則使用預設連線字串。如果設定中沒有，則表示為一般連線字串</param>
        public static DCMateService CretaeInstance(string connectionString = null)
        {
            try
            {
                var context = new WeyuDBContext(connectionString);
                return new DCMateService(context);
            }
            catch (Exception ex)
            {
                WeyuLogger<DCMateService>.Error($"初始化 DCMateService 時失敗（來源：{connectionString ?? "預設"}）", ex);
                throw;
            }
        }
        /// <summary>
        /// Create an instance of DCMateService using the connection string or connection name from appsettings.json.
        /// </summary>
        /// <param name="connection"></param>
        /// <returns></returns>
        /// <exception cref="ArgumentException"></exception>
        public DCMateService(string connection)
        {
            if (string.IsNullOrWhiteSpace(connection))
            {
                throw new ArgumentException("Connection cannot be null or empty.", nameof(connection));
            }

            _db = new WeyuDBContext(connection);
        }

        public BasPartNo GetWOBasPartNo(string wo)
        {
            var sql = "SELECT * FROM WOR_MASTER WHERE WO = @WO";
            WorkOrderMaster woMaster= _db.QueryModel<WorkOrderMaster>(sql, new { WO = wo });
            if (woMaster == null) return null;
            sql = "SELECT * FROM BAS_PARTNO WHERE PART_NO = @PartNo";
            var partNo = _db.QueryModel<BasPartNo>(sql, new { PartNo = woMaster.PartNo });
            return partNo;
        }
        public EqpMaster GetEqpMaster(string eqpNo)
        {
            var sql = "SELECT * FROM EQP_MASTER WHERE EQP_NO = @EqpNo";
            var eqp = _db.QueryModel<EqpMaster>(sql, new { EqpNo = eqpNo });
            if (eqp == null) return null;
            return eqp;
        }
         public EqpMaster GetEqpMasterByBookingLot(string lot)
        {
            var sql = "SELECT * FROM EQP_MASTER WHERE BOOKING_LOT = @Lot";
            var eqp = _db.QueryModel<EqpMaster>(sql, new { Lot = lot });
            if (eqp == null) return null;
            return eqp;
        }
        public WorkOrderMaster GetWOByWO(string wo)
        {
            var sql = "SELECT * FROM WOR_MASTER WHERE WO = @WO";
            return _db.QueryModel<WorkOrderMaster>(sql, new { WO = wo });
        }
     
        static int sequence = 0;
        public Decimal GetDBSid()
        {
            int currentSequence = Interlocked.Increment(ref sequence);
            if (currentSequence > 9999)
            {
                Interlocked.Exchange(ref sequence, 0);
                currentSequence = 0;
            }
            string ticks = DateTime.Now.Ticks.ToString();
            if (ticks.Length > 14)
            {
                ticks = ticks.Substring(ticks.Length - 14);
            }
            return Convert.ToDecimal(ticks + currentSequence.ToString("D4"));
        }
        public DateTime GetDBTime()
        {
            string query_String = "select dbo.GET_DATETIME_STRING()";
            DataTable dataTable = _db.GetTable(query_String);
            return Convert.ToDateTime(dataTable.Rows[0][0].ToString());
        }

    }
}
