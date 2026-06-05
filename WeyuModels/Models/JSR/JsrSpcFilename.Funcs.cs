using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    
    public partial class JsrSpcFilename : BaseModel
    {
        public static JsrSpcFilename GetSPCFileInfo(string spcGroupName,string spcFileName)
        { 
            WeyuDBContext dBContext = WeyuDBContext.CretaeInstance();
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE";
            var spcFile = dBContext.QueryModel<JsrSpcFilename>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = spcFileName });
            return spcFile;
        }
        public static List<JsrSpcFilename> GetSPCFileInfos(string spcGroupName, string spcFileNameFirstPart)
        {
            WeyuDBContext dBContext = WeyuDBContext.CretaeInstance();
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME LIKE @SPCFILE AND SPC_FILE_NAME NOT LIKE '%TEST%' ORDER BY LEN(SPC_FILE_NAME), SPC_FILE_NAME";
            var spcFiles = dBContext.QueryModels<JsrSpcFilename>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = "%" + spcFileNameFirstPart + "%" });
            return spcFiles;
        }
    }
}
