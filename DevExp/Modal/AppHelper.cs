using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DevExp.Modal
{
    public static class AppHelper
    {
        public static Dictionary<string, ProtocolFormData> DataMap = new Dictionary<string, ProtocolFormData>();

        public static ProtocolFormData LoadFromDb(string fileName)
        {
            if (DataMap.ContainsKey(fileName))
                return DataMap[fileName];
            return new ProtocolFormData();
        }
        public static void SaveToDb(ProtocolFormData data)
        {
            if (!String.IsNullOrEmpty(data.FileName) &&  !DataMap.ContainsKey(data.FileName))
            {
                DataMap.Add(data.FileName, data);
            }
        }
    }
}