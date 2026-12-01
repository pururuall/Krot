using System.Collections.Generic;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.SolidWorks
{
    public interface ISwAssemblyReader
    {
        bool TryGetActiveAssemblyInfo(out string assemblyName, out string configurationName, out string errorMessage);
        SwAssemblyReadResult ReadActiveAssembly(ComparisonOptions options);
        int SelectComponents(IEnumerable<string> componentIds, out string errorMessage);
        void ReleaseConnection();
    }
}
