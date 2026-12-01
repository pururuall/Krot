using System;
using System.Runtime.InteropServices;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwExcelBomChecker.Services.SolidWorks
{
    /// <summary>
    /// Управляет Out-of-Process подключением к запущенному процессу SolidWorks 2024.
    /// </summary>
    public sealed class ActiveSolidWorksConnector : IDisposable
    {
        private const string ProgId = "SldWorks.Application";
        private const int MkEUnavailable = unchecked((int)0x800401E3);
        private const int EAccessDenied = unchecked((int)0x80070005);
        private const int RpcServerUnavailable = unchecked((int)0x800706BA);
        private const int RpcDisconnected = unchecked((int)0x80010108);

        private ISldWorks _swApp;

        public bool TryConnect(out ISldWorks swApp, out string errorMessage)
        {
            errorMessage = string.Empty;

            if (_swApp != null && !IsAlive(_swApp))
            {
                ReleaseConnection();
            }

            if (_swApp == null)
            {
                try
                {
                    object comObj = Marshal.GetActiveObject(ProgId);
                    _swApp = comObj as ISldWorks;
                    if (_swApp == null)
                    {
                        if (comObj != null && Marshal.IsComObject(comObj))
                        {
                            Marshal.ReleaseComObject(comObj);
                        }

                        errorMessage = "Не удалось получить интерфейс ISldWorks из запущенного процесса SolidWorks.";
                        swApp = null;
                        return false;
                    }
                }
                catch (COMException ex) when (ex.HResult == MkEUnavailable)
                {
                    errorMessage = "SolidWorks 2024 не запущен. Откройте сборку в SolidWorks и нажмите «Обновить».";
                    swApp = null;
                    return false;
                }
                catch (COMException ex) when (ex.HResult == EAccessDenied)
                {
                    errorMessage = "Не удалось подключиться к SolidWorks. Убедитесь, что SolidWorks и программа сверки запущены от одного пользователя (без прав администратора).";
                    swApp = null;
                    return false;
                }
                catch (UnauthorizedAccessException)
                {
                    errorMessage = "Не удалось подключиться к SolidWorks. Убедитесь, что SolidWorks и программа сверки запущены от одного пользователя (без прав администратора).";
                    swApp = null;
                    return false;
                }
                catch (Exception ex)
                {
                    errorMessage = $"Ошибка подключения к SolidWorks: {ex.Message}";
                    swApp = null;
                    return false;
                }
            }

            swApp = _swApp;
            return true;
        }

        public bool TryGetActiveAssembly(out ISldWorks swApp, out IModelDoc2 activeDoc, out string errorMessage)
        {
            activeDoc = null;
            if (!TryConnect(out swApp, out errorMessage))
            {
                return false;
            }

            try
            {
                activeDoc = swApp.ActiveDoc as IModelDoc2;
                if (activeDoc == null || activeDoc.GetType() != (int)swDocumentTypes_e.swDocASSEMBLY)
                {
                    errorMessage = "В SolidWorks не открыта сборка.";
                    activeDoc = null;
                    return false;
                }

                return true;
            }
            catch (COMException ex) when (ex.HResult == RpcServerUnavailable || ex.HResult == RpcDisconnected)
            {
                ReleaseConnection();
                errorMessage = "Соединение с SolidWorks потеряно (возможно, программа была перезапущена). Нажмите «Обновить».";
                return false;
            }
            catch (COMException ex) when (ex.HResult == EAccessDenied)
            {
                errorMessage = "Не удалось подключиться к SolidWorks. Убедитесь, что SolidWorks и программа сверки запущены от одного пользователя (без прав администратора).";
                return false;
            }
            catch (Exception ex)
            {
                errorMessage = $"Ошибка чтения активного документа SolidWorks: {ex.Message}";
                return false;
            }
        }

        public void ReleaseConnection()
        {
            if (_swApp != null && Marshal.IsComObject(_swApp))
            {
                try
                {
                    Marshal.ReleaseComObject(_swApp);
                }
                catch
                {
                }
            }

            _swApp = null;
        }

        public void Dispose()
        {
            ReleaseConnection();
        }

        private static bool IsAlive(ISldWorks app)
        {
            try
            {
                _ = app.RevisionNumber();
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}
