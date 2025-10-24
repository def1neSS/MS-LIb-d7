using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using MS_Lib_d7.Custom;
using MS_Lib_d7.Logger;
using Excel = Microsoft.Office.Interop.Excel;

namespace MS_Lib_d7.Functions
{
    public class SpecifierManager
    {
        private ILoggerMS logger;

        public SpecifierManager(ILoggerMS _logger) => this.logger = _logger;

        // Для ожидания
        Func<bool> WaitFor(int seconds)
            {
                int i = 0;
                return () =>
                {
                    Thread.Sleep(1000);
                    return ++i <= seconds;
                };
            }

        private int waitForExcelFill_Seconds = 120;
        /// <summary>
        /// Установка времени ожидания для заполнения данных MS в Excel
        /// </summary>
        /// <param name="seconds">Время в секундах</param>
        public void Set_WaitingForExcelFill(int seconds) => waitForExcelFill_Seconds = seconds;

        private int waitForMSReportExport_Seconds = 120;
        /// <summary>
        /// Установка времени ожидания до начала выгрузки Excel из MS
        /// </summary>
        /// <param name="seconds">Время в секундах</param>
        public void Set_WaitingForMSReportExport(int seconds) => waitForMSReportExport_Seconds = seconds;



        /// <summary>
        /// Получение отчета в формате XML
        /// </summary>
        /// <param name="reportName">Наименование профиля экспорта</param>
        /// <returns>Строку с xml</returns>
        public string Get_ReportXML(string reportName)
        {
            // получаем объект интерфейса модуля документирования
            dynamic urs = Marshal2.GetActiveObject("URS.URSApplication.1");

            logger.Write($"Запрос отчета \"{reportName}\" в формате XML");

            // запрос отчета в формате xml
            var report = urs.CreateReport(reportName);
            // получаем xml из отчета
            var xml = report.xml;

            logger.Write($"Отчет \"{reportName}\" в формате XML успешно получен");
            return xml;
        }


        /// <summary>
        /// Запрос, формирование и получение пути к Excel отчету
        /// </summary>
        /// <returns>Путь к файлу Excel</returns>
        public string Get_ReportExcel(string reportName, string reportType = "Пользовательский")
        {
            logger.Write($"Запрос отчета \"{reportName}\" в формате XLSX");

            // Запрашиваем выгрузку отчета
            Request_Excel_Report(reportName, reportType);
            // Ожидаем формирование отчета
            var filePath = Wait_For_Excel_Report_And_Save();

            logger.Write($"Отчет \"{reportName}\" в формате XLSX успешно выгружен по пути {filePath}");

            return filePath;
        }


        /// <summary>
        /// Запрос к MS для формирования отчета
        /// </summary>
        /// <param name="reportName"></param>
        /// <param name="reportType"></param>
        private void Request_Excel_Report(string reportName, string reportType)
        {
            dynamic ncad_app = null;
            dynamic doc = null;
            try
            {
                // получаем объект nanoCAD
                ncad_app = Marshal2.GetActiveObject("nanoCAD.Application");
                doc = ncad_app.ActiveDocument;
                // Выполняем команду в командной строке nanoCAD
                string command = $"urs_report\n{reportType}\n{reportName}\n";
                doc.SendCommand(command);
            }
            catch (Exception ex)
            {
                logger.Write($"Ошибка при запросе отчета: {ex.Message}");
                throw;
            }
            finally
            {
                // Освобождение COM-объектов
                if (doc != null)
                {
                    Marshal.ReleaseComObject(doc);
                }
                if (ncad_app != null)
                {
                    Marshal.ReleaseComObject(ncad_app);
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        /// <summary>
        /// Ожидание создания отчета и сохранение его во временную папку
        /// </summary>
        /// <returns>Путь к файлу Excel</returns>
        private string Wait_For_Excel_Report_And_Save()
        {
            var outputFilePath = Path.Combine(Path.GetTempPath(), $"Выгрузка отчета {DateTime.Now.Ticks}.xlsx");

            Excel.Application excelApp = null;
            Excel.Workbook targetWorkbook = null;
            Excel.Workbooks workbooks_before = null;
            Excel.Workbooks workbooks_after = null;
            Excel.Worksheet worksheet = null;

            try
            {
                bool isOnlyOne = false;
                var waitForMS = WaitFor(waitForMSReportExport_Seconds);
                int tryIndex = 1;

                while (waitForMS.Invoke())
                {
                    try
                    {
                        excelApp = (Excel.Application)Marshal2.GetActiveObject("Excel.Application");
                        isOnlyOne = excelApp.Workbooks.Count == 1;
                        break;
                    }
                    catch
                    {
                        logger.Write($"Попытка {tryIndex++}: Открытые файлы Excel не были найдены");
                        isOnlyOne = true;
                    }
                }

                if (excelApp is null)
                {
                    logger.Write("[Попытки завершены] Нужный Excel файл не был найден");
                    throw new Exception("[Попытки завершены] Нужный Excel файл не был найден");
                }

                if (!isOnlyOne)
                {
                    excelApp.Visible = true;
                    logger.Write("Ожидание открытия файла Excel...");

                    workbooks_before = excelApp.Workbooks;
                    var workbooks_before_count = workbooks_before.Count;

                    tryIndex = 1;
                    var waitForExcelCatch = WaitFor(waitForExcelFill_Seconds);

                    while (waitForExcelCatch.Invoke() && targetWorkbook == null)
                    {
                        workbooks_after = excelApp.Workbooks;

                        if (workbooks_before_count < workbooks_after.Count)
                        {
                            targetWorkbook = workbooks_after[workbooks_after.Count];
                            logger.Write("[Попытки завершены] Нужный файл excel найден");
                            break;
                        }

                        logger.Write($"[Попытка {tryIndex++}] Поиск нужного файла Excel.");
                        Thread.Sleep(1000);

                        if (workbooks_after != null)
                        {
                            Marshal.ReleaseComObject(workbooks_after);
                            workbooks_after = null;
                        }
                    }
                }
                else
                {
                    targetWorkbook = excelApp.ActiveWorkbook;
                    if (targetWorkbook == null && excelApp.Workbooks.Count > 0)
                    {
                        targetWorkbook = excelApp.Workbooks[1];
                    }
                }

                if (targetWorkbook is null)
                {
                    logger.Write("[Попытки завершены] Нужный Excel файл не был найден");
                    throw new Exception("[Попытки завершены] Нужный Excel файл не был найден");
                }

                logger.Write("Ожидаем заполнения файла Excel...");

                int GetLastUsedRowIndex(Excel.Worksheet worksheetIn) =>
                    worksheetIn.UsedRange.Row + worksheetIn.UsedRange.Rows.Count - 1;

                worksheet = targetWorkbook.Sheets[1] as Excel.Worksheet;
                if (worksheet == null)
                    throw new Exception($"Листы в документе не найдены.");

                int previousRowCount = -1;

                var waitForExcelFillIn = WaitFor(waitForExcelFill_Seconds);
                while (waitForExcelFillIn.Invoke())
                {
                    int currentRowCount = GetLastUsedRowIndex(worksheet);
                    if (currentRowCount == previousRowCount && previousRowCount != -1)
                        break;

                    logger.Write($"Количество заполненных строк изменилось: {previousRowCount} -> {currentRowCount}");
                    previousRowCount = currentRowCount;
                    Thread.Sleep(2000);
                }

                targetWorkbook.SaveAs(outputFilePath);
            }
            catch (Exception ex)
            {
                logger.Write($"Ошибка при ожидании файла\n{ex.Message}");
                throw new Exception($"Ошибка при ожидании файла\n{ex.Message}");
            }
            finally
            {
                if (worksheet != null)
                {
                    Marshal.ReleaseComObject(worksheet);
                    worksheet = null;
                }

                if (targetWorkbook != null)
                {
                    targetWorkbook.Close(false);
                    Marshal.ReleaseComObject(targetWorkbook);
                    targetWorkbook = null;
                }

                if (workbooks_before != null)
                {
                    Marshal.ReleaseComObject(workbooks_before);
                    workbooks_before = null;
                }

                if (workbooks_after != null)
                {
                    Marshal.ReleaseComObject(workbooks_after);
                    workbooks_after = null;
                }

                if (excelApp != null)
                {
                    excelApp.Quit();
                    Marshal.ReleaseComObject(excelApp);
                    excelApp = null;
                }

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }

            return outputFilePath;
        }

        
    }
}
