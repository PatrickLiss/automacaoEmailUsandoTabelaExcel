using Microsoft.Office.Interop.Outlook;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions; // added for email validation
using Excel = Microsoft.Office.Interop.Excel;
using OutlookApp = Microsoft.Office.Interop.Outlook.Application;

namespace envioDeEmail
{
    class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            // === Caminho Excel (padrão) ===
            string caminhoExcelInput;
            Console.Write("Qual o caminho do arquivo em Excel:");
            caminhoExcelInput = (Console.ReadLine() ?? string.Empty).Trim(); // trim input
            if (string.IsNullOrWhiteSpace(caminhoExcelInput) || !File.Exists(caminhoExcelInput))
            {
                // Log more informative message when file not found or input empty
                Debug.WriteLine("Arquivo Excel não encontrado ou caminho inválido: " + caminhoExcelInput);
                return;
            }

            // === Draft (Rascunho) ou Send (Enviar) ===
            bool enviarComoRascunho;
            if (args != null && args.Any(a => a.Equals("--draft", StringComparison.OrdinalIgnoreCase)))
            {
                enviarComoRascunho = true;
            }
            else if (args != null && args.Any(a => a.Equals("--send", StringComparison.OrdinalIgnoreCase)))
            {
                enviarComoRascunho = false;
            }
            else
            {
                string draftInput;
                while (true)
                {
                    Console.Write("Salvar como rascunho primeiro? (s/n) [s]: ");
                    draftInput = (Console.ReadLine() ?? string.Empty).Trim();

                    if (draftInput.Length == 0)
                    {
                        enviarComoRascunho = true;
                        break;
                    }
                    if (draftInput.Equals("s", StringComparison.OrdinalIgnoreCase))
                    {
                        enviarComoRascunho = true;
                        break;
                    }
                    if (draftInput.Equals("n", StringComparison.OrdinalIgnoreCase))
                    {
                        enviarComoRascunho = false;
                        break;
                    }
                    Console.WriteLine("Entrada inválida! Digite apenas 's' ou 'n'.");
                }
            }

            // === Adiciona anexos ao e-mail ===
            string anexoInput;
            Console.Write("Deseja adicionar algum arquivo em anexo? (s/n) [n]: ");
            anexoInput = (Console.ReadLine() ?? string.Empty).Trim();
            string[] anexos = new string[0];
            if (anexoInput.Equals("s", StringComparison.OrdinalIgnoreCase))
            {
                Console.Write("Digite os caminhos dos arquivos separados por ';' (ex: C:\\a.pdf; C:\\b.jpg): ");
                string paths = (Console.ReadLine() ?? string.Empty).Trim();
                if (!string.IsNullOrWhiteSpace(paths))
                {
                    // Parse paths and keep only existing files. This prevents attaching missing files later.
                    anexos = paths.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)
                                  .Select(p => p.Trim())
                                  .Where(p => p.Length > 0)
                                  .Where(File.Exists) // filter non-existing files
                                  .ToArray();

                    // Inform about any paths that were ignored because they don't exist.
                    var requested = paths.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).Select(p => p.Trim());
                    var ignored = requested.Except(anexos, StringComparer.OrdinalIgnoreCase).ToList();
                    if (ignored.Count > 0)
                        Debug.WriteLine("Anexos ignorados (não encontrados): " + string.Join(", ", ignored));
                }
            }
            else
            {
                anexos = new string[0];
            }

            // === Adiciona cópia ao e-mail ===
            string ccInput;
            Console.Write("Deseja adicionar destinatários em cópia (CC)? (s/n) [n]: ");
            ccInput = (Console.ReadLine() ?? string.Empty).Trim();
            string[] ccList = new string[0];
            if (ccInput.Equals("s", StringComparison.OrdinalIgnoreCase))
            {
                Console.Write("Digite os emails separados por ';' (ex: a@b.com; c@d.com): ");
                string ccPaths = (Console.ReadLine() ?? string.Empty).Trim();
                if (!string.IsNullOrWhiteSpace(ccPaths))
                {
                    // Parse cc emails and validate format using a simple regex.
                    var candidate = ccPaths.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)
                                           .Select(e => e.Trim())
                                           .Where(e => e.Length > 0)
                                           .ToList();

                    var validCc = new List<string>();
                    var invalidCc = new List<string>();
                    var emailRegex = new Regex(@"^[^@\s]+@[^@\s]+\.[^@\s]+$", RegexOptions.Compiled);
                    foreach (var e in candidate)
                    {
                        if (emailRegex.IsMatch(e))
                            validCc.Add(e);
                        else
                            invalidCc.Add(e);
                    }

                    ccList = validCc.ToArray();
                    if (invalidCc.Count > 0)
                        Debug.WriteLine("CCs inválidos ignorados: " + string.Join(", ", invalidCc));
                }
            }
            else
            {
                ccList = new string[0];
            }

            OutlookApp outlookApp = null;
            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel._Worksheet sheet = null;
            Excel.Range usedRange = null;

            try
            {
                // Try to create Outlook instance and handle case where Outlook is not available.
                try
                {
                    outlookApp = new OutlookApp();
                }
                catch (System.Exception exOutlook)
                {
                    Debug.WriteLine("Não foi possível instanciar Outlook: " + exOutlook.Message);
                    Console.WriteLine("Outlook não disponível. Verifique se está instalado e configurado.");
                    return;
                }

                excelApp = new Excel.Application { Visible = false };
                workbook = excelApp.Workbooks.Open(caminhoExcelInput, ReadOnly: true);
                sheet = (Excel._Worksheet)workbook.Sheets[1];
                usedRange = sheet.UsedRange;

                int rows = usedRange.Rows.Count;
                int cols = usedRange.Columns.Count;

                var headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int c = 1; c <= cols; c++)
                {
                    Excel.Range headCell = null;
                    try
                    {
                        headCell = usedRange.Cells[1, c] as Excel.Range;
                        object h = headCell != null ? headCell.Value2 : null;
                        if (h != null)
                        {
                            string header = h.ToString().Trim();
                            if (!headerMap.ContainsKey(header))
                                headerMap[header] = c;
                        }
                    }
                    finally
                    {
                        // Release the headCell COM object to avoid memory leaks
                        try { if (headCell != null) Marshal.ReleaseComObject(headCell); } catch { }
                    }
                }

                if (headerMap.Count == 0)
                {
                    Debug.WriteLine("Nenhum cabeçalho encontrado na primeira linha da planilha.");
                    return;
                }

                Console.WriteLine("Cabeçalhos encontrados:");
                foreach (var h in headerMap.Keys)
                    Console.WriteLine("- " + h);
                Console.WriteLine();

                Console.Write("Nome da coluna que contém o nome (padrão 'Nome'): ");
                string nomeHeaderInput = Console.ReadLine();
                string nomeHeader = string.IsNullOrWhiteSpace(nomeHeaderInput) ? "Nome" : nomeHeaderInput.Trim();

                Console.Write("Nome da coluna que contém o e-mail (padrão 'Email'): ");
                string emailHeaderInput = Console.ReadLine();
                string emailHeader = string.IsNullOrWhiteSpace(emailHeaderInput) ? "Email" : emailHeaderInput.Trim();

                Console.Write("Colunas a incluir no corpo (separe por vírgula) ou digite 'all' para todas exceto Nome/Email (padrão 'all'): ");
                string includeInput = Console.ReadLine();

                List<string> includeHeaders;
                if (string.IsNullOrWhiteSpace(includeInput)
                    || includeInput.Trim().Equals("all", StringComparison.OrdinalIgnoreCase))
                {
                    includeHeaders = headerMap.Keys
                        .Where(k => !k.Equals(nomeHeader, StringComparison.OrdinalIgnoreCase) &&
                                    !k.Equals(emailHeader, StringComparison.OrdinalIgnoreCase))
                        .ToList();
                }
                else
                {
                    includeHeaders = includeInput
                        .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(s => s.Trim())
                        .Where(s => s.Length > 0)
                        .ToList();
                }

                if (!headerMap.ContainsKey(nomeHeader) || !headerMap.ContainsKey(emailHeader))
                {
                    Debug.WriteLine("Colunas obrigatórias não encontradas. Cancela execução.");
                    return;
                }

                List<string> invalid = includeHeaders.Where(h => !headerMap.ContainsKey(h)).ToList();
                if (invalid.Count > 0)
                {
                    Debug.WriteLine("As seguintes colunas escolhidas não foram encontradas e serão ignoradas: " + string.Join(", ", invalid));
                    includeHeaders = includeHeaders.Where(h => headerMap.ContainsKey(h)).ToList();
                }

                var emailGroups = new Dictionary<string, List<Dictionary<string, string>>>(StringComparer.OrdinalIgnoreCase);
                var emailParaNome = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                for (int r = 2; r <= rows; r++)
                {
                    string nome = GetCellString(usedRange, r, headerMap[nomeHeader]);
                    string email = GetCellString(usedRange, r, headerMap[emailHeader]);
                    if (string.IsNullOrWhiteSpace(email)) continue;

                    var rowData = new Dictionary<string, string>();
                    foreach (var header in includeHeaders)
                    {
                        int colIdx = headerMap[header];
                        rowData[header] = GetCellString(usedRange, r, colIdx);
                    }

                    if (!string.IsNullOrWhiteSpace(nome))
                        emailParaNome[email] = nome;

                    List<Dictionary<string, string>> listForEmail;
                    if (!emailGroups.TryGetValue(email, out listForEmail))
                    {
                        listForEmail = new List<Dictionary<string, string>>();
                        emailGroups[email] = listForEmail;
                    }
                    listForEmail.Add(rowData);
                }

                // === ASSINATURA EM HTML ===
                string assinaturaHTML = @"
<div style='font-family: Arial, Helvetica, sans-serif; font-size:15px; color:#2F5496;'>
  <p>
    Atenciosamente,<br>
    <br>
    Patrick <strong>Endrich</strong> Liss<br>
    <strong>Empresa</strong><br>
    celular: (11) 98405-0305 <br>
    e-mail: patrick.endrich@gmail.com <br>
    Organizacao <br>
    Localidade <br>
    <br>
  </p>
</div>";

                var emailRegex = new Regex(@"^[^@\s]+@[^@\s]+\.[^@\s]+$", RegexOptions.Compiled);

                foreach (var kvp in emailGroups)
                {
                    string email = kvp.Key;
                    List<Dictionary<string, string>> rowsData = kvp.Value;

                    // Validate recipient email before creating message
                    if (!emailRegex.IsMatch(email))
                    {
                        Debug.WriteLine("Endereço de e-mail inválido ignorado: " + email);
                        continue;
                    }

                    string nomeDoDestinatario;
                    if (!emailParaNome.TryGetValue(email, out nomeDoDestinatario))
                        nomeDoDestinatario = null;
                    if (nomeDoDestinatario == null)
                        nomeDoDestinatario = string.Empty;

                    string nomePessoa = nomeDoDestinatario;

                    //=== Corpo do e-mail ===
                    //caso queira tirar o nome remover nomePessoa
                    string htmlBody =
                        "<p style='font-family: Arial, Helvetica, sans-serif; font-size:15px;'>Boa tarde, " + System.Net.WebUtility.HtmlEncode(nomePessoa) + "<br></p>";

                    htmlBody += "<p style='font-family: Arial, Helvetica, sans-serif; font-size:15px;'>Teste<br>Teste<br>Teste</p>";

                    htmlBody += "<table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse; font-family: Arial, Helvetica, sans-serif; font-size:15px;'>";
                    htmlBody += "<tr>";
                    foreach (var header in includeHeaders)
                        htmlBody += "<th style='font-family: Arial, Helvetica, sans-serif; font-size:15px;'>" + System.Net.WebUtility.HtmlEncode(header) + "</th>";
                    htmlBody += "</tr>";

                    foreach (var row in rowsData)
                    {
                        htmlBody += "<tr>";
                        foreach (var header in includeHeaders)
                        {
                            // Use only the HTML-escaped value to prevent HTML injection
                            string valorEscapado = System.Net.WebUtility.HtmlEncode(row.ContainsKey(header) ? row[header] : string.Empty);
                            htmlBody += "<td>" + valorEscapado + "</td>";
                        }
                        htmlBody += "</tr>";
                    }

                    htmlBody += "</table>";
                    htmlBody += assinaturaHTML;

                    // Create the mail item and set properties
                    var mailItem = (Microsoft.Office.Interop.Outlook.MailItem)outlookApp.CreateItem(Microsoft.Office.Interop.Outlook.OlItemType.olMailItem);

                    try
                    {
                        mailItem.Subject = "Assunto email";
                        mailItem.HTMLBody = htmlBody;
                        mailItem.To = email;

                        // Filter and join CCs (also validate formats)
                        var validCcToUse = ccList.Where(e => emailRegex.IsMatch(e)).ToArray();
                        if (validCcToUse.Length > 0)
                            mailItem.CC = string.Join("; ", validCcToUse);

                        // Attach files (already filtered earlier), but guard again
                        foreach (var arquivo in anexos)
                        {
                            if (File.Exists(arquivo))
                                mailItem.Attachments.Add(arquivo);
                            else
                                Debug.WriteLine("Anexo não encontrado no envio: " + arquivo);
                        }

                        if (enviarComoRascunho)
                        {
                            // Save as draft
                            mailItem.Save();
                            Debug.WriteLine("Rascunho salvo para " + email);
                        }
                        else
                        {
                            // Send mail
                            mailItem.Send();
                            Debug.WriteLine("E-mail enviado para " + email);
                        }
                    }
                    catch (System.Exception exSend)
                    {
                        Debug.WriteLine("Erro ao criar/enviar e-mail para " + email + ": " + exSend.Message);
                    }
                    finally
                    {
                        // Release the mailItem COM object to avoid leaks
                        try { if (mailItem != null) Marshal.ReleaseComObject(mailItem); } catch { }
                    }
                }
            }
            catch (System.Exception ex)
            {
                Debug.WriteLine("Erro geral: " + ex.ToString());
                Console.WriteLine("Erro geral: " + ex.Message);
            }
            finally
            {
                try
                {
                    if (workbook != null) workbook.Close(false);
                }
                catch { }

                if (usedRange != null) try { Marshal.ReleaseComObject(usedRange); } catch { }
                if (sheet != null) try { Marshal.ReleaseComObject(sheet); } catch { }
                if (workbook != null) try { Marshal.ReleaseComObject(workbook); } catch { }

                if (excelApp != null)
                {
                    try { excelApp.Quit(); } catch { }
                    try { Marshal.ReleaseComObject(excelApp); } catch { }
                }

                // Release outlook application COM object if was created
                try { if (outlookApp != null) Marshal.ReleaseComObject(outlookApp); } catch { }

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static string GetCellString(Excel.Range usedRange, int row, int col)
        {
            Excel.Range cell = null;
            try
            {
                cell = usedRange.Cells[row, col] as Excel.Range;
                object v = cell != null ? cell.Value2 : null;
                return v != null ? v.ToString().Trim() : string.Empty;
            }
            catch
            {
                return string.Empty;
            }
            finally
            {
                // Release the cell COM object to avoid memory leaks
                try { if (cell != null) Marshal.ReleaseComObject(cell); } catch { }
            }
        }
    }
}