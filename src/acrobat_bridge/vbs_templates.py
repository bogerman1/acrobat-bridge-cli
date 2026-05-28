"""
VBScript templates for Acrobat COM automation.

Pure string templates with no I/O dependencies.  The generate_vbs function
builds a VBScript that:
1. Opens a PDF via Acrobat AVDoc
2. Calls JSObject.saveAs to convert to the target format
3. Writes a JSON result file for the caller to read

All paths in the generated VBS are Device Independent format (/c/Users/...)
as required by Acrobat's JSObject.saveAs.
"""


def _escape_vbs_path(path: str) -> str:
    """
    Escape backslashes in a Windows path for VBS string literals.

    C:\\Users\\Alvin  ->  C:\\\\Users\\\\Alvin

    VBS requires each literal backslash to be doubled inside strings.
    """
    return path.replace('\\', '\\\\')


def generate_vbs(
    input_pdf: str,
    output_path: str,
    conv_id: str,
    result_file: str,
) -> str:
    """
    Generate a VBScript that converts a PDF via Acrobat COM.

    Parameters
    ----------
    input_pdf : str
        Windows path to the source PDF (C:\\...).
    output_path : str
        Windows path for the converted output file (C:\\...).
    conv_id : str
        Acrobat converter ID (e.g. 'com.adobe.acrobat.docx').
    result_file : str
        Windows path for the JSON result file written by VBS.

    Returns
    -------
    str
        Complete VBScript source ready to write to a .vbs file.
    """
    # Device Independent Path for JSObject.saveAs first argument
    device_path = output_path.replace('\\', '/')
    if len(device_path) >= 2 and device_path[1] == ':':
        device_path = '/' + device_path[0].lower() + device_path[2:]

    escaped_input = _escape_vbs_path(input_pdf)
    escaped_output = _escape_vbs_path(output_path)
    escaped_result = _escape_vbs_path(result_file)

    # Use string concatenation to avoid VBS curly-brace conflicts
    vbs = (
        'Set acroApp = CreateObject("AcroExch.App")\n'
        'acroApp.Hide\n'
        'Set avDoc = CreateObject("AcroExch.AVDoc")\n'
        'Set fso = CreateObject("Scripting.FileSystemObject")\n'
        '\n'
        'resultFile = "__RESULT__"\n'
        '\n'
        'If avDoc.Open("__INPUT__", "__OPEN_MODE__") Then\n'
        '    Set pdDoc = avDoc.GetPDDoc\n'
        '    Set jsObj = pdDoc.GetJSObject\n'
        '    On Error Resume Next\n'
        '    jsObj.saveAs "__DEVICE_PATH__", "__CONV_ID__"\n'
        '    If Err.Number <> 0 Then\n'
        '        WriteResult "error", Err.Description, 0\n'
        '        Err.Clear\n'
        '    Else\n'
        '        winPath = "__WIN_OUTPUT__"\n'
        '        If fso.FileExists(winPath) Then\n'
        '            WriteResult "ok", winPath, fso.GetFile(winPath).Size\n'
        '        Else\n'
        '            WriteResult "error", "Output file not created", 0\n'
        '        End If\n'
        '    End If\n'
        '    On Error GoTo 0\n'
        '    avDoc.Close True\n'
        'Else\n'
        '    WriteResult "error", "Failed to open PDF", 0\n'
        'End If\n'
        '\n'
        'acroApp.Exit\n'
        '\n'
        'Sub WriteResult(status, msg, fSize)\n'
        '    Dim f\n'
        '    Set f = fso.CreateTextFile(resultFile, True)\n'
        '    f.Write "{" & Chr(34) & "status" & Chr(34) & ":" & Chr(34) & '
        'status & Chr(34) & "," & Chr(34) & "message" & Chr(34) & ":" & '
        'Chr(34) & Replace(msg, Chr(34), Chr(39)) & Chr(34) & "," & '
        'Chr(34) & "size" & Chr(34) & ":" & fSize & "}"\n'
        '    f.Close\n'
        'End Sub\n'
    )

    # Placeholder substitution (avoids .format() curly-brace conflicts)
    replacements = [
        ('__RESULT__', escaped_result),
        ('__INPUT__', escaped_input),
        ('__OPEN_MODE__', 'convert'),
        ('__DEVICE_PATH__', device_path),
        ('__CONV_ID__', conv_id),
        ('__WIN_OUTPUT__', escaped_output),
    ]
    for placeholder, value in replacements:
        vbs = vbs.replace(placeholder, value)

    return vbs
