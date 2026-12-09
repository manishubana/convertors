@{
    Converters = @(
        @{
            Id = 'word-pdf'
            Name = 'Word to PDF'
            Extensions = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.dotm', '.rtf', '.odt', '.xml', '.wbk')
            OutputExtension = '.pdf'
            Module = 'Converters/WordToPdf.psm1'
        }
    )
}
