@{
    src = @('CSharp/SpreadsheetAsData', 'CSharp/SpreadsheetAsData.Build', 'CSharp/SpreadsheetAsData.CodeGeneration', 'ruby/lib')
    samples = @('samples', 'ruby/sample.rb')
    tests = @('CSharp/SpreadsheetAsDataのテスト', 'CSharp/SpreadsheetAsData.CodeGenerationのテスト', 'CSharp/テスト共通', 'ruby/spec')
    scripts = @('scripts', 'Copy-CodeFilesToClipboard.ps1', 'ruby/profile.rb', 'ruby/rdoc.rb')
    exclude = @()
}
