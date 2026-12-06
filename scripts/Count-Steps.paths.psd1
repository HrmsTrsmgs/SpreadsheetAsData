@{
    src = @('CSharp', 'ruby/lib', 'ruby/sample.rb', 'samples')
    tests = @('CSharp/SpreadsheetAsDataのテスト', 'CSharp/SpreadsheetAsData.CodeGenerationのテスト', 'CSharp/テスト共通', 'ruby/spec')
    scripts = @('scripts', 'Copy-CodeFilesToClipboard.ps1', 'ruby/profile.rb', 'ruby/rdoc.rb')
    exclude = @()
}
