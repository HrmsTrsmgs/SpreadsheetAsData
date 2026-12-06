# SpreadsheetAsData Ruby版

このフォルダーには、RubyからExcelファイル（`.xlsx`）を扱う実装とサンプルがあります。現在のC#版を使う場合は[リポジトリのREADME](../README.md)を参照してください。

## サンプルを試す

Rubyと、読み取りに使う `rubyzip`、`rexml` が必要です。このフォルダーで `ruby -S bundle install` を実行し、`ruby -S bundle exec ruby sample.rb` を実行すると、[Book1.xlsx](Book1.xlsx) を開いて、セルの値や条件に合う行を表示します。実行するコードは [sample.rb](sample.rb) で確認できます。

## セルや表を読む例

次の例では `Sheet1` のセルを読み、`A1:D7` を見出し付きの表として扱います。`good_language` が `Ruby` の行を表示した後、表全体の平均年齢を計算します。

```ruby
require_relative 'lib/work_book'

WorkBook.open('./Book1.xlsx') do |book|
  sheet = book.Sheet1
  puts sheet.A2 + ' ' + sheet.B2
  puts sheet.C2 + sheet.C3 + sheet.C4

  table = sheet.A1_D7
  table.where(good_language: 'Ruby').each do |student|
    puts student.first_name + ' ' + student.last_name
  end

  puts table.
    all.
    map { |student| student.age }.
    inject(0) { |total, age| total += age } /
    table.all.size
end
```
