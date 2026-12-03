# coding: UTF-8

$LOAD_PATH << File.expand_path('../lib', __dir__)
Encoding.default_external = Encoding::UTF_8

require 'work_book'
require_relative 'support/test_file'

RSpec.shared_context 'Excel test files' do
  def test_files
    @test_files ||= TestFile.new
  end

  after do
    @test_files&.close
  end
end

RSpec.configure do |config|
  config.expect_with :rspec do |expectations|
    expectations.syntax = [:should, :expect]
  end

  config.include_context 'Excel test files'
end
