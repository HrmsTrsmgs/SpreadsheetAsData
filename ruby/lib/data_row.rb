# coding: UTF-8

class DataRow
  def initialize(cell_range, row_num)
    @cell_range = cell_range
    @row_num = row_num
  end

  def cell_value(table_column_name)
    column_name = @cell_range.column_name_for(table_column_name)
    @cell_range.sheet.cell_value(column_name + @row_num.to_s)
  end

  private

  def method_missing(method_name)
    value = cell_value(method_name)
    value.nil? ? super : value
  end
end
