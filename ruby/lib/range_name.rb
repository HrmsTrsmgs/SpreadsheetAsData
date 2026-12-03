# coding: UTF-8

class RangeName

  def self.valid?(name = nil)
    name ? self.new(name).valid? : RangeNameValidator.new
  end

  attr_reader :sheet, :upper_left, :lower_right

  def initialize(*names)
    match = /^(?:(?<sheet>.*?)!)?(?<first_column>[A-Z]+)(?<first_row>\d+)?(?::|_)(?<last_column>[A-Z]+)(?<last_row>\d+)?$/.match(names.join(':'))
    return unless match

    @sheet = match[:sheet]
    first_row, last_row = match[:first_row], match[:last_row]
    return if first_row.nil? != last_row.nil?

    @columns = first_row.nil?
    rows = @columns ? [1, 1048576] : [first_row.to_i, last_row.to_i]
    left_column, right_column = [match[:first_column], match[:last_column]].minmax
    top_row, bottom_row = rows.minmax
    @upper_left = CellName.new(left_column + top_row.to_s)
    @lower_right = CellName.new(right_column + bottom_row.to_s)
    @valid = @upper_left.valid? && @lower_right.valid?
  end

  def columns?
    @columns
  end

  def valid?
    @valid
  end

  def eql?(other)
    upper_left.eql?(other.upper_left) && lower_right.eql?(other.lower_right)
  end

  def hash
    [upper_left, lower_right].hash
  end

  def to_s
    case
    when columns?
      "#{upper_left.column_name}:#{lower_right.column_name}"
    when valid?
     "#@upper_left:#@lower_right"
    else
      '{invalid range}'
    end
  end
private
  class RangeNameValidator
    def ===(other)
      RangeName.valid?(other)
    end
  end
end
