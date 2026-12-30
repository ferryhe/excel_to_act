require 'json'
require 'bigdecimal'

def excel_error(code)
  { 'excel_error' => code }
end

def cell_value(value)
  return 0.0 if value.nil?
  return excel_error('#NUM!') if value.is_a?(Complex) || (value.is_a?(Float) && !value.finite?)

  value
end

def number(value)
  case value
  when Numeric then value.to_f
  when true then 1.0
  when false, nil then 0.0
  when String then numeric_text(value)
  else excel_error('#VALUE!')
  end
end

def numeric_text(value)
  source = value.strip
  accounting = source.start_with?('(') && source.end_with?(')')
  source = source[1...-1].strip if accounting
  match = /\A@NUMBER_TEXT@\z/.match(source)
  return excel_error('#VALUE!') unless match

  prefix, digits, suffix = match.captures
  prefix = prefix.to_s
  percent = suffix == '%'
  return excel_error('#VALUE!') if percent && prefix.include?('$')
  return excel_error('#VALUE!') if accounting && prefix.match?(/[+-]/)

  digits = digits.delete(',').sub(/(?<=[0-9])\.(?=[Ee]|\z)/, '.0')
  parsed = Float(digits, exception: false)
  return excel_error('#VALUE!') unless parsed&.finite?

  parsed = -parsed if accounting || prefix.include?('-')
  percent ? parsed / 100.0 : parsed
end

def text(value)
  case value
  when nil then ''
  when true then 'TRUE'
  when false then 'FALSE'
  when Numeric
    return '0' if value.zero?

    formatted = format('%.15G', value)
    if formatted.include?('E')
      fixed = BigDecimal(formatted).to_s('F').delete_suffix('.0')
      return fixed if fixed.delete_prefix('-').length <= 20
    end
    formatted
  else value
  end
end

def unary(op, value)
  return value if value.is_a?(Hash)
  return value if op == '+'

  x = number(value)
  return x if x.is_a?(Hash)

  case op
  when '-' then -x
  when '%' then x / 100.0
  end
end

def compare(left, right)
  left = right.is_a?(String) ? '' : (right == true || right == false ? false : 0.0) if left.nil?
  right = left.is_a?(String) ? '' : (left == true || left == false ? false : 0.0) if right.nil?
  if left.is_a?(String) && right.is_a?(String)
    raise ArgumentError, 'Ruby does not support Excel text comparisons.'
  end
  rank = ->(value) { value.is_a?(Numeric) ? 0 : (value.is_a?(String) ? 1 : 2) }
  first, second = rank.call(left), rank.call(right)
  return first <=> second if first != second

  first.zero? ? left <=> right : number(left) <=> number(right)
end

def binary(op, left, right)
  return left if left.is_a?(Hash)
  return right if right.is_a?(Hash)
  return text(left) + text(right) if op == '&'

  case op
  when '=' then return compare(left, right).zero?
  when '<>' then return !compare(left, right).zero?
  when '<' then return compare(left, right).negative?
  when '<=' then return compare(left, right) <= 0
  when '>' then return compare(left, right).positive?
  when '>=' then return compare(left, right) >= 0
  end

  x, y = number(left), number(right)
  return x if x.is_a?(Hash)
  return y if y.is_a?(Hash)

  case op
  when '+' then cell_value(x + y)
  when '-' then cell_value(x - y)
  when '*' then cell_value(x * y)
  when '/' then y.zero? ? excel_error('#DIV/0!') : cell_value(x / y)
  when '^'
    return excel_error('#NUM!') if x.zero? && y.zero?
    return excel_error('#DIV/0!') if x.zero? && y.negative?

    cell_value(x**y)
  end
end

def excel_if(test, yes, no)
  return test if test.is_a?(Hash)
  if test.is_a?(String)
    return yes.call if test.casecmp?('true')
    return no.call if test.casecmp?('false')

    return excel_error('#VALUE!')
  end

  test.nil? || test == false || test == 0 ? no.call : yes.call
end

def excel_sum(*operands)
  total = 0.0
  range_error = nil
  operands.each do |operand|
    if operand.is_a?(Array)
      operand.each do |item|
        range_error ||= item if item.is_a?(Hash)
        total += item if item.is_a?(Numeric)
      end
    else
      item = operand.is_a?(String) ? numeric_text(operand) : operand
      return item if item.is_a?(Hash)

      total += number(item)
    end
  end
  range_error || cell_value(total)
end

def sumproduct(*ranges)
  ranges.each do |range|
    return excel_error('#VALUE!') if range.length == 1 && range.first.nil?
    return range.first if range.length == 1 && range.first.is_a?(Hash)
  end
  ranges.each do |range|
    error = range.find { |value| value.is_a?(Hash) }
    return error if error
  end

  total = 0.0
  ranges.first.each_index do |index|
    product = 1.0
    ranges.each do |range|
      value = range[index]
      product *= value.is_a?(Numeric) ? value : 0.0
    end
    total += product
  end
  cell_value(total)
end

def canonical_request(value)
  case value
  when Hash then value.sort.to_h.transform_values { |item| canonical_request(item) }
  when Array then value.map { |item| canonical_request(item) }
  else value
  end
end

def request_key(value)
  JSON.generate(canonical_request(value))
end

def run_model(request)
  id, targets = approved(request)
  { schema_version: 'excel_to_act.ruby_result.v1', case_id: id, targets: targets }
end

def run_cli
  raise ArgumentError, 'Usage: ruby model.rb FROZEN_REQUEST.json' unless ARGV.length == 1

  puts JSON.generate(run_model(JSON.parse(File.read(ARGV.first, encoding: 'UTF-8'))))
rescue JSON::JSONError, ArgumentError, SystemCallError, KeyError => error
  warn error.message
  exit 1
end
