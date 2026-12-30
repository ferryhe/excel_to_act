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

def trace_access(values)
  def values.fetch(address)
    value = super
    warn "read #{address}"
    value
  end

  def values.[]=(address, value)
    warn "eval #{address}"
    super
  end
end

def value_kind(value)
  case value
  when Numeric then 'number'
  when true, false then 'logical'
  when nil then 'blank'
  when String then 'text'
  when Hash then 'error'
  end
end

def number(value)
  case value
  # @NUMBER_ACTIONS@
  else excel_error('#VALUE!')
  end
end

def numeric_text(value)
  source = value.gsub(/\A[[:space:]\u001c-\u001f]+|[[:space:]\u001c-\u001f]+\z/, '')
  plain = /\A@PLAIN_NUMBER_TEXT@\z/.match(source)
  source = value.gsub(/\A +| +\z/, '') unless plain
  outer_currency = source.match?(/\A\$ *\(/)
  source = source.sub(/\A\$ */, '') if outer_currency
  accounting = source.start_with?('(') && source.end_with?(')')
  source = source[1...-1].gsub(/\A +| +\z/, '') if accounting
  match = /\A@NUMBER_TEXT@\z/.match(source)
  return excel_error('#VALUE!') unless match

  prefix, digits, suffix = match.captures
  prefix = prefix.to_s
  percent = suffix == '%'
  currency = prefix.include?('$')
  return excel_error('#VALUE!') if percent && (currency || outer_currency) || outer_currency && currency
  return excel_error('#VALUE!') if accounting && prefix.match?(/[+-]/)

  digits = digits.delete(',').sub(/(?<=[0-9])\.(?=[Ee]|\z)/, '.0')
  parsed = Float(digits, exception: false)
  return excel_error('#VALUE!') unless parsed&.finite?

  parsed = -parsed if accounting || prefix.include?('-')
  percent ? parsed / 100.0 : parsed
end

def text(value)
  case value
  when nil then FORMAT_BLANK
  when true then FORMAT_LOGICAL[1]
  when false then FORMAT_LOGICAL[0]
  when Numeric
    return '0' if value.zero?

    formatted = format("%.#{TEXT_PRECISION}G", value)
    if formatted.include?('E')
      fixed = BigDecimal(formatted).to_s('F').delete_suffix('.0')
      return fixed if fixed.delete_prefix('-').length <= TEXT_FIXED_LIMIT
    end
    formatted
  else value
  end
end

def unary(op, value)
  return value if value.is_a?(Hash)
  rule = UNARY_RULES.fetch(op)
  return value if rule == 'identity'

  x = number(value)
  return x if x.is_a?(Hash)

  case rule
  when 'negative' then -x
  when 'percent' then x / 100.0
  end
end

def folded_text(text)
  return text.downcase if text.ascii_only?

  text.each_char.flat_map { |char| WIDE_TEXT.fetch(char, char.ascii_only? ? char.downcase : char).chars }
      .chunk { |char| COMBINING.key?(char) }
      .flat_map { |marks, chars| marks ? chars.each_with_index.sort_by { |char, i| [COMBINING[char], i] }.map(&:first) : chars }
      .join
end

def text_order(text)
  primary, accents, punctuation = [], [], []
  folded_text(text).each_char.with_index do |char, index|
    if char == "'" || char == '-'
      punctuation << [index, char]
    elsif COMBINING.key?(char) && !accents.empty?
      accents.last << TEXT_ACCENTS.fetch(char, char.ord)
    else
      digit = SUPERSCRIPT_DIGITS.fetch(char, char)
      primary << (TEXT_RANK.index(digit) || (char < ' ' ? char.ord - 32 : 100 + char.ord))
      accents << (digit == char ? [] : [char.ord])
    end
  end
  [primary, accents, punctuation]
end

def compare(op, left, right)
  left = COMPARISON_BLANK.fetch(value_kind(right)) if left.nil?
  right = COMPARISON_BLANK.fetch(value_kind(left)) if right.nil?
  left_kind, right_kind = value_kind(left), value_kind(right)
  if left_kind == 'text' && right_kind == 'text'
    return folded_text(left) <=> folded_text(right) if op == '=' || op == '<>'

    return text_order(left) <=> text_order(right)
  end
  first, second = COMPARISON_RANK.fetch(left_kind), COMPARISON_RANK.fetch(right_kind)
  return first <=> second if first != second

  left_kind == 'number' ? left <=> right : number(left) <=> number(right)
end

def binary(op, left, right)
  if op == '&' || COMPARE_ORDERS.key?(op)
    # @OPERAND_ERRORS@
    return text(left) + text(right) if op == '&'

    return COMPARE_ORDERS.fetch(op).include?(compare(op, left, right))
  end

  # @NUMERIC_OPERANDS@
  case op
  # @NUMERIC_BINARY@
  end
end

def excel_if(test, yes, no)
  return test if test.is_a?(Hash)
  if test.is_a?(String)
    return excel_error('#VALUE!') unless CONDITION_TEXT.key?(test.downcase)

    test = CONDITION_TEXT[test.downcase]
  end

  test.nil? || test == false || test == 0 ? no.call : yes.call
end

def excel_error_handler(value, fallback, code)
  value.is_a?(Hash) && (code.nil? || value['excel_error'] == code) ? fallback.call : value
end

def excel_sum(*operands)
  total = 0.0
  errors = {}
  operands.each do |operand|
    reference = operand.is_a?(Array)
    terms = reference ? operand : [operand]
    actions = SUM_ACTIONS[reference ? 1 : 0]
    terms.each do |item|
      # @SUM_NUMBER@
      next if actions[value_kind(item)] == 'ignore'

      value = number(item)
      if value.is_a?(Hash)
        errors[reference] ||= value
        break
      end
      total += value
    end
  end
  SUM_ERROR_ORDER.each { |origin| return errors[origin] if errors.key?(origin) }
  cell_value(total)
end

def sumproduct(size, *ranges)
  PRODUCT_ERROR_ORDER.each do |scan|
    case scan
    when 'singleton'
      ranges.each do |range|
        return excel_error('#VALUE!') if range.length == 1 && range.first.nil?
        return range.first if range.length == 1 && range.first.is_a?(Hash)
      end
    when 'reference'
      ranges.each do |range|
        error = range.find { |value| value.is_a?(Hash) }
        return error if error
      end
    when 'shape'
      return excel_error('#VALUE!') if size.nil?
    end
  end

  total = 0.0
  size.times do |index|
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
