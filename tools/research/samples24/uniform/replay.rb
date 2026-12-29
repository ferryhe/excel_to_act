require 'json'
require_relative 'sheet'
targets = JSON.parse(File.read('targets.json'))
methods = targets.map { |a| a.downcase.gsub(/[^a-z0-9]/, '_') }
6.times do |n|
  start = Process.clock_gettime(Process::CLOCK_MONOTONIC, :nanosecond)
  sheet = Sheet.new
  values = methods.map { |name| sheet.public_send(name) rescue nil }
  ns = Process.clock_gettime(Process::CLOCK_MONOTONIC, :nanosecond) - start
  File.write("out#{n}.json", JSON.generate([ns, targets.zip(values).to_h]))
end
