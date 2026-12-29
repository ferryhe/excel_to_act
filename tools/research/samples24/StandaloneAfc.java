import java.io.*;
import java.nio.file.*;
import java.util.*;
import org.formulacompiler.runtime.FormulaRuntime;
import org.formulacompiler.spreadsheet.*;

/** Compile and replay in separate JVMs. Bindings contain coordinates, types and optional input. */
public class StandaloneAfc {
    public static class In {
        private final double value;
        public In(double value) { this.value = value; }
        public double amount() { return value; }
    }
    public static abstract class Out {
        public double number(int i) { throw new IllegalArgumentException(); }
        public String text(int i) { throw new IllegalArgumentException(); }
        public boolean flag(int i) { throw new IllegalArgumentException(); }
    }
    public static void main(String[] args) throws Exception {
        List<String> rows = Files.readAllLines(Paths.get("bindings.tsv"));
        String[] edit = rows.remove(0).split("\t");
        boolean repeat = args.length == 1 && args[0].equals("--repeat");
        if (args.length == 1 && !repeat) {
            EngineBuilder builder = SpreadsheetCompiler.newEngineBuilder();
            builder.loadSpreadsheet(new File(args[0]));
            builder.setInputClass(In.class);
            builder.setOutputClass(Out.class);
            Spreadsheet book = builder.getSpreadsheet();
            SpreadsheetBinder.Section root = builder.getRootBinder();
            if (edit.length > 1) root.defineInputCell(book.getCellA1(edit[0]), In.class.getMethod("amount"));
            for (int i = 0; i < rows.size(); i++) {
                String[] fields = rows.get(i).split("\t");
                root.defineOutputCell(book.getCellA1(fields[1]), Out.class.getMethod(fields[0], int.class), i);
            }
            try (OutputStream stream = new FileOutputStream("model.jar")) {
                builder.compile().saveTo(stream);
            }
            return;
        }
        try (InputStream stream = new FileInputStream("model.jar")) {
            In input = new In(edit.length > 1 ? Double.parseDouble(edit[1]) : 0);
            org.formulacompiler.runtime.ComputationFactory factory = FormulaRuntime.loadEngine(stream).getComputationFactory();
            for (int n = 0; n < (repeat ? 6 : 1); n++) {
                long start = System.nanoTime();
                Out out = (Out)factory.newComputation(input);
                Object[] values = new Object[rows.size()];
                for (int i = 0; i < rows.size(); i++) {
                    String key = rows.get(i);
                    try {
                        if (key.startsWith("number")) values[i] = out.number(i);
                        else if (key.startsWith("flag")) values[i] = out.flag(i);
                        else values[i] = out.text(i);
                    } catch (RuntimeException error) {
                        System.err.println(error);
                    }
                }
                long elapsed = System.nanoTime() - start;
                if (repeat) System.out.println("ns\t" + elapsed);
                for (int i = 0; i < values.length; i++)
                    if (values[i] != null) System.out.println(i + "\t" + values[i]);
            }
        }
    }
}
