import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;
import javax.tools.*;
import com.sun.source.tree.*;
import com.sun.source.util.*;

/** JDK syntax-tree inventory. No semantic analysis or dependency resolution. */
public class JavaSymbols {
    static PrintWriter out;
    static void row(String... cells) {
        List<String> encoded = new ArrayList<String>();
        for (String s : cells) encoded.add(Base64.getEncoder().encodeToString(s.getBytes(StandardCharsets.UTF_8)));
        out.println(String.join("\t", encoded));
    }
    public static void main(String[] args) throws Exception {
        JavaCompiler compiler = ToolProvider.getSystemJavaCompiler();
        if (compiler == null) throw new IllegalStateException("Full JDK required");
        DiagnosticCollector<JavaFileObject> diagnostics = new DiagnosticCollector<JavaFileObject>();
        // Buffer output: a syntax error must not produce a partial inventory.
        StringWriter buffer = new StringWriter();
        out = new PrintWriter(buffer);
        try (StandardJavaFileManager fm = compiler.getStandardFileManager(diagnostics, Locale.ROOT, StandardCharsets.UTF_8)) {
            List<String> paths = Files.readAllLines(Paths.get(args[0]), StandardCharsets.UTF_8);
            JavacTask task = (JavacTask) compiler.getTask(null, fm, diagnostics,
                Arrays.asList("-proc:none", "-encoding", "UTF-8"), null, fm.getJavaFileObjectsFromStrings(paths));
            final Trees trees = Trees.instance(task);
            for (final CompilationUnitTree unit : task.parse()) {
                final String pkg = unit.getPackageName() == null ? "" : unit.getPackageName().toString();
                final String file = Paths.get(unit.getSourceFile().toUri()).toString();
                new TreePathScanner<Void, Void>() {
                    final Deque<String> owners = new ArrayDeque<String>();
                    long line(Tree node) {
                        return unit.getLineMap().getLineNumber(trees.getSourcePositions().getStartPosition(unit, node));
                    }
                    String location(Tree node) {
                        long start = trees.getSourcePositions().getStartPosition(unit, node);
                        return line(node) + ":" + unit.getLineMap().getColumnNumber(start);
                    }
                    void emit(String kind, Tree node, String method, String signature, String ret, String params) {
                        row(kind, pkg, owners.peek(), method, signature, file, Long.toString(line(node)), ret, params);
                    }
                    @Override public Void visitClass(ClassTree node, Void unused) {
                        String name = node.getSimpleName().toString();
                        Tree parent = getCurrentPath().getParentPath().getLeaf();
                        if (name.isEmpty()) name = "anonymous@" + location(node);
                        else if (!(parent instanceof ClassTree) && !(parent instanceof CompilationUnitTree)) name += "@" + location(node);
                        owners.push(owners.isEmpty() ? name : owners.peek() + "$" + name);
                        emit(node.getKind().name().toLowerCase(Locale.ROOT), node, "", "", "", "");
                        super.visitClass(node, unused);
                        owners.pop();
                        return null;
                    }
                    @Override public Void visitMethod(MethodTree node, Void unused) {
                        if (owners.isEmpty()) return null;
                        boolean ctor = node.getReturnType() == null;
                        String name = ctor ? "<init>" : node.getName().toString();
                        List<String> params = new ArrayList<String>();
                        for (VariableTree p : node.getParameters()) params.add(p.getType().toString());
                        String parameters = String.join(", ", params);
                        emit(ctor ? "constructor" : "method", node, name, name + "(" + parameters + ")",
                            ctor ? "" : node.getReturnType().toString(), parameters);
                        return super.visitMethod(node, unused);
                    }
                }.scan(unit, null);
            }
        }
        boolean errors = false;
        for (Diagnostic<?> d : diagnostics.getDiagnostics()) {
            if (d.getKind() == Diagnostic.Kind.ERROR) { System.err.println(d); errors = true; }
        }
        if (errors) System.exit(2);
        out.flush();
        System.out.print(buffer.toString());
    }
}
