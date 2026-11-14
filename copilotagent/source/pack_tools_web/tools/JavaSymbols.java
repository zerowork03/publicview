import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;
import javax.tools.*;
import com.sun.source.tree.*;
import com.sun.source.util.*;
import com.sun.tools.javac.api.BasicJavacTask;
import com.sun.tools.javac.parser.Scanner;
import com.sun.tools.javac.parser.ScannerFactory;
import com.sun.tools.javac.parser.Tokens.Comment;
import com.sun.tools.javac.parser.Tokens.Token;
import com.sun.tools.javac.parser.Tokens.TokenKind;

/**
 * JDK syntax-tree inventory and comment list. No semantic analysis or dependency resolution.
 *
 * Output lines (cells are Base64 UTF-8, tab separated; the first cell is a plain marker):
 *   S  kind, package, class, method, signature, file, line, return_type, parameter_types
 *      one row per class / method / constructor, from the syntax tree (TreePathScanner)
 *   C  kind, file, line, end_line, text
 *      one row per comment, from javac's own tokenizer (Scanner). javac keeps comments as
 *      comment tokens attached to the next token (Token.comments), not as syntax-tree nodes.
 *      Comments are listed as they are; they are not linked to classes or methods.
 *      kind = line_comment (//), block_comment, javadoc
 *
 * Usage: java JavaSymbols <file-list.txt> [--lenient]
 *   default   : any syntax error -> exit 2, nothing printed (no partial inventory)
 *   --lenient : files with syntax errors are skipped; "SKIP\t<file>\t<message>" goes to stderr
 * JDK 9+: compile and run with --add-exports jdk.compiler/com.sun.tools.javac.{api,parser,util}=ALL-UNNAMED
 */
public class JavaSymbols {
    public static void main(String[] args) throws Exception {
        boolean lenient = args.length > 1 && "--lenient".equals(args[1]);
        JavaCompiler compiler = ToolProvider.getSystemJavaCompiler();
        if (compiler == null) throw new IllegalStateException("Full JDK required");
        DiagnosticCollector<JavaFileObject> diagnostics = new DiagnosticCollector<JavaFileObject>();
        // Rows are buffered per file so that files with syntax errors can be dropped as a whole.
        Map<String, List<String>> rowsByFile = new LinkedHashMap<String, List<String>>();
        try (StandardJavaFileManager fm = compiler.getStandardFileManager(diagnostics, Locale.ROOT, StandardCharsets.UTF_8)) {
            List<String> paths = Files.readAllLines(Paths.get(args[0]), StandardCharsets.UTF_8);
            JavacTask task = (JavacTask) compiler.getTask(null, fm, diagnostics,
                Arrays.asList("-proc:none", "-encoding", "UTF-8"), null, fm.getJavaFileObjectsFromStrings(paths));
            Trees trees = Trees.instance(task);
            ScannerFactory scanners = ScannerFactory.instance(((BasicJavacTask) task).getContext());
            for (CompilationUnitTree unit : task.parse()) {
                String file = Paths.get(unit.getSourceFile().toUri()).toString();
                String text = unit.getSourceFile().getCharContent(true).toString();
                List<String> rows = new ArrayList<String>();
                rowsByFile.put(file, rows);
                new Symbols(trees, unit, file, rows).scan(unit, null);
                comments(scanners, text, unit.getLineMap(), file, rows);
            }
        }
        Map<String, String> broken = new LinkedHashMap<String, String>();
        for (Diagnostic<? extends JavaFileObject> d : diagnostics.getDiagnostics()) {
            if (d.getKind() != Diagnostic.Kind.ERROR) continue;
            String file = d.getSource() == null ? "" : Paths.get(d.getSource().toUri()).toString();
            if (!broken.containsKey(file)) broken.put(file, d.toString().replace('\r', ' ').replace('\n', ' '));
        }
        if (!broken.isEmpty() && !lenient) {
            for (String msg : broken.values()) System.err.println(msg);
            System.exit(2);
        }
        StringBuilder out = new StringBuilder();
        for (Map.Entry<String, List<String>> e : rowsByFile.entrySet()) {
            if (broken.containsKey(e.getKey())) {
                System.err.println("SKIP\t" + e.getKey() + "\t" + broken.get(e.getKey()));
                continue;
            }
            for (String r : e.getValue()) out.append(r).append('\n');
        }
        System.out.print(out);
        System.out.flush();
    }

    static String row(String marker, String... cells) {
        StringBuilder sb = new StringBuilder(marker);
        for (String s : cells) sb.append('\t').append(Base64.getEncoder().encodeToString(s.getBytes(StandardCharsets.UTF_8)));
        return sb.toString();
    }

    /** Classes, methods and constructors from the syntax tree. */
    static final class Symbols extends TreePathScanner<Void, Void> {
        final Trees trees;
        final CompilationUnitTree unit;
        final String file, pkg;
        final List<String> rows;
        final Deque<String> owners = new ArrayDeque<String>();

        Symbols(Trees trees, CompilationUnitTree unit, String file, List<String> rows) {
            this.trees = trees;
            this.unit = unit;
            this.file = file;
            this.pkg = unit.getPackageName() == null ? "" : unit.getPackageName().toString();
            this.rows = rows;
        }

        long line(Tree node) {
            return unit.getLineMap().getLineNumber(trees.getSourcePositions().getStartPosition(unit, node));
        }

        String location(Tree node) {
            long start = trees.getSourcePositions().getStartPosition(unit, node);
            return line(node) + ":" + unit.getLineMap().getColumnNumber(start);
        }

        void emit(String kind, Tree node, String method, String signature, String ret, String params) {
            rows.add(row("S", kind, pkg, owners.peek(), method, signature, file, Long.toString(line(node)), ret, params));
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
    }

    /**
     * Comments from javac's tokenizer. Each token carries the comments written before it (Token.comments,
     * newest first). Between two tokens there is only white space and those comments, so the comment text
     * is taken from that gap; string / char literals are tokens and can never be mistaken for comments.
     */
    static void comments(ScannerFactory scanners, String text, LineMap lines, String file, List<String> rows) {
        Scanner scanner = scanners.newScanner(text, true);
        int prevEnd = 0;
        while (true) {
            scanner.nextToken();
            Token t = scanner.token();
            boolean eof = t.kind == TokenKind.EOF;
            int gapEnd = eof ? text.length() : Math.min(t.pos, text.length());
            // Style names differ by JDK (JAVADOC in 8-22; JAVADOC_BLOCK / JAVADOC_LINE for /// in 23+), so use the name.
            List<String> styles = new ArrayList<String>();
            if (t.comments != null) for (Comment c : t.comments) styles.add(0, kindOf(c.getStyle().name()));   // -> source order
            List<int[]> found = gapComments(text, prevEnd, gapEnd);
            for (int i = 0; i < found.size(); i++) {
                int s = found.get(i)[0], e = found.get(i)[1];
                String body = text.substring(s, e);
                String kind = styles.size() == found.size() ? styles.get(i)
                    : body.startsWith("//") ? "line_comment"
                    : body.startsWith("/**") && !body.startsWith("/**/") ? "javadoc" : "block_comment";
                rows.add(row("C", kind, file, Long.toString(lines.getLineNumber(s)),
                    Long.toString(lines.getLineNumber(Math.max(s, e - 1))), clean(body)));
            }
            if (eof) break;
            prevEnd = Math.max(prevEnd, t.endPos);
        }
    }

    static String kindOf(String styleName) {
        return styleName.startsWith("JAVADOC") ? "javadoc" : "LINE".equals(styleName) ? "line_comment" : "block_comment";
    }

    /** Comment ranges inside a gap between two tokens (the gap holds only white space and comments). */
    static List<int[]> gapComments(String text, int from, int to) {
        List<int[]> list = new ArrayList<int[]>();
        int i = from;
        while (i < to - 1) {
            if (text.charAt(i) == '/' && text.charAt(i + 1) == '/') {
                int j = i;
                while (j < to && text.charAt(j) != '\n' && text.charAt(j) != '\r') j++;
                list.add(new int[] {i, j});
                i = j;
            } else if (text.charAt(i) == '/' && text.charAt(i + 1) == '*') {
                int j = text.indexOf("*/", i + 2);
                j = j < 0 || j + 2 > to ? to : j + 2;
                list.add(new int[] {i, j});
                i = j;
            } else {
                i++;
            }
        }
        return list;
    }

    /** Remove comment markers and leading '*', join the lines with a space. */
    static String clean(String s) {
        String t = s.trim();
        if (t.startsWith("//")) t = t.replaceFirst("^/+", "");
        else if (t.startsWith("/*")) t = t.substring(2, t.endsWith("*/") && t.length() >= 4 ? t.length() - 2 : t.length());
        StringBuilder sb = new StringBuilder();
        for (String l : t.split("\r\n|\r|\n")) {
            String x = l.trim().replaceFirst("^\\*+", "").trim();
            if (x.isEmpty()) continue;
            if (sb.length() > 0) sb.append(' ');
            sb.append(x);
        }
        return sb.toString();
    }
}
