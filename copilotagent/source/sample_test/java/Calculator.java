package demo;
public class Calculator implements Operation {
    public int add(int a, int b) {
        return a + b;
    }
    public int add(int a, int b, int c) {
        return add(add(a, b), c);
    }
    private String label() {
        return "sum";
    }
}
