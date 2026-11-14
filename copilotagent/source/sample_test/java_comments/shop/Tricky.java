package shop;

/** 文字列やコメント内の記号の扱い */
public class Tricky {
    String url = "http://example.com/*not a comment*/"; // URL の後ろのコメント
    char slash = '/';

    String text() {
        /* メソッド内のコメント */
        return "// not a comment either" + slash; /* 文の後ろ */
    }
}
// 最後の行のコメント (改行なし)