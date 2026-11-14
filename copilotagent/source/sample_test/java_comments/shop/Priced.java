package shop;

import java.util.Map;

/** 金額を持つもの。 */
public interface Priced {
    // 合計金額を返す
    int total();

    /** 税込み金額 (default メソッド) */
    default int withTax(int ratePercent) {
        return total() * (100 + ratePercent) / 100;
    }

    /** 名前ごとの金額 (ジェネリクス) */
    static <K> Map<K, Integer> byKey(Map<K, Integer> source) {
        return source;
    }
}
