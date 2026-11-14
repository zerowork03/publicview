/*
 * File header comment (before package).
 */
package shop;

import java.util.ArrayList;
import java.util.List;

/**
 * 注文。明細の一覧と合計を持つ。
 * @author sample
 */
// 行コメント: クラスの補足
public class Order implements Priced {
    private final List<Item> items = new ArrayList<Item>(); // 明細 (行末コメントは次の宣言に含めない)

    /** 空の注文を作る。 */
    public Order() {
    }

    // 明細を追加する
    public Order add(Item item) {
        items.add(item);
        return this;
    }

    /* 複数をまとめて追加する
       (ブロックコメント・複数行) */
    public Order add(Item... more) {
        for (Item i : more) {
            add(i);
        }
        return this;
    }

    /** 合計金額。 */
    // 税は含まない
    @Override
    public int total() {
        int sum = 0;
        for (Item i : items) {
            sum += i.price * i.count;
        }
        return sum;
    }

    public List<Item> items() {
        return items;
    }

    /** 注文の明細。 */
    public static class Item {
        final String name;
        final int price;
        final int count;

        // 商品名・単価・個数
        public Item(String name, int price, int count) {
            this.name = name;
            this.price = price;
            this.count = count;
        }
    }

    /** 注文の状態 */
    public enum Status {
        NEW, PAID, SHIPPED;

        /** 出荷済みか */
        public boolean done() {
            return this == SHIPPED;
        }
    }
}
