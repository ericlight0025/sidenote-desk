package demo;

/** 虛構範例：計算訂單金額。 */
public class OrderCalculator {
    private static final double TAX_RATE = 0.05;

    public double total(double price, int qty) {
        double subtotal = price * qty;
        return subtotal * (1 + TAX_RATE);
    }
}
