public class ActualCreateEntity {
    public Division ftw = new Division();
    public Division app = new Division();
    public Division eqp = new Division();
    public Division[] getDivisionArray(){
        return new Division[]{ftw,app,eqp};
    }

    public static class Division{
        public int topsportQty;
        public int yaQty;
        public int poushengQty;
        public int rpocQty;

        public int[] getDivisionQty(){
            return new int[]{topsportQty,yaQty,poushengQty,rpocQty};
        }
    }
}
