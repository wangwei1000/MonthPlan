import java.util.HashMap;
import java.util.Map;

public class ActualCreateEntity {
    // <subchannel,qty>
    Map<String,Integer> ftwQtyMap = new HashMap<>();
    Map<String,Integer> appQtyMap = new HashMap<>();
    Map<String,Integer> eqpQtyMap = new HashMap<>();
    public Map<String,Integer>[] getDivisionArray(){
        return new Map[]{ftwQtyMap,appQtyMap,eqpQtyMap};
    }

}
