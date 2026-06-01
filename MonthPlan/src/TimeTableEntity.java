import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import java.util.Set;

public class TimeTableEntity {

    public FlowPoint createFlow = new FlowPoint();
    public FlowPoint receiveFlow = new FlowPoint();
    public FlowPoint tiiFlow = new FlowPoint();
    public FlowPoint[] getFlowArray(){
        return new FlowPoint[]{createFlow,receiveFlow,tiiFlow};
    }

    public static class FlowPoint{
        // 月份
        public Set<Integer> topSport = new HashSet<>();
        public Set<Integer> ya = new HashSet<>();
        public Set<Integer> pousheng = new HashSet<>();
        public Set<Integer> rpoc = new HashSet<>();
        public Set<Integer>[] getPeArray(){
            return new Set[]{topSport,ya,pousheng,rpoc};
        }

    }
}
