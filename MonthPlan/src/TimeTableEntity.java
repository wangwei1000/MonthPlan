import java.util.*;

public class TimeTableEntity {

    public FlowPoint createFlow = new FlowPoint();
    public FlowPoint receiveFlow = new FlowPoint();
    public FlowPoint tiiFlow = new FlowPoint();
    public FlowPoint[] getFlowArray(){
        return new FlowPoint[]{createFlow,receiveFlow,tiiFlow};
    }

    public static class FlowPoint{
        // <子account,月份>
        public Map<String,Integer> topSport = new HashMap<>();
        public Map<String,Integer> ya = new HashMap<>();
        public Map<String,Integer> pousheng = new HashMap<>();
        public Map<String,Integer> rpoc = new HashMap<>();
        public Map<String,Integer>[] getPeArray(){
            return new Map[]{topSport,ya,pousheng,rpoc};
        }

    }
}
