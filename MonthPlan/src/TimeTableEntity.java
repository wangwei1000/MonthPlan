import java.util.*;
import java.util.stream.Collectors;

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

        /**
         * 经销商月份列表
         * @return
         */
        public List<Integer>[] getPeMonthsListArray(){
            return new List[]{getTopSportMonths(),getYaMonths(),getPoushengMonths(),getRpocMonths()};
        }
        public List<Integer> getTopSportMonths(){
            return topSport.values().stream()
                .sorted()
                .collect(Collectors.toList());
        }

        public List<Integer> getYaMonths(){
            return ya.values().stream()
                    .sorted()
                    .collect(Collectors.toList());
        }

        public List<Integer> getPoushengMonths(){
            return pousheng.values().stream()
                    .sorted()
                    .collect(Collectors.toList());
        }

        public List<Integer> getRpocMonths(){
            return rpoc.values().stream()
                    .sorted()
                    .collect(Collectors.toList());
        }

    }
}
