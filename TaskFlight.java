package tareavuelos;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

import java.io.FileInputStream;
import java.io.IOException;
import java.util.Calendar;
import java.util.Comparator;
import java.util.Date;
import java.util.LinkedList;

/*
    deps: implementation("org.apache.poi:poi-ooxml:5.4.1")
 */

class Flight {
    private String name;
    private String origen;
    private String destination;
    private Date dateTimeArrival;
    private Integer countPassengers;

    public String getName() {
        return name;
    }

    public void setName(String name) {
        this.name = name;
    }

    public String getOrigen() {
        return origen;
    }

    public void setOrigen(String origen) {
        this.origen = origen;
    }

    public String getDestination() {
        return destination;
    }

    public void setDestination(String destination) {
        this.destination = destination;
    }

    public Date getDateTimeArrival() {
        return dateTimeArrival;
    }

    public void setDateTimeArrival(Date dateTimeArrival) {
        this.dateTimeArrival = dateTimeArrival;
    }

    public Integer getCountPassengers() {
        return countPassengers;
    }

    public void setCountPassengers(Integer countPassengers) {
        this.countPassengers = countPassengers;
    }

    @Override
    public String toString() {
        return "Flight{" +
                "name='" + name + '\'' +
                ", origen='" + origen + '\'' +
                ", destination='" + destination + '\'' +
                ", dateTimeArrival=" + dateTimeArrival +
                ", countPassengers=" + countPassengers +
                '}';
    }
}

public class TaskFlight {
    public static void main(String[] args) {
        LinkedList<Flight> flightsList = getFlights();

        Flight flight = flightsList.pollFirst();
        if (flight == null) {
            System.err.println("f == null");
            System.exit(1);
        }

        flightsList.sort(Comparator.comparing(Flight::getDateTimeArrival));
        flightsList.forEach(System.out::println);

        Flight lastFlight = flightsList.peekLast();
        if (lastFlight == null) {
            System.err.println("Could find the last flight: " + lastFlight);
        }
        System.out.println("lastFlight = " + lastFlight);

        flightsList.sort(Comparator.comparing(Flight::getCountPassengers));
        flightsList.forEach(System.out::println);

        Flight hasTheFewestPassengers = flightsList.peekFirst();
        if (hasTheFewestPassengers == null) {
            System.err.println("Could find the flight with fewest passengers: " + hasTheFewestPassengers);
        }
        System.out.println("hasTheFewestPassengers = " + hasTheFewestPassengers);
    }

    private static Date getDateFromFlightsDate(String dateTimeArrival) {
        Calendar calendar = Calendar.getInstance();
        String[] sDateElem;
        sDateElem = dateTimeArrival.split(" ");

        // special stupid case, malformed file
        if (sDateElem[0].length() > 3) {
            String zero, one;
            zero = sDateElem[0].substring(0, 3) + " ";
            one = sDateElem[0].substring(3);
            sDateElem[0] = zero + one;
            StringBuilder dateTimeArrivalBuilder = new StringBuilder();
            for (String s : sDateElem) {
                dateTimeArrivalBuilder.append(s).append(" ");
            }
            dateTimeArrival = dateTimeArrivalBuilder.toString();
            sDateElem = dateTimeArrival.split(" ");
        }
        int e = 1;
        int date = Integer.parseInt(sDateElem[e]);

        String sMonth = sDateElem[++e];
        if (sMonth.startsWith("Ene")) calendar.set(Calendar.MONTH, Calendar.JANUARY);
        else if (sMonth.startsWith("Feb")) calendar.add(Calendar.MONTH, Calendar.FEBRUARY);
        else if (sMonth.startsWith("Mar")) calendar.set(Calendar.MONTH, Calendar.MARCH);
        else if (sMonth.startsWith("Abr")) calendar.set(Calendar.MONTH, Calendar.APRIL);
        else if (sMonth.startsWith("May")) calendar.set(Calendar.MONTH, Calendar.MAY);
        else if (sMonth.startsWith("Jun")) calendar.set(Calendar.MONTH, Calendar.JUNE);
        else if (sMonth.startsWith("Jul")) calendar.set(Calendar.MONTH, Calendar.JULY);
        else if (sMonth.startsWith("Ago")) calendar.set(Calendar.MONTH, Calendar.AUGUST);
        else if (sMonth.startsWith("Sep")) calendar.set(Calendar.MONTH, Calendar.SEPTEMBER);
        else if (sMonth.startsWith("Oct")) calendar.set(Calendar.MONTH, Calendar.OCTOBER);
        else if (sMonth.startsWith("Nov")) calendar.set(Calendar.MONTH, Calendar.NOVEMBER);
        else if (sMonth.startsWith("Dic")) calendar.set(Calendar.MONTH, Calendar.DECEMBER);
        else System.err.println("Could not parse the month: " + sMonth);

        int year = Integer.parseInt(String.copyValueOf(sDateElem[++e].toCharArray(), 0, 4));
        calendar.set(Calendar.YEAR, year);

        String time = String.copyValueOf(sDateElem[e].toCharArray(), 4, sDateElem[e].length() - 4);
        String[] hrsMin = time.split(":");
        int hrs = Integer.parseInt(hrsMin[0]);
        int min = Integer.parseInt(hrsMin[1]);

        calendar.set(Calendar.DATE, date);
        calendar.set(Calendar.HOUR, hrs);
        calendar.set(Calendar.MINUTE, min);
        return calendar.getTime();
    }

    private static LinkedList<Flight> getFlights() {
        LinkedList<Flight> flightList = new LinkedList<>();
        String fileName = "src/main/java/tareavuelos/vuelos.xlsx";
        try (FileInputStream fis = new FileInputStream(fileName)) {
            Workbook wb = WorkbookFactory.create(fis);
            for (Sheet s : wb) {
                for (int i = 1; i < s.getLastRowNum(); ++i) {
                    int j = 0;
                    Row r = s.getRow(i);
                    Flight f = new Flight();
                    f.setName(r.getCell(j++).getStringCellValue());
                    f.setOrigen(r.getCell(j++).getStringCellValue());
                    f.setDestination(r.getCell(j++).getStringCellValue());
                    f.setDateTimeArrival(getDateFromFlightsDate(r.getCell(j++).getStringCellValue() + r.getCell(j++).getStringCellValue()));
                    f.setCountPassengers((int) r.getCell(j++).getNumericCellValue());
                    flightList.add(f);
                }
            }
        } catch (IOException e) {
            throw new RuntimeException(e);
        }
        return flightList;
    }

}
