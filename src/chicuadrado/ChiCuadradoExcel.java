package chicuadrado;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import java.io.File;
import java.io.FileInputStream;
import java.util.*;

public class ChiCuadradoExcel {
    public static void main(String[] args) {

        try {

            JFileChooser fileChooser = new JFileChooser();
            fileChooser.setDialogTitle("Selecciona el archivo Excel (.xlsx)");
            if (fileChooser.showOpenDialog(null) != JFileChooser.APPROVE_OPTION) return;

            File archivo = fileChooser.getSelectedFile();
            FileInputStream fis = new FileInputStream(archivo);
            Workbook wb = new XSSFWorkbook(fis);
            Sheet hoja = wb.getSheetAt(0);

            Map<String, Map<String, Double>> tablaObservada = new LinkedHashMap<>();
            Set<String> categoriasEdad = new TreeSet<>();
            Set<String> categoriasGenero = new TreeSet<>();

            for (int i = 1; i <= hoja.getLastRowNum(); i++) {
                Row fila = hoja.getRow(i);
                if (fila == null) continue;
                String edad = fila.getCell(0).getStringCellValue();
                String genero = fila.getCell(1).getStringCellValue();

                categoriasEdad.add(edad);
                categoriasGenero.add(genero);

                tablaObservada.putIfAbsent(edad, new LinkedHashMap<>());
                Map<String, Double> filaMap = tablaObservada.get(edad);
                filaMap.put(genero, filaMap.getOrDefault(genero, 0.0) + 1.0);
            }

            Map<String, Double> totalGenero = new HashMap<>();
            Map<String, Double> totalEdad = new HashMap<>();
            double total = 0.0;

            for (String edad : categoriasEdad) {
                double sumaFila = 0.0;
                for (String genero : categoriasGenero) {
                    double val = tablaObservada.getOrDefault(edad, Collections.emptyMap()).getOrDefault(genero, 0.0);
                    sumaFila += val;
                    totalGenero.put(genero, totalGenero.getOrDefault(genero, 0.0) + val);
                }
                totalEdad.put(edad, sumaFila);
                total += sumaFila;
            }

            Map<String, Map<String, Double>> tablaEsperada = new LinkedHashMap<>();
            Map<String, Map<String, Double>> tablaContribucion = new LinkedHashMap<>();
            double chi2 = 0.0;

            for (String edad : categoriasEdad) {
                tablaEsperada.putIfAbsent(edad, new LinkedHashMap<>());
                tablaContribucion.putIfAbsent(edad, new LinkedHashMap<>());

                for (String genero : categoriasGenero) {
                    double esperada = totalEdad.get(edad) * totalGenero.get(genero) / total;
                    double observada = tablaObservada.getOrDefault(edad, Collections.emptyMap()).getOrDefault(genero, 0.0);
                    double contribucion = Math.pow(observada - esperada, 2) / esperada;
                    chi2 += contribucion;

                    tablaEsperada.get(edad).put(genero, esperada);
                    tablaContribucion.get(edad).put(genero, contribucion);
                }
            }

            System.out.println("=== Tabla Observada ===");
            mostrarTabla(tablaObservada, categoriasEdad, categoriasGenero, true);

            System.out.println("\n=== Tabla Esperada ===");
            mostrarTabla(tablaEsperada, categoriasEdad, categoriasGenero, false);

            System.out.println("\n=== Tabla de Contribuciones al chi-cuadrado ===");
            mostrarTabla(tablaContribucion, categoriasEdad, categoriasGenero, false);

            int df = (categoriasEdad.size() - 1) * (categoriasGenero.size() - 1);
            
            
            double chiCritico = 5.991; 
            
            System.out.printf("\nChi-cuadrado total (Calculado)=%.2f\n", chi2);
            System.out.printf("Valor Crítico (Tabla) = %.3f (para df=%d)\n", chiCritico, df); // Imprime el valor crítico

            String decisionTexto;
            String hipotesisFinal;

            
            if (chi2 > chiCritico) {
                decisionTexto = "Rechazar H0";
                hipotesisFinal = "H₁ (Sí hay relación)";
            } else {
                decisionTexto = "No rechazar H0";
                hipotesisFinal = "H₀ (No hay relación)";
            }

            System.out.println("Decisión: " + decisionTexto);
            System.out.println("Hipótesis Seleccionada: " + hipotesisFinal);


            System.out.println("\n=== Hipótesis ===");
            System.out.println("H₀ (Nula): No hay relación entre el grupo de edad y el género de película favorito. Las preferencias son independientes de la edad.");
            System.out.println("H₁ (Alternativa): Sí hay relación entre el grupo de edad y el género de película favorito.");

            wb.close();
            fis.close();

        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private static void mostrarTabla(Map<String, Map<String, Double>> tabla,
                                     Set<String> filas,
                                     Set<String> columnas,
                                     boolean esEntero) {

        List<String> listaFilas = new ArrayList<>(filas);
        List<String> listaColumnas = new ArrayList<>(columnas);

        System.out.print(String.format("%-18s", "Edad/Gen")); 
        for (String col : listaColumnas) {
            System.out.print(String.format("%-12s", col));
        }
        System.out.println("Total");

        for (String fila : listaFilas) {
            System.out.print(String.format("%-18s", fila)); 
            double sumaFila = 0.0;
            for (String col : listaColumnas) {
                double valor = tabla.getOrDefault(fila, Collections.emptyMap()).getOrDefault(col, 0.0);
                sumaFila += valor;
                if (esEntero) {
                    System.out.print(String.format("%-12d", (int) valor));
                } else {
                    System.out.print(String.format("%-12.2f", valor));
                }
            }
            System.out.println(String.format("%-12.2f", sumaFila));
        }

        System.out.print(String.format("%-18s", "Total")); 
        double sumaTotal = 0.0;
        for (String col : listaColumnas) {
            double sumaCol = 0.0;
            for (String fila : listaFilas) {
                sumaCol += tabla.getOrDefault(fila, Collections.emptyMap()).getOrDefault(col, 0.0);
            }
            sumaTotal += sumaCol;
            if (esEntero) {
                System.out.print(String.format("%-12d", (int) sumaCol));
            } else {
                System.out.print(String.format("%-12.2f", sumaCol));
            }
        }
        System.out.println(String.format("%-12.2f", sumaTotal));
    }
}