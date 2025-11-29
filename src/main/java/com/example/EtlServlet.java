// This is a basic Java Servlet to act as the backend for your ETL tool.
// You will need to add the required libraries (JAR files) for JSON parsing, MySQL connectivity, 
// and the mxparser library to your project's `WEB-INF/lib` directory.
package com.example;

import java.io.BufferedReader;
import java.io.IOException;
import java.io.InputStreamReader;
import java.math.BigDecimal;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;
import java.util.stream.StreamSupport;

import jakarta.servlet.ServletException;
import jakarta.servlet.annotation.WebServlet;
import jakarta.servlet.http.HttpServlet;
import jakarta.servlet.http.HttpServletRequest;
import jakarta.servlet.http.HttpServletResponse;

// Import the mxparser library
import org.mariuszgromada.math.mxparser.*;

import org.json.JSONArray;
import org.json.JSONObject;

@WebServlet("/run")
public class EtlServlet extends HttpServlet {
    private static final long serialVersionUID = 1L;

    /**
     * Normalizes a key for consistent comparison.
     */
    private String normalizeKey(String key) {
        if (key == null) return "";
        return key.trim().replaceAll("_", " ").replaceAll("\\s+", " ").toUpperCase();
    }

    @Override
    protected void doPost(HttpServletRequest request, HttpServletResponse response) throws ServletException, IOException {
        response.setContentType("application/json");
        response.setCharacterEncoding("UTF-8");

        StringBuilder sb = new StringBuilder();
        String line;
        try (BufferedReader reader = request.getReader()) {
            while ((line = reader.readLine()) != null) {
                sb.append(line);
            }
        }

        JSONObject jsonResponse = new JSONObject();
        
        try {
            JSONObject plan = new JSONObject(sb.toString());
            JSONArray steps = plan.getJSONArray("steps");
            JSONArray hops = plan.getJSONArray("hops");
            JSONObject fileContents = plan.getJSONObject("fileContents");

            // Build maps for easy lookup
            Map<String, JSONObject> stepsMap = StreamSupport.stream(steps.spliterator(), false)
                .map(s -> (JSONObject) s)
                .collect(Collectors.toMap(s -> s.getString("id"), s -> s));

            Map<String, List<String>> parentMap = new HashMap<>();
            for (Object hopObj : hops) {
                JSONObject hop = (JSONObject) hopObj;
                String to = hop.getString("to");
                String from = hop.getString("from");
                parentMap.computeIfAbsent(to, k -> new ArrayList<>()).add(from);
            }

            // Find the final Table Output step
            JSONObject tableOutputStep = null;
            String tableOutputStepId = null;
            for (JSONObject step : stepsMap.values()) {
                if ("Table Output".equals(step.getString("type"))) {
                    tableOutputStep = step;
                    tableOutputStepId = step.getString("id");
                    break;
                }
            }

            if (tableOutputStep == null) {
                throw new Exception("No Table Output step found in transformation.");
            }

            // Recursively execute the plan to get the final data for the output step
            Map<String, List<Map<String, Object>>> memo = new HashMap<>();
            List<Map<String, Object>> finalData = executePlan(tableOutputStepId, stepsMap, parentMap, fileContents, memo);

            if (finalData.isEmpty()) {
                 jsonResponse.put("message", "Successfully inserted 0 rows. The transformation resulted in an empty dataset, likely due to a failing Merge Join step. Please check your join keys and data.");
                 response.setStatus(HttpServletResponse.SC_OK);
            } else {
                // --- Database Insertion Logic ---
                JSONObject outputConfig = tableOutputStep.getJSONObject("config");
                String connName = outputConfig.getString("connection");
                String tableName = outputConfig.getString("targetTable");
                JSONObject connections = plan.getJSONObject("connections");
                JSONObject dbConfig = connections.getJSONObject(connName);
                String url = String.format("jdbc:mysql://%s:%s/%s", dbConfig.getString("host"), dbConfig.getString("port"), dbConfig.getString("database"));

                Class.forName("com.mysql.cj.jdbc.Driver");
                
                try (Connection conn = DriverManager.getConnection(url, dbConfig.getString("user"), dbConfig.getString("password"))) {
                    if (outputConfig.optBoolean("truncate", false)) {
                        conn.createStatement().execute("TRUNCATE TABLE " + tableName);
                    }

                    JSONArray fieldMapping = outputConfig.getJSONArray("fieldMapping");
                    List<String> tableFields = new ArrayList<>();
                    List<String> streamFields = new ArrayList<>();

                    for (int i = 0; i < fieldMapping.length(); i++) {
                        JSONObject mapping = fieldMapping.getJSONObject(i);
                        tableFields.add(mapping.getString("tableField"));
                        streamFields.add(mapping.getString("streamField"));
                    }

                    String cols = String.join(", ", tableFields);
                    String placeholders = tableFields.stream().map(f -> "?").collect(Collectors.joining(", "));
                    String sql = "INSERT INTO " + tableName + " (" + cols + ") VALUES (" + placeholders + ")";
                    
                    try (PreparedStatement pstmt = conn.prepareStatement(sql)) {
                        for (Map<String, Object> row : finalData) {
                            for (int i = 0; i < streamFields.size(); i++) {
                                String streamFieldKey = streamFields.get(i);
                                
                                Object rawValue = row.entrySet().stream()
                                    .filter(entry -> normalizeKey(entry.getKey()).equals(normalizeKey(streamFieldKey)))
                                    .map(Map.Entry::getValue)
                                    .findFirst()
                                    .orElse(null);
                                
                                pstmt.setObject(i + 1, rawValue);
                            }
                            pstmt.addBatch();
                        }
                        
                        int[] result = pstmt.executeBatch();
                        long totalInserted = java.util.Arrays.stream(result).filter(c -> c >= 0).sum();
                        jsonResponse.put("message", "Successfully inserted " + totalInserted + " rows.");
                        response.setStatus(HttpServletResponse.SC_OK);
                    }
                }
            }

        } catch (Exception e) {
            jsonResponse.put("message", "Error executing transformation: " + e.getMessage());
            response.setStatus(HttpServletResponse.SC_INTERNAL_SERVER_ERROR);
            e.printStackTrace();
        }

        response.getWriter().write(jsonResponse.toString());
    }

    private List<Map<String, Object>> executePlan(String stepId, Map<String, JSONObject> stepsMap, Map<String, List<String>> parentMap, JSONObject fileContents, Map<String, List<Map<String, Object>>> memo) throws Exception {
        if (memo.containsKey(stepId)) {
            return memo.get(stepId);
        }

        JSONObject currentStep = stepsMap.get(stepId);
        if (currentStep == null) {
            throw new Exception("Step with ID " + stepId + " not found.");
        }
        String stepType = currentStep.getString("type");
        JSONObject stepConfig = currentStep.optJSONObject("config");
        if(stepConfig == null) stepConfig = new JSONObject();

        List<String> parentIds = parentMap.getOrDefault(stepId, new ArrayList<>());
        List<List<Map<String, Object>>> parentOutputs = new ArrayList<>();
        for (String parentId : parentIds) {
            parentOutputs.add(executePlan(parentId, stepsMap, parentMap, fileContents, memo));
        }

        List<Map<String, Object>> outputData;

        switch (stepType) {
            case "CSV Input":
            case "Excel Input":
                outputData = processInputStep(stepConfig, stepId, fileContents);
                break;
            case "Select Values":
                outputData = processSelectValues(parentOutputs.get(0), stepConfig);
                break;
            case "Merge Join":
                outputData = processMergeJoin(parentOutputs, parentIds, stepConfig);
                break;
             case "Calculator":
                outputData = processCalculator(parentOutputs.get(0), stepConfig);
                break;
            case "Table Output":
            default: // Pass-through for other transform types for now
                outputData = parentOutputs.isEmpty() ? new ArrayList<>() : parentOutputs.get(0);
                break;
        }

        memo.put(stepId, outputData);
        return outputData;
    }

    private List<Map<String, Object>> processInputStep(JSONObject stepConfig, String stepId, JSONObject fileContents) throws Exception {
        if (!fileContents.has(stepId)) {
            throw new Exception("Data for source step " + stepId + " not found in payload.");
        }
        JSONArray sourceDataJson = fileContents.getJSONArray(stepId);
        List<Map<String, Object>> data = new ArrayList<>();
        JSONArray sourceFieldsConfig = stepConfig.getJSONArray("fields");

        for (int i = 0; i < sourceDataJson.length(); i++) {
            Map<String, Object> rawRow = sourceDataJson.getJSONObject(i).toMap();
            Map<String, Object> typedRow = new HashMap<>();

            for (Map.Entry<String, Object> entry : rawRow.entrySet()) {
                String key = entry.getKey();
                Object rawValue = entry.getValue();
                
                String fieldType = "String";
                for (Object fieldConfObj : sourceFieldsConfig) {
                    JSONObject fieldConfig = (JSONObject) fieldConfObj;
                    if (normalizeKey(fieldConfig.getString("name")).equals(normalizeKey(key))) {
                        fieldType = fieldConfig.optString("type", "String");
                        break;
                    }
                }
                
                Object typedValue = null;
                if(rawValue != null) {
                    if (rawValue instanceof Number) {
                        Number numValue = (Number) rawValue;
                        switch (fieldType) {
                            case "Integer": typedValue = numValue.longValue(); break;
                            case "Number":
                            case "Float": // Added for discount/price fields
                                typedValue = numValue.doubleValue(); break;
                            default: typedValue = rawValue.toString(); break;
                        }
                    } else {
                        String stringValue = rawValue.toString();
                        if(!stringValue.trim().isEmpty()) {
                            switch (fieldType) {
                                case "Integer": typedValue = new BigDecimal(stringValue).longValue(); break;
                                case "Number": 
                                case "Float": // Added for discount/price fields
                                    typedValue = Double.parseDouble(stringValue); break;
                                default: typedValue = stringValue; break;
                            }
                        }
                    }
                }
                typedRow.put(key, typedValue);
            }
            data.add(typedRow);
        }
        return data;
    }
    
    private List<Map<String, Object>> processSelectValues(List<Map<String, Object>> inputData, JSONObject stepConfig) {
        JSONArray selection = stepConfig.optJSONArray("selection");
        JSONArray remove = stepConfig.optJSONArray("remove");
        JSONArray meta = stepConfig.optJSONArray("meta");

        List<Map<String, Object>> outputData = new ArrayList<>();

        for (Map<String, Object> inputRow : inputData) {
            Map<String, Object> workingRow = new HashMap<>(inputRow);

            // Create a map of renames from both "Select & Alter" and "Meta-data" tabs
            Map<String, String> renameMap = new HashMap<>();
            if (meta != null) {
                for (Object metaObj : meta) {
                    JSONObject m = (JSONObject) metaObj;
                    String originalName = m.getString("name");
                    String renameTo = m.optString("rename", originalName);
                    if (!renameTo.isEmpty()) {
                        renameMap.put(normalizeKey(originalName), renameTo);
                    }
                }
            }
            if (selection != null) {
                 for (Object selObj : selection) {
                    JSONObject sel = (JSONObject) selObj;
                    String originalName = sel.getString("name");
                    String renameTo = sel.optString("rename", originalName);
                    if (!renameTo.isEmpty()) {
                        renameMap.put(normalizeKey(originalName), renameTo);
                    }
                }
            }

            // Apply all renames first
            Map<String, Object> renamedRow = new HashMap<>();
            for (Map.Entry<String, Object> entry : workingRow.entrySet()) {
                String newKey = renameMap.getOrDefault(normalizeKey(entry.getKey()), entry.getKey());
                renamedRow.put(newKey, entry.getValue());
            }
            workingRow = renamedRow;

            // If "Select & Alter" is used, it defines the final fields to keep
            if (selection != null && !selection.isEmpty() && selection.getJSONObject(0).has("name")) {
                Map<String, Object> finalRow = new HashMap<>();
                for (Object selObj : selection) {
                    JSONObject sel = (JSONObject) selObj;
                    String originalName = sel.getString("name");
                    // The new name is either the rename value or the original name
                    String finalName = renameMap.getOrDefault(normalizeKey(originalName), originalName);
                    
                    if (workingRow.containsKey(finalName)) {
                        finalRow.put(finalName, workingRow.get(finalName));
                    }
                }
                workingRow = finalRow;
            }

            // Handle removals from the "Remove" tab
            if (remove != null) {
                for (Object remObj : remove) {
                    JSONObject rem = (JSONObject) remObj;
                    if (rem.optBoolean("remove", false)) {
                        String fieldToRemove = rem.getString("name");
                        // Important: check against the key set of the *final* working row
                        workingRow.keySet().removeIf(key -> normalizeKey(key).equals(normalizeKey(fieldToRemove)));
                    }
                }
            }

            outputData.add(workingRow);
        }
        return outputData;
    }

    private List<Map<String, Object>> processMergeJoin(List<List<Map<String, Object>>> parentOutputs, List<String> parentIds, JSONObject stepConfig) throws Exception {
        if (parentOutputs.size() != 2) {
            throw new Exception("Merge Join step requires exactly two parent steps.");
        }

        // Get the configured first and second step IDs from the UI
        String firstStepId = stepConfig.getString("firstStepId");
        String secondStepId = stepConfig.getString("secondStepId");

        // Find the index of each parent to correctly assign left and right data streams
        int firstIndex = parentIds.indexOf(firstStepId);
        int secondIndex = parentIds.indexOf(secondStepId);

        if (firstIndex == -1 || secondIndex == -1) {
            throw new Exception("Configured steps for Merge Join ("+firstStepId+", "+secondStepId+") were not found in the actual parent hops: " + parentIds);
        }

        List<Map<String, Object>> leftData = parentOutputs.get(firstIndex);
        List<Map<String, Object>> rightData = parentOutputs.get(secondIndex);

        String leftJoinKey = stepConfig.getJSONArray("keys1").getString(0);
        String rightJoinKey = stepConfig.getJSONArray("keys2").getString(0);
        
        // Build a lookup map from the right-side data. The key is converted to a String for robust, type-insensitive matching.
        Map<String, Map<String, Object>> rightDataMap = new HashMap<>();
        for(Map<String, Object> rightRow : rightData) {
            Object key = rightRow.entrySet().stream()
                .filter(e -> normalizeKey(e.getKey()).equals(normalizeKey(rightJoinKey)))
                .map(Map.Entry::getValue)
                .findFirst()
                .orElse(null);
            if (key != null) {
                rightDataMap.put(key.toString(), rightRow); // Use string representation of the key
            }
        }

        List<Map<String, Object>> outputData = new ArrayList<>();
        for (Map<String, Object> leftRow : leftData) {
            Object key = leftRow.entrySet().stream()
                .filter(e -> normalizeKey(e.getKey()).equals(normalizeKey(leftJoinKey)))
                .map(Map.Entry::getValue)
                .findFirst()
                .orElse(null);
            
            // For the lookup, also convert the left-side key to a String to match the map's keys.
            if (key != null && rightDataMap.containsKey(key.toString())) {
                Map<String, Object> mergedRow = new HashMap<>(leftRow);
                mergedRow.putAll(rightDataMap.get(key.toString()));
                outputData.add(mergedRow);
            }
        }
        return outputData;
    }

    private List<Map<String, Object>> processCalculator(List<Map<String, Object>> inputData, JSONObject stepConfig) throws Exception {
        JSONArray calculations = stepConfig.optJSONArray("calculations");
        if (calculations == null) {
            return inputData; // No calculations to perform
        }

        for (Map<String, Object> row : inputData) {
            for (Object calcObj : calculations) {
                JSONObject calc = (JSONObject) calcObj;
                String newFieldName = calc.getString("newField");
                String calculationFormula = calc.optString("calculation");
                String fieldA_Name = calc.optString("fieldA");
                String fieldB_Name = calc.optString("fieldB");

                if (calculationFormula.isEmpty() || fieldA_Name.isEmpty()) {
                    continue; // Skip if formula or primary field is missing
                }

                Object valAObj = row.entrySet().stream().filter(e -> normalizeKey(e.getKey()).equals(normalizeKey(fieldA_Name))).map(Map.Entry::getValue).findFirst().orElse(null);
                Object valBObj = null;
                if (!fieldB_Name.isEmpty()) {
                    valBObj = row.entrySet().stream().filter(e -> normalizeKey(e.getKey()).equals(normalizeKey(fieldB_Name))).map(Map.Entry::getValue).findFirst().orElse(null);
                }

                if (valAObj instanceof Number) {
                    // Use mxparser for robust, dynamic calculation
                    Argument a = new Argument("A", ((Number) valAObj).doubleValue());
                    Expression expression;

                    if (valBObj instanceof Number) {
                        Argument b = new Argument("B", ((Number) valBObj).doubleValue());
                        expression = new Expression(calculationFormula, a, b);
                    } else {
                        expression = new Expression(calculationFormula, a);
                    }

                    double result = expression.calculate();

                    if (Double.isNaN(result)) {
                        System.err.println("Could not evaluate formula '" + calculationFormula + "' for row: " + row + ". Result was NaN.");
                        row.put(newFieldName, null); // Set to null on calculation error
                    } else {
                        row.put(newFieldName, result);
                    }
                } else {
                     row.put(newFieldName, null); // Set to null if input fields are not numbers
                }
            }
        }
        return inputData;
    }
}

