package server

import (
	"context"
	"encoding/json"
	"fmt"
	"testing"
)

func TestToolSchemasOnlyUseItemsForArrays(t *testing.T) {
	excelServer := New("test")
	response := excelServer.server.HandleMessage(
		context.Background(),
		json.RawMessage(`{"jsonrpc":"2.0","id":1,"method":"tools/list","params":{}}`),
	)

	payload, err := json.Marshal(response)
	if err != nil {
		t.Fatalf("marshal tools/list response: %v", err)
	}

	var envelope struct {
		Result struct {
			Tools []struct {
				Name        string         `json:"name"`
				InputSchema map[string]any `json:"inputSchema"`
			} `json:"tools"`
		} `json:"result"`
	}
	if err := json.Unmarshal(payload, &envelope); err != nil {
		t.Fatalf("unmarshal tools/list response: %v", err)
	}
	if len(envelope.Result.Tools) == 0 {
		t.Fatal("tools/list returned no tools")
	}

	for _, tool := range envelope.Result.Tools {
		assertItemsBelongToArrays(t, tool.InputSchema, tool.Name)
	}
}

func assertItemsBelongToArrays(t *testing.T, node any, path string) {
	t.Helper()

	switch value := node.(type) {
	case map[string]any:
		if _, hasItems := value["items"]; hasItems {
			if schemaType, ok := value["type"].(string); !ok || schemaType != "array" {
				t.Errorf("%s has items but type is %v; Gemini requires type array", path, value["type"])
			}
		}
		for key, child := range value {
			assertItemsBelongToArrays(t, child, fmt.Sprintf("%s.%s", path, key))
		}
	case []any:
		for index, child := range value {
			assertItemsBelongToArrays(t, child, fmt.Sprintf("%s[%d]", path, index))
		}
	}
}
