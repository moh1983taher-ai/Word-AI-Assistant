package main

import (
 "net/http"
 "os"
 "path/filepath"
)

func main() {
 cwd, _ := os.Getwd()
 if filepath.Base(cwd) != "DuckAI" || os.Getenv("SERVER_HOST") != "127.0.0.1" || os.Getenv("SERVER_PORT") != "18080" { os.Exit(2) }
 f, err := os.OpenFile("starts.txt", os.O_CREATE|os.O_APPEND|os.O_WRONLY, 0600)
 if err != nil { panic(err) }
 f.WriteString("start\n")
 f.Close()
 http.HandleFunc("/v1/models", func(w http.ResponseWriter, r *http.Request) {
  w.Header().Set("Content-Type","application/json")
  w.Write([]byte(`{"data":[{"id":"test-model"}]}`))
 })
 panic(http.ListenAndServe("127.0.0.1:18080", nil))
}
