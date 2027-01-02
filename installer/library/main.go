// Loopback transport for the three public, read-only MCP services.
package main

import (
 "bytes"
 "encoding/json"
 "io"
 "net/http"
 "time"
)

const address = "127.0.0.1:18081"
const origin = "https://moh1983taher-ai.github.io"

var endpoints = map[string]string{
 "aljam3": "https://aljam3.com/mcp",
 "shamela": "https://mcp.shamela.ws",
 "internet_archive": "https://internet-archive.caseyjhand.com/mcp",
}
var allowed = map[string]map[string]bool{
 "aljam3": {"search":true,"list_books":true,"get_book":true,"get_page":true,"list_authors":true,"list_categories":true,"list_libraries":true},
 "shamela": {"shamela_find":true,"shamela_find_scoped":true,"shamela_open":true,"shamela_open_many":true},
 "internet_archive": {"ia_search_book":true,"ia_search_items":true,"ia_get_item":true,"ia_get_text":true},
}

var client = http.Client{Timeout:45*time.Second, CheckRedirect:func(*http.Request,[]*http.Request)error{return http.ErrUseLastResponse}}
var slots = make(chan struct{},6)

func serve(w http.ResponseWriter,r *http.Request){
 if len(r.URL.Path)<2 {http.NotFound(w,r);return}
 endpoint:=endpoints[r.URL.Path[1:]]
 if endpoint=="" || r.Host!=address || r.Header.Get("Origin")!=origin {
  http.Error(w,"Forbidden",403);return
 }
 h:=w.Header()
 h.Set("Access-Control-Allow-Origin",origin)
 h.Set("Access-Control-Allow-Private-Network","true")
 h.Set("Access-Control-Allow-Headers","Content-Type, X-Research-Tools")
 h.Set("Access-Control-Allow-Methods","POST, OPTIONS")
 h.Set("Cache-Control","no-store")
 if r.Method=="OPTIONS"{w.WriteHeader(204);return}
 if r.Method!="POST" || r.Header.Get("X-Research-Tools")!="1" {http.Error(w,"Forbidden",403);return}
 var in struct{Method,Name string; Args map[string]interface{}}
 decoder:=json.NewDecoder(http.MaxBytesReader(w,r.Body,16384))
 decoder.UseNumber()
 if decoder.Decode(&in)!=nil {http.Error(w,"Invalid request",400);return}
 if in.Method=="archive/read" && r.URL.Path=="/internet_archive" {archiveRead(w,r,in.Args);return}
 rpc:=map[string]interface{}{"jsonrpc":"2.0","id":1,"method":in.Method,"params":map[string]interface{}{}}
 switch in.Method{
 case "initialize":
  rpc["params"]=map[string]interface{}{"protocolVersion":"2025-06-18","capabilities":map[string]string{},"clientInfo":map[string]string{"name":"ResearchTools","version":"1.4.0"}}
 case "notifications/initialized":
  delete(rpc,"id")
 case "tools/list":
 case "tools/call":
  if !allowed[r.URL.Path[1:]][in.Name] || in.Args==nil {http.Error(w,"Unknown tool",400);return}
  rpc["params"]=map[string]interface{}{"name":in.Name,"arguments":in.Args}
 default:http.Error(w,"Unknown method",400);return
 }
 select{case slots<-struct{}{}:defer func(){<-slots}();default:http.Error(w,"Busy",429);return}
 data,err:=json.Marshal(rpc)
 if err!=nil{http.Error(w,"Invalid parameters",400);return}
 req,err:=http.NewRequestWithContext(r.Context(),"POST",endpoint,bytes.NewReader(data))
 if err!=nil{http.Error(w,"Invalid endpoint",500);return}
 req.Header.Set("Content-Type","application/json")
 req.Header.Set("Accept","application/json, text/event-stream")
 if in.Method!="initialize"{req.Header.Set("MCP-Protocol-Version","2025-06-18")}
 transport:=client
 if in.Name=="ia_search_book" {transport.Timeout=95*time.Second}
 resp,err:=transport.Do(req)
 if err!=nil{http.Error(w,"Source unavailable",502);return}
 defer resp.Body.Close()
 if resp.StatusCode<200 || resp.StatusCode>=300 {http.Error(w,"Source error",resp.StatusCode);return}
 if in.Method=="notifications/initialized" {w.WriteHeader(204);return}
 h.Set("Content-Type","text/plain; charset=utf-8")
 h.Set("X-Content-Type-Options","nosniff")
 io.Copy(w,io.LimitReader(resp.Body,2<<20))
}

func main(){
 server:=http.Server{Addr:address,Handler:http.HandlerFunc(serve),ReadTimeout:8*time.Second,WriteTimeout:102*time.Second,IdleTimeout:30*time.Second,MaxHeaderBytes:16384}
 if err:=server.ListenAndServe();err!=nil{panic(err)}
}
