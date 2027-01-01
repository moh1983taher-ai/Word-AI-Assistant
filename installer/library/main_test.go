package main
import("net/http";"encoding/json";"net/http/httptest";"testing";"strings")
func TestBoundary(t *testing.T){
 for _,c:=range []struct{method,site,body string;status int}{
 {"OPTIONS",origin,"",204},{"OPTIONS","https://example.org","",403},
 {"POST",origin,`{"method":"tools/call","name":"write","args":{}}`,400},
 {"POST",origin,`{"method":"tools/call","name":"ia_get_text","args":{}}`,400},
 {"POST",origin,`{"method":"other"}`,400},
 }{
 r:=httptest.NewRequest(c.method,"http://"+address+"/shamela",strings.NewReader(c.body))
 r.Header.Set("Origin",c.site);r.Header.Set("X-Research-Tools","1")
 w:=httptest.NewRecorder();serve(w,r)
 if w.Code!=c.status{t.Fatal(w.Code)}
 }
}

func TestReadOnlyForward(t *testing.T) {
 upstream := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
  var request struct {
   Method string
   Params struct{ Name string; Arguments map[string]string }
  }
  if err := json.NewDecoder(r.Body).Decode(&request); err != nil {
   t.Error(err)
  }
  if r.Header.Get("Authorization") != "" || r.Header.Get("Origin") != "" ||
   request.Method != "tools/call" || request.Params.Name != "search" ||
   request.Params.Arguments["q"] != "العادة محكمة" {
   t.Error("invalid upstream request")
  }
  w.Write([]byte(`{"id":1,"result":{}}`))
 }))
 defer upstream.Close()
 old := endpoints["aljam3"]
 defer func(){ endpoints["aljam3"] = old }()
 endpoints["aljam3"] = upstream.URL
 request := httptest.NewRequest("POST","http://"+address+"/aljam3",strings.NewReader(
  `{"method":"tools/call","name":"search","args":{"q":"العادة محكمة"}}`))
 request.Header.Set("Origin",origin)
 request.Header.Set("Authorization","not-for-upstream")
 request.Header.Set("X-Research-Tools","1")
 recorder := httptest.NewRecorder()
 serve(recorder,request)
 if recorder.Code != 200 || recorder.Body.String()!=`{"id":1,"result":{}}` {
  t.Fatal(recorder.Code)
 }
}

func TestArchiveBookSearchScope(t *testing.T) {
 for server, tools := range allowed {
  if tools["ia_search_book"] != (server == "internet_archive") {
   t.Fatalf("unexpected ia_search_book permission for %s", server)
  }
 }
}
