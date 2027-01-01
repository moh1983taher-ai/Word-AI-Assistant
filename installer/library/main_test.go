package main
import("net/http/httptest";"testing";"strings")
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
