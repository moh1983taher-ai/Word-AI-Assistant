package main

import (
    "encoding/json"
    "io"
    "net/http"
    "net/url"
    "regexp"
    "strings"
    "time"
    "unicode/utf8"
)

var archiveID = regexp.MustCompile("^[A-Za-z0-9_][A-Za-z0-9_.-]{0,127}$")

func archiveURL(id, file string) string {
    if !archiveID.MatchString(id) {
        return ""
    }
    if file == "" {
        return "https://archive.org/metadata/" + id
    }
    if !strings.HasSuffix(file, "_djvu.txt") || len(file)>768 || strings.ContainsAny(file, "/\\%?#\r\n") {
        return ""
    }
    return "https://archive.org/download/" + id + "/" + url.PathEscape(file)
}

func archiveRead(w http.ResponseWriter, r *http.Request, args map[string]interface{}) {
    id, _ := args["identifier"].(string)
    file, _ := args["file"].(string)
    target := archiveURL(id,file)
    if target == "" {
        http.Error(w,"Invalid archive request",400)
        return
    }
    select {
    case slots <- struct{}{}:
        defer func(){ <-slots }()
    default:
        http.Error(w,"Busy",429)
        return
    }
    transport := http.Client{Timeout:25*time.Second, CheckRedirect:func(req *http.Request, via []*http.Request) error {
        u := req.URL
        if len(via)>4 || u.Scheme!="https" || u.User!=nil || u.Port()!="" || !(u.Host=="archive.org" || strings.HasSuffix(u.Host,".archive.org")) {
            return http.ErrUseLastResponse
        }
        return nil
    }}
    req, err := http.NewRequestWithContext(r.Context(),"GET",target,nil)
    if err!=nil {http.Error(w,"Invalid URL",400);return}
    res, err := transport.Do(req)
    if err!=nil {http.Error(w,"Archive unavailable",502);return}
    defer res.Body.Close()
    const limit = 6<<20
    if res.StatusCode!=200 || strings.Contains(res.Header.Get("Content-Type"),"html") {
        http.Error(w,"Unavailable",502);return
    }
    data,err := io.ReadAll(io.LimitReader(res.Body,limit+1))
    if err!=nil || len(data)>limit || len(data)==0 || !utf8.Valid(data) {
        http.Error(w,"Invalid document",502);return
    }
    w.Header().Set("Content-Type","application/json")
    json.NewEncoder(w).Encode(map[string]interface{}{"id":1,"result":map[string]string{"data":string(data)}})
}
