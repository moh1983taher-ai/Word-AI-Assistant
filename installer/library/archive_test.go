package main

import "testing"

func TestArchiveURL(t *testing.T) {
    for _,file := range []string{"../a_djvu.txt","x%2fy_djvu.txt","x.pdf","https://example.org/a_djvu.txt"} {
        if archiveURL("book",file)!="" {t.Fatal(file)}
    }
    if archiveURL("../bad","")!="" || archiveURL("book","")!="https://archive.org/metadata/book" || archiveURL("book","part 1_djvu.txt")!="https://archive.org/download/book/part%201_djvu.txt" {t.Fatal("unexpected archive target")}
}
