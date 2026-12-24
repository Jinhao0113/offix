/* Compare the SLC file API against a disposable Windows or Wine test instance. */
#include <windows.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
typedef HANDLE HSLC;
typedef GUID SLID;
HRESULT WINAPI SLOpen(HSLC *);
HRESULT WINAPI SLClose(HSLC);
HRESULT WINAPI SLInstallLicense(HSLC,UINT,const BYTE *,SLID *);
HRESULT WINAPI SLGetLicenseFileId(HSLC,UINT,const BYTE *,SLID *);
HRESULT WINAPI SLGetLicense(HSLC,const SLID *,UINT *,BYTE **);
HRESULT WINAPI SLUninstallLicense(HSLC,const SLID *);

HRESULT WINAPI SLGetSLIDList(HSLC,int,const SLID *,int,UINT *,SLID **);
HRESULT WINAPI SLGetLicenseInformation(HSLC,const SLID *,const WCHAR *,DWORD *,UINT *,BYTE **);
static int errors;
static void result(const char *test, HRESULT actual, HRESULT expected)
{
    printf("%s=%08lx\n",test,actual);
    if(actual!=expected) ++errors;
}
static void print_id(const GUID *id)
{
    WCHAR buf[40];
    StringFromGUID2(id,buf,40);
    printf("id=%ls\n",buf);
}
static void sample(const char *name)
{
    HSLC h;
    BYTE *buf, *data=NULL;
    UINT size=0;
    SLID id={0},other={0};
    HRESULT hr;
    FILE *f=fopen(name,"rb");
    printf("\n%s\n",name);
    if(!f) { ++errors; return; }
    fseek(f,0,SEEK_END);
    long len=ftell(f);
    rewind(f);
    if(len<=0 || len>32*1024*1024 || !(buf=malloc(len)) || fread(buf,1,len,f)!=(size_t)len) exit(2);
    fclose(f);
    if(FAILED(SLOpen(&h))) exit(2);
    hr=SLGetLicenseFileId(h,len,buf,&id);
    result("before",hr,0xc004f011);
    if(SUCCEEDED(hr)) { puts("already present, leaving untouched"); goto done; }
    hr=SLInstallLicense(h,len,buf,&id);
    result("install",hr,S_OK);
    if(FAILED(hr)) goto done;
    print_id(&id);
    result("repeat",SLInstallLicense(h,len,buf,&other),S_OK);
    if(memcmp(&id,&other,sizeof(id))) {print_id(&other); ++errors;}
    SLClose(h);
    if(FAILED(SLOpen(&h))) exit(2);
    result("lookup",SLGetLicenseFileId(h,len,buf,&other),S_OK);
    if(memcmp(&id,&other,sizeof(id))) ++errors;
    hr=SLGetLicense(h,&id,&size,&data);
    result("read",hr,S_OK);
    printf("size=%lu read=%u equal=%d\n",len,size,size==len && data && !memcmp(data,buf,len));
    if(size!=len || !data || memcmp(data,buf,len)) ++errors;
    LocalFree(data);
    {
        UINT n=0,i;
        SLID *ids=NULL;
        hr=SLGetSLIDList(h,2,&id,3,&n,&ids);
        result("licenses",hr,S_OK);
        printf("count=%u\n",n);
        for(i=0;i<n && ids;i++)
        {
            UINT m=0;
            SLID *files=NULL;
            static const WCHAR *names[]={L"Description",L"LicenseType",L"Version",L"productSkuId",L"Missing"};
            print_id(ids+i);
            for(UINT j=0;j<5;++j)
            {
                DWORD type=0;
                BYTE *value=NULL;
                UINT bytes=0;
                HRESULT info=SLGetLicenseInformation(h,ids+i,names[j],&type,&bytes,&value);
                printf("%ls=%08lx",names[j],info);
                if(SUCCEEDED(info))
                {
                    printf(" type=%lu bytes=%u",type,bytes);
                    if(type==REG_SZ && value) printf(" value=%ls",(WCHAR *)value);
                    if(type==REG_DWORD && bytes==4) printf(" value=%lu",*(DWORD *)value);
                    LocalFree(value);
                }
                printf("\n");
            }
            result("files",SLGetSLIDList(h,3,ids+i,2,&m,&files),S_OK);
            if(m!=1 || !files || memcmp(&id,files,sizeof(id))) ++errors;
            LocalFree(files);
        }
        LocalFree(ids);
    }
    result("remove",SLUninstallLicense(h,&id),S_OK);
    result("removed",SLGetLicenseFileId(h,len,buf,&other),0xc004f011);
    result("remove-again",SLUninstallLicense(h,&id),0xc004f011);
done:
    SLClose(h);
    free(buf);
}
int main(int argc,char **argv)
{
    HSLC h;
    SLID id={0};
    BYTE invalid[]="not an XrML license", *blob=NULL;
    UINT size=0;
    if(argc<2 || strcmp(argv[1],"--disposable")) return 2;
    setvbuf(stdout,NULL,_IONBF,0);
    result("open-null",SLOpen(NULL),E_INVALIDARG);
    if(FAILED(SLOpen(&h))) return 2;
    result("no-context",SLInstallLicense(NULL,sizeof(invalid),invalid,&id),E_INVALIDARG);
    result("no-size",SLInstallLicense(h,0,invalid,&id),E_INVALIDARG);
    result("no-data",SLInstallLicense(h,sizeof(invalid),NULL,&id),E_INVALIDARG);
    result("no-output",SLInstallLicense(h,sizeof(invalid),invalid,NULL),E_INVALIDARG);
    result("bad-xml",SLInstallLicense(h,sizeof(invalid),invalid,&id),0xc004f01f);
    result("find-bad",SLGetLicenseFileId(h,sizeof(invalid),invalid,&id),0xc004f011);
    result("read-absent",SLGetLicense(h,&id,&size,&blob),0xc004f011);
    result("null-close",SLClose(NULL),S_OK);
    result("null-id",SLGetLicense(h,NULL,&size,&blob),E_INVALIDARG);
    result("null-size",SLGetLicense(h,&id,NULL,&blob),E_INVALIDARG);
    result("null-result",SLGetLicense(h,&id,&size,NULL),E_INVALIDARG);
    result("empty-find",SLGetLicenseFileId(h,0,invalid,&id),E_INVALIDARG);
    result("close",SLClose(h),S_OK);
    sample("config.xrm-ms");
    sample("home.xrm-ms");
    sample("grace.xrm-ms");
    sample("ltsc.xrm-ms");
    printf("errors=%d\n",errors);
    return !!errors;
}
