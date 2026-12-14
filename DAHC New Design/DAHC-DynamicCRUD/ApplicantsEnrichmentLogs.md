[DynamicCRUD] Applicants enrichment: resolved Employee Job active field {
    "listName": "Employee Job",
    "applicantsCountActiveFieldInternal": "IsActive"
}

[DynamicCRUD] Applicants enrichment: trying Employee Job count filter {
    "listName": "Employee Job",
    "filter": "(JobIDId eq 17 or JobIDId eq 20 or JobIDId eq 22 or JobIDId eq 23 or JobIDId eq 24 or JobIDId eq 25 or JobIDId eq 26 or JobIDId eq 27 or JobIDId eq 28 or JobIDId eq 29 or JobIDId eq 30 or JobIDId eq 31 or JobIDId eq 32 or JobIDId eq 33 or JobIDId eq 34 or JobIDId eq 35 or JobIDId eq 36 or JobIDId eq 37 or JobIDId eq 38 or JobIDId eq 40 or JobIDId eq 41 or JobIDId eq 42 or JobIDId eq 43 or JobIDId eq 44 or JobIDId eq 45 or JobIDId eq 46 or JobIDId eq 47 or JobIDId eq 48 or JobIDId eq 49 or JobIDId eq 50 or JobIDId eq 51 or JobIDId eq 52 or JobIDId eq 53 or JobIDId eq 54 or JobIDId eq 55 or JobIDId eq 56 or JobIDId eq 57) and (IsActive eq 1) and (Status ne 'Draft')",
    "jobChunkSize": 37,
    "jobIdsSample": [
        17,
        20,
        22,
        23,
        24,
        25,
        26,
        27
    ]
}


[DynamicCRUD] Applicants enrichment: Employee Job count filter succeeded {
    "listName": "Employee Job",
    "filter": "(JobIDId eq 17 or JobIDId eq 20 or JobIDId eq 22 or JobIDId eq 23 or JobIDId eq 24 or JobIDId eq 25 or JobIDId eq 26 or JobIDId eq 27 or JobIDId eq 28 or JobIDId eq 29 or JobIDId eq 30 or JobIDId eq 31 or JobIDId eq 32 or JobIDId eq 33 or JobIDId eq 34 or JobIDId eq 35 or JobIDId eq 36 or JobIDId eq 37 or JobIDId eq 38 or JobIDId eq 40 or JobIDId eq 41 or JobIDId eq 42 or JobIDId eq 43 or JobIDId eq 44 or JobIDId eq 45 or JobIDId eq 46 or JobIDId eq 47 or JobIDId eq 48 or JobIDId eq 49 or JobIDId eq 50 or JobIDId eq 51 or JobIDId eq 52 or JobIDId eq 53 or JobIDId eq 54 or JobIDId eq 55 or JobIDId eq 56 or JobIDId eq 57) and (IsActive eq 1) and (Status ne 'Draft')",
    "rowsFetched": 35,
    "sampleRowKeys": [
        "odata.type",
        "odata.id",
        "odata.etag",
        "odata.editLink",
        "IsActive"
    ],
    "sampleResolvedIds": [
        {
            "id": null,
            "jobId": null,
            "status": "",
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "isActive": true
        }
    ]
}


[DynamicCRUD] Applicants enrichment: Employee Job active/draft guard applied {
    "listName": "Employee Job",
    "applicantsCountActiveFieldInternal": "IsActive",
    "before": 35,
    "after": 35,
    "excluded": 0,
    "sample": [
        {
            "id": null,
            "jobId": null,
            "status": "",
            "activeResolved": true,
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "activeResolved": true,
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "activeResolved": true,
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "activeResolved": true,
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "activeResolved": true,
            "isActive": true
        },
        {
            "id": null,
            "jobId": null,
            "status": "",
            "activeResolved": true,
            "isActive": true
        }
    ]
}