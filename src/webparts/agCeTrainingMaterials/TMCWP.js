console.log("TMCWP - jQuery at module initialization:", {
    jqueryVersion: window.jQuery?.fn?.jquery,
    dollarVersion: window.$?.fn?.jquery,
    treeGridAvailable: typeof window.jQuery?.fn?.jqxTreeGrid,
    jqxFrameworkType: typeof window.jqxBaseFramework
});

var TMCWPUtils = function () {

    var basePath = '/sites/PDES/siteassets/WebParts/TMCWP/';

    //Shared Objects (key: webpartid) between multiple web parts
    var currentConfig = {};
    var context = {};
    var list = {};
    var configFilename = {};

    //Shared Constants (for all web parts)
    var filenameTemplate = "TMCWP_Conf_Template.xml";
    var sTMCSite = "/sites/PDES/TMC/";
    var sTMCDLExternal = "TM";
    var sTMCDLInternal = "Technical Materials";
    var sTMCViewWithOutFolders = "/Forms/12_WithoutFolders1.aspx";
    var sTMCSearchPage = "/sites/PDES/search/Pages/TMCresults.aspx"
    var sParDefault = "";
    var sParAgCE = "";
    var sParCV = "";
    var siteAssetsListRef = "/SiteAssets/";
    myRoot = "/sites/PDES/SiteAssets/WebParts/TMCWP/";

    return {
        /**
         * Web Part Init
         */
        init: function (any) {

            $(".TMCWPLoaderImage").attr('src', basePath + 'images/loader.gif');

            SP.SOD.executeFunc('sp.js', 'SP.ClientContext', function () {

                //Get all web parts containers
                //var containers = $(".TMCWPContainer");

                waitForElm(".TMCWPContainer").then((containers) => {

                    //For each container retrieve web part id and start reading configuration file
                    $(containers).each(function (index, item) {

                        // var webPart = $(item).parent().parent();
                        // var webPartId = $(webPart).attr('data-sp-feature-instance-id');
                        var webPart = $(item).parent().closest("div[class*='ControlZone']");
                        var webPartId = $(webPart).find("div[data-sp-feature-instance-id]").attr("data-sp-feature-instance-id");
                     

                        $(item).parent().find('.TMCWPContainer').addClass('TMCWPContainerDone').removeClass("TMCWPContainer");

                        // Set target attribute on Web Part Title Link
                        //$("#"+$("div[data-sp-web-part-id='"+webPartId+"']").attr("id").replace("WebPart","WebPartTitle")).find("a").attr("target","_blank");

                        //Show Loader
                        $(webPart).find('.TMCWPLoader').show();

                        //Create the configuration file filename
                        configFilename[webPartId] = "TMCWP_Conf_" + webPartId + ".xml";

                        TMCWPUtils.Log("info", "TCMWP Reads webPartId: " + webPartId);
                        TMCWPUtils.Log("info", "TCMWP Generates filename: " + configFilename[webPartId]);

                        //Read Configuration File
                        TMCWPUtils.Log("info", "Reading Configuration File...");
                        //var siteAssetsUrl = SP.ClientContext.get_current().get_url().split("/SitePages")[0] + siteAssetsListRef;
                        var siteAssetsUrl = document.URL.split("/SitePages")[0] + siteAssetsListRef;
                        //var siteAssetsUrl = SP.ClientContext.get_current().get_url() + siteAssetsListRef
                        
                        TMCWPUtils.Log("info", "The siteAssetUrl is: " + siteAssetsUrl);
                        TMCWPUtils.readFileNew(webPart, siteAssetsUrl, configFilename[webPartId], function (err, config) {

                            if (err) {
                                $(webPart).find('.TMCWP').html(err.message);
                            } else {

                                //Resume function valid for Configuration File or Template Configuration File
                                var configureWebPart = function (config) {

                                    currentConfig[webPartId] = config;
                                    var compositeObj = TMCWPUtils.extractConfig(config);
                                    //Load Data from SharePoint
                                    TMCWPUtils.LoadData(webPartId, compositeObj.requiredFilters, compositeObj.requiredCols, compositeObj.requiredSorts, function (err, data) {

                                        if (err) {
                                            $(webPart).find('.TMCWP').html(err.message);
                                        } else {

                                            //Fill Admin Mask with readed configuration
                                            TMCWPUtils.createSelectColumn(webPart, compositeObj.extractedColumns);
                                            TMCWPUtils.createSelectFilter(webPart, compositeObj.extractedFilters);
                                            TMCWPUtils.createSelectSort(webPart, compositeObj.extractedSorts);
                                            TMCWPUtils.createGroupBy(webPart, compositeObj.extractedGroupBy);
                                            TMCWPUtils.createPageSize(webPart, compositeObj.extractedPageSize);

                                            //Create Plugin Table
                                            TMCWPUtils.createTreeGrid(webPart, data, compositeObj);
                                            TMCWPUtils.createPopover(webPart);
                                        }
                                    });
                                };

                                if (!config) {
                                    //Read Template Configuration File
                                    TMCWPUtils.Log("info", "Configuration File Not Found, reading template Configuration File...");
                                    TMCWPUtils.readFileNew(webPart, myRoot, filenameTemplate, function (err, config) {

                                        if (err) {
                                            $(webPart).find('.TMCWP').html(err.message);
                                        } else {

                                            if (!config) {
                                                TMCWPUtils.Log("info", "TMCWP_Conf_Template.xml File Not Found... aborting");
                                                window.alert("TMCWP_Conf_Template.xml File Not Found... aborting");
                                                $(webPart).find('.Container').html("TMCWP_Conf_Template.xml File Not Found");
                                            } else {
                                                currentConfig[webPartId] = config;
                                                //Store Default Configuration File
                                                TMCWPUtils.Log("info", "Create Config File from template...");
                                                var text = TMCWPUtils.serializeXmlNode(config);
                                                if (text) {
                                                    if (text.indexOf('<?xml') !== 0)
                                                        text = '<?xml version="1.0" encoding="UTF-8"?>\n' + text;
                                                    TMCWPUtils.createFile(siteAssetsListRef, text, configFilename[webPartId], function (err) {
                                                        if (err) {
                                                            $(webPart).find('.TMCWP').html(err.message);
                                                        }
                                                        configureWebPart(config);
                                                    });
                                                }
                                            }
                                        }
                                    });
                                } else {
                                    //Read Configuration File
                                    configureWebPart(config);
                                }
                            }
                        });
                    });

                });
            });
        },
        //Serialize XML Node Utility
        serializeXmlNode: function (xmlNode) {

            try {
                return (new XMLSerializer()).serializeToString(xmlNode);
            } catch (e) {
                if (typeof xmlNode.xml !== 'undefined') {
                    return xmlNode.xml;
                } else {
                    window.alert("Browser not supported or is a too old version, please use latest version of IE/Edge/Chrome");
                    $(webPart).find('.TMCWP').html("Browser does not supported or is a too old version, please use latest version of IE/Edge/Chrome");
                    return null;
                }
            }

        },
        reload: function (el) {

            //Get the referenced web part and web part id
            var webPart = $(el).closest('[data-sp-feature-instance-id]');
            var webPartId = $(webPart).attr('data-sp-feature-instance-id');

            //Delete old grid c'è un errore qui da risolvere
            $(webPart).find('.TMCWP').jqxTreeGrid('destroy');
            if (!$(webPart).find('.TMCWP').length) {
                $(webPart).find('.TMCWPDatasheetPanel').append('<div class="TMCWP"></div>');
            }

            //Open the loader
            $(webPart).find('.TMCWPSearchLink').toggleClass('TMCWPactive');
            $(webPart).find('.TMCWPLoader').show();

            //TMCWPUtils.updatefile();

            // Create File Declaration
            var createFile = function () {
                var text = TMCWPUtils.serializeXmlNode(currentConfig[webPartId]);
                if (text.indexOf('<?xml') !== 0)
                    text = '<?xml version="1.0" encoding="UTF-8"?>\n' + text;
                //Store Default Configuration File
                TMCWPUtils.Log("info", "Create New Config File...");
                TMCWPUtils.createFile(siteAssetsListRef, text, configFilename[webPartId], function (err) {

                    if (err) {
                        $(webPart).find('.TMCWP').html(err.message);
                    }
                    var compositeObj = TMCWPUtils.extractConfig(currentConfig[webPartId]);
                    TMCWPUtils.LoadData(webPartId, compositeObj.requiredFilters, compositeObj.requiredCols, compositeObj.requiredSorts, function (err, data) {
                        if (err) {
                            $(webPart).find('.TMCWP').html(err.message);
                        } else {
                            //Create the Grid
                            TMCWPUtils.createTreeGrid(webPart, data, compositeObj);
                        }
                    });
                });
            };

            //Check Type Utility
            var checkType = function (selected, callback) {
                var fieldCollection = list[webPartId].get_fields();
                context[webPartId].load(fieldCollection);
                var field = fieldCollection.getByTitle(selected.trim());
                context[webPartId].load(field);
                context[webPartId].executeQueryAsync(OnLoadSuccess, OnLoadFailed);
                function OnLoadSuccess(sender, args) {
                    var fieldType = field.get_typeAsString();
                    var type;
                    switch (fieldType) {

                        case "Text":
                        case "Note":
                        case "Choice":
                        case "MultiChoice":
                        case "File":
                            type = "string";
                            break;
                        case "Number":
                            type = "number";
                            break;
                        case "Calculated":
                            type = "calculated";
                            break;
                        case "Currency":
                            type = "currency";
                            break;
                        case "Boolean":
                            type = "boolean";
                            break;
                        case "User":
                            type = "user";
                            break;
                        case "URL":
                            type = "url";
                            break;
                        case "TaxonomyFieldType":
                            type = "lookUpField";
                            break;
                        case "TaxonomyFieldTypeMulti":
                            type = "lookUpMultiField";
                            break;
                        default:
                            alert("Column Type: '" + selected + "' not natively supported, treated as string value");
                            type = "string";
                            break;
                    }

                    callback(null, type, field.get_internalName());
                }
                function OnLoadFailed(sender, args) {
                    callback(args);
                }

            };

            //Has duplicates utility
            var hasDuplicates = function (message, selectedArray) {
                var duplicate = false;
                var valuesSoFar = [];
                for (var i = 0; i < selectedArray.length; ++i) {
                    var value = selectedArray[i];
                    if (value) {
                        if ($.inArray(value, valuesSoFar) > -1) {
                            duplicate = true;
                            break;
                        }
                    }
                    valuesSoFar.push(selectedArray[i]);
                }
                if (duplicate) {
                    alert(message);
                    $(webPart).find('.TMCWP').text(message);
                };
                return duplicate;
            };

            //Prepare Columns
            var selectedColumns = $(webPart).find('.TMCWPSelectColumnText').val().split(',');
            selectedColumns = $.map(selectedColumns, function (item, index) {
                return item.trim();
            });
            var $columns = $(currentConfig[webPartId]).find('columns');
            if ($columns.length) {
                $columns.children().remove();
            } else {
                var xml = $.parseXML('<columns></columns>');
                $($(xml)).find('columns').appendTo($($(currentConfig[webPartId]).find('config')));
                $columns = $(currentConfig[webPartId]).find('columns');
            }

            //Compute Columns Utility
            var computeColumns = function (selectedArray, callback) {

                $.each(selectedArray, function (index, selected) {

                    if (selected) {

                        var xml = $.parseXML('<column type="" label="' + encodeURIComponent(selected) + '" internalName="">' + encodeURIComponent('true') + '</column>');
                        $($(xml).find('column')).appendTo($($columns));


                        checkType(selected, function (err, type, internalName) {
                            if (!err) {
                                $($columns).find("column[label='" + encodeURIComponent(selected) + "']").attr("type", type);
                                $($columns).find("column[label='" + encodeURIComponent(selected) + "']").attr("internalName", internalName);
                                callback(null);
                            } else {
                                callback(err);
                            }
                        });

                    } else {
                        if (selectedArray.length > 1) {
                            var err = {};
                            err.get_message = function () {
                                return "A column is not specified prior/after comma";
                            }
                            callback(err);
                        } else {
                            callback(null);
                        }
                    }
                });
            };

            //Prepare Filters
            var selectedFilters = $(webPart).find('.TMCWPSelectFilterText').val().split(',');
            selectedFilters = $.map(selectedFilters, function (item, index) {
                return item.trim();
            });
            var $filters = $(currentConfig[webPartId]).find('filters');
            if ($filters.length) {
                $filters.children().each(function (index, item) {
                    $(item).text('');
                });
            } else {
                var xml = $.parseXML('<filters></filters>');
                $($(xml)).find('filters').appendTo($($(currentConfig[webPartId]).find('config')));
                $filters = $(currentConfig[webPartId]).find('filters');
            }

            //Compute Filters Utility
            var computeFilters = function (selectedArray, callback) {
                $.each(selectedArray, function (index, selected) {
                    if (selected) {
                        var columnSplit = selected.split(':');
                        if (columnSplit[0]) {
                            var trimmed = columnSplit[0].trim();
                            var node = $($filters).find("[label='" + encodeURIComponent(trimmed) + "']");
                            if (columnSplit.length === 1) {
                                var myErr = {};
                                myErr.get_message = function () {
                                    return trimmed + " Filter does not specify any value";
                                }
                                return callback(myErr);
                            } else {
                                var value = "";
                                var j = 0;
                                var myErr = null;
                                var trimmed;
                                for (var i = 1; i < columnSplit.length; i++) {
                                    if (columnSplit[i]) {
                                        trimmed = columnSplit[i].trim();
                                        value += trimmed;
                                        if (i < columnSplit.length - 1) {
                                            value += ":";
                                        }
                                    } else {
                                        trimmed = columnSplit[0].trim();
                                        myErr = {};
                                        myErr.get_message = function () {
                                            return trimmed + " Filter value not specified";
                                        }
                                        break;
                                    }
                                }

                                if (myErr) {
                                    return callback(myErr);
                                } else {
                                    if (node.length) {
                                        //MAURO - Problematica ＆
                                        if ((value.indexOf('&') > -1) && columnSplit[0].trim() === "Business") {
                                            value = value.replace('&', '＆');
                                        }
                                        $(node).text(encodeURIComponent(value));
                                        callback(null);
                                    } else {
                                        var trimmed = columnSplit[0].trim();
                                        checkType(trimmed, function (err, type, internalName) {
                                            if (!err) {
                                                //MAURO - Problematica ＆
                                                if ((value.indexOf('&') > -1) && trimmed === "Business") {
                                                    value = value.replace('&', '＆');
                                                }
                                                var xml = $.parseXML('<filter type="' + encodeURIComponent(type) + '" label="' + encodeURIComponent(trimmed) + '" internalName="' + encodeURIComponent(internalName) + '">' + encodeURIComponent(value) + '</filter>');
                                                $($(xml)).find('filter').appendTo($($filters));
                                                callback(null);
                                            } else {
                                                callback(err);
                                            }
                                        });
                                    }
                                }

                            }
                        } else {

                            var err = {};
                            err.get_message = function () {
                                return "A Filter is not specified";
                            }
                            callback(err);
                        }
                    } else {
                        if (selectedArray.length > 1) {
                            var err = {};
                            err.get_message = function () {
                                return "A Filter is not specified prior/after comma";
                            }
                            callback(err);
                        } else {
                            callback(null);
                        }
                    }
                });
            };

            //Prepare Sorts
            var selectedSorts = $(webPart).find('.TMCWPSortContainerText').val().split(',');
            selectedSorts = $.map(selectedSorts, function (item, index) {
                return item.trim();
            });
            var $sorts = $(currentConfig[webPartId]).find('sorts');
            if ($sorts.length) {
                $sorts.children().remove();
            } else {
                var xml = $.parseXML('<sorts></sorts>');
                $($(xml)).find('sorts').appendTo($($(currentConfig[webPartId]).find('config')));
                $sorts = $(currentConfig[webPartId]).find('sorts');
            }

            //Compute Sorts Utility
            var computeSorts = function (selectedArray, callback) {
                $.each(selectedArray, function (index, selected) {
                    if (selected) {
                        var columnSplit = selected.split(':');
                        var trimmed;
                        if (columnSplit[0]) {
                            trimmed = columnSplit[0].trim();
                            if (columnSplit.length === 1) {
                                var myErr = {};
                                myErr.get_message = function () {
                                    return trimmed + " Sort does not specify any value";
                                }

                                return callback(myErr);
                            } else {
                                var value = "";
                                if (columnSplit[1]) {
                                    if (columnSplit.length > 2) {
                                        trimmed = columnSplit[0].trim();
                                        var myErr = {};
                                        myErr.get_message = function () {
                                            return trimmed + " Sort value has too options";
                                        }
                                        return callback(myErr);
                                    } else {
                                        trimmed = columnSplit[1].trim().toUpperCase();
                                        if (trimmed === "ASC" || trimmed === "DESC")
                                            value = trimmed;
                                        else {
                                            trimmed = columnSplit[0].trim();
                                            var myErr = {};
                                            myErr.get_message = function () {
                                                return trimmed + " Sort value is neither ASC nor DESC";
                                            }
                                            return callback(myErr);
                                        }
                                    }
                                } else {
                                    trimmed = columnSplit[0].trim();
                                    var myErr = {};
                                    myErr.get_message = function () {
                                        return trimmed + " Sort value not specified";
                                    }
                                    return callback(myErr);
                                }
                                trimmed = columnSplit[0].trim();
                                var xml = $.parseXML('<sort type="" label="' + encodeURIComponent(trimmed) + '" internalName="">' + encodeURIComponent(value) + '</sort>');
                                $($(xml)).find('sort').appendTo($($sorts));

                                checkType(trimmed, function (err, type, internalName) {
                                    if (!err) {
                                        $($sorts).find("sort[label='" + encodeURIComponent(trimmed) + "']").attr("type", type);
                                        $($sorts).find("sort[label='" + encodeURIComponent(trimmed) + "']").attr("internalName", internalName);
                                        callback(null);
                                    } else {
                                        callback(err);
                                    }
                                });
                            }
                        } else {
                            var err = {};
                            err.get_message = function () {
                                return "A Sort is not specified";
                            }

                            callback(err);
                        }
                    } else {
                        if (selectedArray.length > 1) {
                            var err = {};
                            err.get_message = function () {
                                return "A Sort is not specified prior/after comma";
                            }
                            callback(err);
                        } else {
                            callback(null);
                        }
                    }
                });
            };

            //Prepare Page Size
            var pageSize = $(webPart).find('.TMCWPPageSizeText').val().trim();
            var $pageSize = $(currentConfig[webPartId]).find('pageSize');
            if ($pageSize.length) {
                $($pageSize).text('');
            } else {
                var xml = $.parseXML('<pageSize></pageSize>');
                $($(xml)).find('pageSize').appendTo($($(currentConfig[webPartId]).find('config')));
                $pageSize = $(currentConfig[webPartId]).find('pageSize');
            }

            //Compute Page Size Utility
            var computePageSize = function (callback) {
                if (pageSize) {
                    if (!(Math.floor(pageSize) == pageSize && $.isNumeric(pageSize))) {
                        var myErr = {};
                        myErr.get_message = function () {
                            return 'Pagesize is not an integer value!';
                        }

                        return callback(myErr);
                    } else {
                        var $pageSize = $(currentConfig[webPartId]).find('pageSize');
                        $($pageSize).text(encodeURIComponent(pageSize));
                        callback(null);
                    }
                } else {
                    callback(null);
                }
            }



            //Prepare GroupBy
            var groupBy = $(webPart).find('.TMCWPGroupByText').val().trim();
            var $groupBy = $(currentConfig[webPartId]).find('groupBy');
            var lastLabel = "";
            if ($groupBy.length) {
                lastLabel = $($groupBy).attr('label');
            } else {
                var xml = $.parseXML('<groupBy type="" label="" internalName=""></groupBy>');
                $($(xml)).find('groupBy').appendTo($($(currentConfig[webPartId]).find('config')));
                $groupBy = $(currentConfig[webPartId]).find('groupBy');
            }

            //Compute GroupBy Utility
            var computeGroupBy = function (callback) {
                if (groupBy) {
                    if (lastLabel === groupBy) {
                        callback(null);
                    } else {
                        checkType(groupBy, function (err, type, internalName) {
                            if (!err) {
                                $($groupBy).attr('type', encodeURIComponent(type));
                                $($groupBy).attr('internalName', encodeURIComponent(internalName));
                                $($groupBy).attr('label', encodeURIComponent(groupBy));
                                callback(null);
                            } else {
                                callback(err);
                            }
                        });
                    }
                } else {
                    $($groupBy).attr('type', "");
                    $($groupBy).attr('internalName', "");
                    $($groupBy).attr('label', "");
                    callback(null);
                }
            }

            //Check if have duplicates
            var duplicateColumn = hasDuplicates("Columns have duplicates!", selectedColumns);
            var duplicateFilter = hasDuplicates("Filters have duplicates!", selectedFilters);
            var duplicateSort = hasDuplicates("Sorts have duplicates!", selectedSorts);

            if (duplicateColumn || duplicateFilter || duplicateSort) {
                $(webPart).find('.TMCWPLoader').show();
            } else {

                $(webPart).find('.TMCWP').text('');
                var waitBarrier = 1;
                var errors = [];

                var addError = function (err) {
                    errors.push(err);
                };

                //Wait for Compute Columns, Compute Filters, Compute Sorts, Compute GroupBy, Compute Page Size, after create new file
                var barrier = function () {
                    if (waitBarrier === 5) {
                        if (errors.length === 0) {
                            createFile();
                        } else {
                            alert(errors[0].get_message());
                            $(webPart).find('.TMCWPLoader').hide();
                            $(webPart).find('.TMCWP').text(errors[0].get_message());
                        }
                    } else {
                        waitBarrier++;
                    }
                };

                var waitColumns = 1;
                computeColumns(selectedColumns, function (err) {

                    if (err) {
                        addError(err);
                    }
                    if (waitColumns === selectedColumns.length) {
                        barrier();
                    } else {
                        waitColumns++;
                    }
                });

                var waitFilters = 1;
                computeFilters(selectedFilters, function (err) {
                    if (err) {
                        addError(err);
                    }
                    if (waitFilters === selectedFilters.length) {
                        barrier();
                    } else {
                        waitFilters++;
                    }
                });

                var waitSorts = 1;
                computeSorts(selectedSorts, function (err) {
                    if (err) {
                        addError(err);
                    }
                    if (waitSorts === selectedSorts.length) {
                        barrier();
                    } else {
                        waitSorts++;
                    }
                });

                computeGroupBy(function (err) {
                    if (err) {
                        addError(err);
                    }
                    barrier();
                });

                computePageSize(function (err) {
                    if (err) {
                        addError(err);
                    }
                    barrier();
                });
            }
        },
        /**
         * Extract Configuration from Configuration File to load data
         */
        extractConfig: function (config) {
           

            //Arrays prepared for CAMLJS Query
            var requiredCols = new Array();
            var requiredFilters = new Array();
            var requiredSorts = new Array();

            //Arrays prepared for $Widgets
            var extractedColumns = new Array();
            var extractedGroupBy = {};
            var extractedFilters = new Array();
            var extractedSorts = new Array();
            var extractedPageSize = {};

            //These are always required cols
            requiredCols.push("FileRef");
            requiredCols.push("FSObjType");
            requiredCols.push("File_x0020_Type");
            requiredCols.push("FileLeafRef");

            //We have to retrieve only objects which have FSObjType = 0 (i do not remember)
            requiredFilters.push(CamlBuilder.Expression().LookupField("FSObjType").ValueAsText().EqualTo("0"));

            //Extract Columns Data
            var $columns = $(config).find('columns');
            $columns.children().each(function (index, item) {

                //Extract column
                var column = {};
                var text = decodeURIComponent($(item).text());
                var internalName = decodeURIComponent($(item).attr('internalName'));
                var label = decodeURIComponent($(item).attr('label'));
                var type = decodeURIComponent($(item).attr('type'));
                column.text = text;
                column.internalName = internalName;
                column.label = label;
                column.type = type;
                extractedColumns.push(column);

                if (text === 'true')
                    requiredCols.push(internalName);
                //check if wrong configuration generate only an alert
                else if (text !== 'false')
                    alert("Column " + label + " is not set to visible (value=true) neither set to not visible (value=false), please check configuration file");

            });

            //Extract GroupBy Data
            //If the groupBy column is not specified in the columns array we have to include it in any case to elaborate the group by action
            var $groupBy = $(config).find('groupBy');
            if ($groupBy.length) {

                var label = decodeURIComponent($($groupBy[0]).attr('label'));
                var internalName = decodeURIComponent($($groupBy[0]).attr('internalName'));
                var type = decodeURIComponent($($groupBy[0]).attr('type'));
                extractedGroupBy.label = label;
                extractedGroupBy.internalName = internalName;
                extractedGroupBy.type = type;

                if (label) {
                    if ($.inArray(label, requiredCols) === -1) {
                        requiredCols.push(internalName);
                    }
                }
            }

            //Extract Filters Data
            var $filters = $(config).find('filters');
            $filters.children().each(function (index, item) {

                var filter = {};
                var text = decodeURIComponent($(item).text());
                var internalName = decodeURIComponent($(item).attr('internalName'));
                var type = decodeURIComponent($(item).attr('type'));
                var label = decodeURIComponent($(item).attr('label'));
                filter.text = text;
                filter.internalName = internalName;
                filter.type = type;
                filter.label = label;
                extractedFilters.push(filter);

                if (text) {
                    switch (type) {
                        case "string":
                        case "date":
                        case "lookUpField":
                        case "url":
                        case "currency":
                        case "boolean":
                        case "calculated":
                        case "number":
                            var builder = CamlBuilder.Expression().LookupField(internalName).ValueAsText();
                            var values = text.split(':');
                            if (values.length > 1) {
                                builder = builder.In(values);
                            } else {
                                builder = builder.EqualTo(text);
                            }
                            requiredFilters.push(builder);
                            break;
                        case "lookUpMultiField":
                            var builder = CamlBuilder.Expression().LookupMultiField(internalName).IncludesSuchItemThat().ValueAsText();
                            var values = text.split(':');
                            if (values.length > 1) {
                                builder = builder.In(values);
                            } else {
                                builder = builder.EqualTo(text);
                            }
                            requiredFilters.push(builder);
                            break;
                        default:
                            var builder = CamlBuilder.Expression().LookupField(internalName).ValueAsText();
                            var values = text.split(':');
                            if (values.length > 1) {
                                builder = builder.In(values);
                            } else {
                                builder = builder.EqualTo(text);
                            }
                            requiredFilters.push(builder);
                            break;
                    }
                }
            });

            //Extract Sorts Data
            var $sorts = $(config).find('sorts');
            $sorts.children().each(function (index, item) {

                var sort = {};
                var text = decodeURIComponent($(item).text());
                var internalName = decodeURIComponent($(item).attr('internalName'));
                var label = decodeURIComponent($(item).attr('label'));
                sort.text = text;
                sort.internaName = internalName;
                sort.label = label;
                extractedSorts.push(sort);

                if (text === "DESC" || text == "ASC")
                    requiredSorts.push(internalName + "@" + text);
                else
                    alert("Sort '" + label + "' is not set to ASC neither set to not DESC, please check the configuration.");
            });

            //Extract Page Size Data
            var $pageSize = $(config).find('pageSize');
            if ($pageSize.length) {

                var text = decodeURIComponent($($pageSize[0]).text());
                extractedPageSize.text = text;
                

            }

            var objToReturn = {};
            

            objToReturn.requiredFilters = requiredFilters;
            objToReturn.requiredCols = requiredCols;
            objToReturn.requiredSorts = requiredSorts;

            objToReturn.extractedColumns = extractedColumns;
            objToReturn.extractedGroupBy = extractedGroupBy;
            objToReturn.extractedFilters = extractedFilters;
            objToReturn.extractedSorts = extractedSorts;
            objToReturn.extractedPageSize = extractedPageSize;
            return objToReturn;
            
        },
        //LoadData Utility
        LoadData: function (webPartId, requiredFilters, requiredCols, requiredSorts, callback) {

            context[webPartId] = new SP.ClientContext(sTMCSite);
            var web = context[webPartId].get_web();
            list[webPartId] = web.get_lists().getByTitle(sTMCDLInternal);
            context[webPartId].load(list[webPartId]);
            

            var query = new SP.CamlQuery();
            var queryXML = new CamlBuilder()
                .View(requiredCols).Scope(1).RowLimit(5000)
                .Query().Where().All(requiredFilters);

            if (requiredSorts.length > 0) {
                for (var i = 0; i < requiredSorts.length; i++) {

                    var field = requiredSorts[i].split("@")[0];
                    var order = requiredSorts[i].split("@")[1];

                    if (i == 0) {
                        if (order == "DESC")
                            queryXML = queryXML.OrderByDesc(field);
                        else
                            queryXML = queryXML.OrderBy(field);
                    } else {
                        if (order == "DESC")
                            queryXML = queryXML.ThenByDesc(field);
                        else
                            queryXML = queryXML.ThenBy(field);
                    }
                }
            }

            queryXML = queryXML.ToString();

            query.set_viewXml(queryXML);
            query.ViewAttributes = "Scope=\"RecursiveAll\"";

            var items = list[webPartId].getItems(query);
            context[webPartId].load(items);
            context[webPartId].executeQueryAsync(onSuccess, onFailure);

            function onSuccess() {
                var oLegIntroItems = [];
                var itemsCount = items.get_count();
                for (i = 0; i < itemsCount; i++) {
                    var item = items.itemAt(i);
                    var taskEntry = item.get_fieldValues();
                    oLegIntroItems.push(taskEntry);
                }

                return callback(null, oLegIntroItems);
            }
            function onFailure(sender, args) {

                var error = {};
                error.message = args.get_message();
                return callback(error);
            }
        },
        /**
         * Create File Utility
         */
     createFile: function (siteAssetsListRef, text, filename, callback) {
            createNewFile(text, filename, callback);
           
        },
        /**
         * Read File Utility
         */
        readFileNew: function (webPart, list, filename, callback) {

            $.get(list + filename, function (data) {
                TMCWPUtils.Log("info", "ReadFile: " + list + filename + " has been read");
                return callback(null, data);
            }).fail(function (error) {

                var unknownError = function () {
                    alert(list + filename + " Unknown File Error");
                    TMCWPUtils.Log("error", list + filename + " ReadFile Error: " + error);
                    //$(webPart).find('.TMCWPLoader').jqxLoader('close');
                    $(webPart).find('.TMCWPLoader').hide();
                    $(webPart).find('.TMCWP').text(list + filename + " Unknown File Error");
                    return callback(error);
                };

                var formatError = function () {
                    TMCWPUtils.Log(error);
                    alert(list + filename + " Configuration File not well formatted, check it");
                    TMCWPUtils.Log("error", list + filename + " Configuration File not well formatted, check it");
                    //$(webPart).find('.TMCWPLoader').jqxLoader('close');
                    $(webPart).find('.TMCWPLoader').hide();
                    $(webPart).find('.TMCWP').text(list + filename + " Configuration File not well formatted, check it");
                    return callback(error);
                };

                if (error.status === 404) {
                    TMCWPUtils.Log("info", list + filename + " Configuration File Not Found");
                    return callback(null, null);
                } else if (error.status === 200) {
                    try {
                        xmlDoc = $.parseXML(error.responseText); //is valid XML
                        unknownError();
                    } catch (err) {
                        formatError();
                    }
                } else {
                    unknownError();
                }
            });

        },
        //Create Tree Grid
        createTreeGrid: function (webPart, data, compositeObj) {

            //Get Columns and others 
            var $columns = compositeObj.extractedColumns;
            var $groupBy = compositeObj.extractedGroupBy;
            var $filters = compositeObj.extractedFilters;
            var $pageSize = compositeObj.extractedPageSize;

            //Create Filter Query For GroupBy Dynamic Link
            var createFilterQuery = function (rowDataLabelValue) {

                var queryString = '';
                var internalName = $groupBy.internalName;
                queryString += "?" + "FilterField1=" + internalName + "&FilterValue1=" + rowDataLabelValue;

                var ind = 2;
                $.each($filters, function (index, $filter) {

                    var label = $filter.label;
                    if (label) {
                        var internalName = $filter.internalName;
                        var text = $filter.text;
                        if (text) {
                            var values = text.split(':');
                            if (values.length === 1) {
                                queryString += "&FilterField" + ind + "=" + internalName + "&FilterValue" + ind + "=" + text.replace("&", "＆");
                                ind++;
                            } else {
                                queryString += "&FilterName=" + internalName + "&FilterMultiValue=";
                                $.each(values, function (index, item) {
                                    queryString += item.replace("&", "＆");
                                    if (!(index === (values.length - 1)))
                                        queryString += ";";
                                });

                            }

                        }
                    }
                });
                return queryString;
            }

            //GroupBy Rendering Function
            var linkRendererFunction = function (row, dataField, cellValue, rowData, cellText) {

                var sString;
                var sFileRef;
                var sTarget;

                var level = rowData['level'];
                if (level == 0) {
                    sFileRef = sTMCSite + sTMCDLExternal + sTMCViewWithOutFolders + createFilterQuery(rowData['label']);
                    sString = "<span class=\"TMCWPiconGroupBy\">" + rowData['label'] + "</span>";
                    sTarget = "_blank";
                } else {
                    // var prova = rowData['FileRef'].split("/");
                    // console.log(prova)
                    // console.log(prova.length)
                    // if(prova.length == 7){
                    sFileRef = rowData["FileRef"];
                    sString = "<span title=\"" + rowData[dataField] + "\"><span class=\"TMCWPiconFormato TMCWP" + rowData['Type'] + "\"></span>" + rowData[dataField] + "</span>";
                    sTarget = "_blank";
                    // }else{
                    //     sFileRef = sTMCSite + sTMCDLExternal + sTMCViewWithOutFolders + createFilterQuery(prova[prova.length-2]);
                    //     sString = "<span class=\"TMCWPiconGroupBy\">" + prova[prova.length-2] + "</span>";
                    //     sTarget = "_blank";
                    // }
                }
                // " + sFileRef + "\" target=\"" + sTarget + "
                //return "<a href=\"\" onclick=\"TMCWPUtils.resetScroll('" + sFileRef + "','" + sTarget + "')\"><nobr>" + sString + "</nobr></a>";
                return "<a href='" + sFileRef + "' target='" + sTarget + "' data-interception='off'><nobr>" + sString + "</nobr></a>";
            };

            //Simple Tooltip Rendering Function for all columns
            var tooltipFunction = function (row, dataField, cellValue, rowData, cellText) {
                return "<span title=\"" + rowData[dataField] + "\">" + rowData[dataField] + "</span>";
            }

            //Global width assigned to web part
            var globalWidth = $(webPart).find('.TMCWPContainerDone').width();;
            //console.log("GLOBAL WIDTH:" + globalWidth);

            //prepare columns here
            var $trueColumns = $.grep($columns, function ($column) {
                return $column.text === 'true';
            });

            //assign to columns them equal width but also initialize an algorithm for automatic compute min width            
            var gridMaxLength = {};
            gridMaxLength.Name = 0;
            $.each($trueColumns, function (index, item) {
                gridMaxLength[item.label] = 0;
            });

            //Prepare Grid Data - From each data extract required column values and format them
            //utility function provided
            var gridData = [];

            var computeGridItem = function (gridItem, item, internalName, type, label) {
                switch (type) {
                    case "string":
                    case "date":
                        if (item[internalName])
                            gridItem[label] = item[internalName];
                        else
                            gridItem[label] = "";
                        break;
                    case "lookUpField":
                        if (item[internalName])
                            //gridItem[label] = item[internalName].split("|")[0];
                            gridItem[label] = Object.values(item[internalName])[0];
                        else
                            gridItem[label] = "";
                        break;
                    case "number":
                        if (item[internalName] != null)
                            gridItem[label] = item[internalName];
                        else
                            gridItem[label] = "";
                        break;
                    case "lookUpMultiField":
                        if (item[internalName]) {
                            var text = "";
                            $.each(item[internalName], function (index, item) {
                                if (item)
                                    text += item.split("|")[0] + ";";
                            });
                            gridItem[label] = text;
                        } else
                            gridItem[label] = "";
                        break;
                    case "url":
                        if (item[internalName])
                            gridItem[label] = item[internalName]["$6_1"];
                        else
                            gridItem[label] = "";
                        break;
                    case "currency":
                        //Aggiungere simbolo currency
                        if (item[internalName])
                            gridItem[label] = item[currency] + item[internalName];
                        else
                            gridItem[label] = "";
                        break;
                    case "boolean":
                        if (item[internalName])
                            gridItem[label] = "yes";
                        else
                            gridItem[label] = "no";
                        break;
                    case "calculated":
                        var itemToCheck = typeof item[internalName];
                        switch (itemToCheck) {
                            case "string":
                                if (item[internalName])
                                    gridItem[label] = item[internalName];
                                else
                                    gridItem[label] = "";
                                break;
                            case "number":
                                if (item[internalName] != null)
                                    gridItem[label] = item[internalName];
                                else
                                    gridItem[label] = "";
                                break;
                            case "boolean":
                                if (item[internalName])
                                    gridItem[label] = "yes";
                                else
                                    gridItem[label] = "no";
                                break;
                            default:
                                if (item[internalName])
                                    gridItem[label] = item[internalName];
                                else
                                    gridItem[label] = "";
                                break;
                        }
                        break;
                    case "user":
                        if (item[internalName])
                            gridItem[label] = item[internalName]["$b_1"];
                        else
                            gridItem[label] = "";
                        break;
                    default:
                        if (item[internalName])
                            gridItem[label] = item[internalName];
                        else
                            gridItem[label] = "";
                        break;
                }

            };

            $.each(data, function (i, item) {

                var gridItem = {};

                if (item.FileRef)
                    gridItem.FileRef = item.FileRef;

                if (item.FSObjType)
                    gridItem.FSObjType = item.FSObjType;

                if (item.File_x0020_Type)
                    gridItem.Type = item.File_x0020_Type;
                else
                    gridItem.Type = "";

                if (item.FileLeafRef)
                    gridItem.Name = item.FileLeafRef;
                else
                    gridItem.Name = "";

                if (gridItem.Name.length > gridMaxLength.Name)
                    gridMaxLength.Name = gridItem.Name.length;


                $.each($trueColumns, function (index, $column) {

                    var internalName = $column.internalName;
                    var type = $column.type;
                    var label = $column.label;
                    computeGridItem(gridItem, item, internalName, type, label);

                    if ((gridItem[label]||[]).length > gridMaxLength[label])
                        gridMaxLength[label] = gridItem[label].length;

                });

                var internalName = $groupBy.internalName;
                var type = $groupBy.type;
                var label = $groupBy.label;
                if (label) {
                    if (!gridItem[label]) {
                        computeGridItem(gridItem, item, internalName, type, label);
                        if (gridItem[label].length > gridMaxLength[label])
                            gridMaxLength[label] = gridItem[label].length;
                    }

                }

                gridData.push(gridItem);

            });

            //Prepare GridData -> DataType Mapping
            var dataFields = [];
            dataFields.push({ "name": 'Name', "type": 'string' });
            dataFields.push({ "name": 'FileRef', "type": 'string' });
            dataFields.push({ "name": 'FSObjType', "type": 'string' });
            dataFields.push({ "name": 'Type', "type": 'string' });

            var assignDataField = function (dataFields, type, label) {
                switch (type) {
                    case "string":
                    case "lookUpField":
                    case "number":
                    case "lookUpMultiField":
                    case "url":
                    case "currency":
                    case "boolean":
                    case "calculated":
                    case "user":
                        dataFields.push({ "name": label, "type": 'string' });
                        break;
                    case "date":
                        dataFields.push({ "name": label, "type": 'date' });
                        break;
                    default:
                        dataFields.push({ "name": label, type: 'string' });
                        break;
                }

            };

            $.each($trueColumns, function (index, $column) {

                var label = $column.label;
                var type = $column.type;
                assignDataField(dataFields, type, label);

            });

            var groupByType = $groupBy.type;
            var groupByLabel = $groupBy.label;

            if (groupByLabel) {
                var thereis = $.grep(dataFields, function (data) {
                    return data["name"] === groupByLabel;
                });

                if (!thereis.length) {
                    assignDataField(dataFields, groupByType, groupByLabel);
                }

            }

            //Output array to be computed by TreeGrid
            var columns = [];

            //compute the min width by content length. if minwidth is > of nominal width, recompute next width to fit
            //the web part
            var currentMinWidth;
            var currentWidth;
            var sumWidth;

            var nominalWidth = globalWidth / ($trueColumns.length + 1);
            //console.log("NOMINAL WIDTH:" + nominalWidth);

            //update variables for Name column
            currentMinWidth = (gridMaxLength.Name * 6) + 60;
            if (currentMinWidth > nominalWidth)
                currentWidth = currentMinWidth;
            else
                currentWidth = nominalWidth;

            sumWidth = currentWidth;

            /* console.log("CURRENT MIN: " + currentMinWidth);
            console.log("CURRENT: "     + currentWidth);
            console.log("SUM: "         + sumWidth); */

            columns.push({ text: 'Name', width: 170, dataField: 'Name', 'cellsRenderer': linkRendererFunction });
            // minwidth: currentMinWidth,  width: currentWidth,
            $.each($trueColumns, function (index, $column) {

                var label = $column.label;

                nominalWidth = (globalWidth - sumWidth) / ($trueColumns.length - index);
                currentMinWidth = (gridMaxLength[label] * 6) + 10;

                if (currentMinWidth > nominalWidth) {
                    currentWidth = currentMinWidth;
                } else {
                    currentWidth = nominalWidth;
                }

                sumWidth += currentWidth;

                /* console.log("CURRENT MIN: " + currentMinWidth);
                console.log("CURRENT: "     + currentWidth);
                console.log("SUM: "         + sumWidth); */
                if (index == $trueColumns.length - 1)
                    columns.push({ text: label, minwidth: 120, dataField: label, 'cellsRenderer': tooltipFunction });
                else
                    columns.push({ text: label, width: 210, dataField: label, 'cellsRenderer': tooltipFunction });
                // minwidth:currentMinWidth, width:currentWidth,
            });

            //Grouping By
            var hierarchy;
            var groupByCounts = {};
            if (groupByLabel) {
                hierarchy = {};
                hierarchy.groupingDataFields = [];
                hierarchy.groupingDataFields.push({ "name": groupByLabel });
                gridData = $.grep(gridData, function (data) {
                    return data[groupByLabel] !== '';
                });
                $.each(gridData, function (index, data) {
                    groupByCounts[data[groupByLabel]] = groupByCounts[data[groupByLabel]] ? groupByCounts[data[groupByLabel]] + 1 : 1;
                });
            }

            //Prepare Grid Configuration
            var source = {
                dataType: "json",
                dataFields: dataFields,
                id: 'Name',
                localData: gridData
            };

            if (hierarchy) {
                source.hierarchy = hierarchy;
            }

            var dataAdapter = new $.jqx.dataAdapter(source);

            //Pagination
            var pageable = false;
            var pageSize = 0;
            var pagerMode = 'default';
            var pageSizeMode = 'default';
            pageSize = $pageSize.text;
            if (pageSize) {
                if (!(Math.floor(pageSize) == pageSize && $.isNumeric(pageSize))) {
                    alert("The PageSize specified in Configuration File is not a number, please check it");
                } else {

                    pageSize = parseInt(pageSize);
                    if (pageSize < gridData.length) {
                        if (groupByLabel) {
                            if (pageSize < Object.keys(groupByCounts).length) {
                                pageable = true;
                                pageSizeMode = 'root';
                            }
                        } else {
                            pageable = true;
                        }
                    }
                }

            }

            $(webPart).find('.TMCWP').jqxTreeGrid(
                {
                    width: '100%',
                    source: dataAdapter,
                    autoRowHeight: false,
                    columnsHeight: 20,
                    columns: columns,
                    pageable: pageable,
                    pageSize: pageSize,
                    pagerMode: pagerMode,
                    pageSizeMode: pageSizeMode,
                    filterable: true,
                    filterMode: 'advanced',
                    columnsResize: true,
                    ready: function () {
                        $(webPart).find('.TMCWPLoader').hide();
                        $(webPart).find('.TMCWPSearchLink').toggleClass('TMCWPactive');
                        $(webPart).find('.TMCWP').toggleClass('TMCWPactive');
                    }
                });
            $(webPart).find('.TMCWP').on('rowClick', function (event) {
                var args = event.args;
                var row = args.row;

                if (row == null)
                    return

                if (row.FileRef == null)
                    return

                var scrollValue = $('#s4-workspace')[0].scrollTop;

                setTimeout(function () {
                    $('#s4-workspace')[0].scrollTop = scrollValue
                    window.open(row.FileRef, "_blank");
                }, 200)
            });

            $(webPart).find('.TMCWP').on('filter', function (event) {

                if (event.args.filters.length)
                    $(webPart).find('.TMCWP').jqxTreeGrid('expandAll');
                else
                    $(webPart).find('.TMCWP').jqxTreeGrid('collapseAll');

            });

        },
        resetScroll: function (sFileRef, sTarget) {
            // console.log(sFileRef)
            // console.log(sTarget)
            // href=\"" + sFileRef + "\" target=\"" + sTarget + "\"
            // console.log("AAAA")

        },
        createPopover: function (webPart) {

            var selector = $(webPart).find('.TMCWPSearchLinkInfoContainer');

            var popover = $(webPart).find('.TMCWPPOP').jqxPopover({
                width: 520,
                height: 400,
                selector: selector,
                animationType: 'fade',
                position: 'left',
                autoClose: false,
                isModal: false,
                showArrow: true,
                rtl: false,
                title: 'TMC Info',
                showCloseButton: true
            });

            $(selector).on('click', function () {
                $('.TMCWPPOPText').addClass('TMCWPactive');
            });

        },
        createSelectColumn: function (webPart, extractedColumns) {

            var text = "";
            var i = 0;
            $.each(extractedColumns, function (index, item) {

                if (item.text === 'true') {
                    if (i === 0) {
                        text += item.label;
                    } else {
                        text += "," + item.label;
                    }
                    i++;
                }
            });

            $(webPart).find('.TMCWPSelectColumnText').val(text);

        },
        createSelectFilter: function (webPart, extractedFilters) {

            var text = "";
            var i = 0;
            $.each(extractedFilters, function (index, item) {

                //MAURO - Problematica ＆
                if ((item.text.indexOf('＆') > -1) && item.label === "Business") {
                    item.text = item.text.replace('＆', '&');
                }

                if (item.label) {
                    if (item.text) {
                        if (i === 0) {
                            text += item.label + ":" + item.text;
                        } else {
                            text += "," + item.label + ":" + item.text;
                        }
                        i++;
                    }
                }
            });

            $(webPart).find('.TMCWPSelectFilterText').val(text);

        },
        createSelectSort: function (webPart, extractedSorts) {

            var text = "";
            var i = 0;
            $.each(extractedSorts, function (index, item) {

                if (item.label) {
                    if (item.text) {
                        if (i === 0) {
                            text += item.label + ":" + item.text;
                        } else {
                            text += "," + item.label + ":" + item.text;
                        }
                        i++;
                    }

                }

            });

            $(webPart).find('.TMCWPSortContainerText').val(text);
        },
        createGroupBy: function (webPart, extractedGroupBy) {

            if (extractedGroupBy.label)
                $(webPart).find('.TMCWPGroupByText').val(extractedGroupBy.label);

        },
        createPageSize: function (webPart, extractedPageSize) {

            if (extractedPageSize.text) {
                $(webPart).find('.TMCWPPageSizeText').val(extractedPageSize.text);
            }

        },
        showAdmin: function (webPart) {
            $(webPart).find('.TMCWPAdminPanel').toggleClass('TMCWPactive');
        },
        search: function (el) {

            var webPart = $(el).closest('[data-sp-feature-instance-id]');
            var webPartId = $(webPart).attr('data-sp-feature-instance-id');

            var sSearch = $(webPart).find('.TMCWPSearchLinkText').val();
            if (!sSearch) {
                alert("Please, write something to search...");
            }
            else {

                //MAURO
                var aAgCE = ["Ag ＆ CE", "Ag", "CE"];
                var aCV = ["CV ＆ FPT", "CV", "FPT"];

                var query = sParDefault;
                var $filters = $(currentConfig[webPartId]).find('filters');
                $($filters).children().each(function (index, item) {
                    var label = decodeURIComponent($(item).attr('label'));
                    if (label === "Business") {
                        var text = decodeURIComponent($(item).text());
                        if (text) {
                            var values = text.split(':');
                            if (values.length === 1) {
                                if (text in aAgCE) {
                                    query = sParAgCE;
                                } else if (text in aCV) {
                                    query = sParCV;
                                }
                            } else {
                                if ($(values).filter(aAgCE).length > 0)
                                    query = sParAgCE;
                                else if ($(values).filter(aCV).length > 0)
                                    query = sParCV;
                            }
                        }
                    }
                });
                window.open(sTMCSearchPage + "?k=" + $(webPart).find('.TMCWPSearchLinkText').val() + "&" + query);
            }
        },
        /**
         * Log Function Utility
         */
        Log: function (sType, sMessage) {

            if (typeof console != "undefined") {

                switch (sType) {
                    case "info":
                        console.info(sMessage);
                        break
                    case "error":
                        console.error(sMessage);
                        break;
                    default:
                        console.log(sMessage);
                }
            }
        }
    }
    function createNewFile(text, filename, callback) {
      
        var clientContext;
        var oWebsite;
        var oList;
        var fileCreateInfo;
        var fileContent;

        clientContext = new SP.ClientContext.get_current();
        oWebsite = clientContext.get_web();
        oList = oWebsite.get_lists().getByTitle("Site Assets");
      
        fileCreateInfo = new SP.FileCreationInformation();
        fileCreateInfo.set_url(filename);
        fileCreateInfo.set_content(new SP.Base64EncodedByteArray());
        fileCreateInfo.set_overwrite(true);
        fileContent = text;

        for (var i = 0; i < fileContent.length; i++) {

            fileCreateInfo.get_content().append(fileContent.charCodeAt(i));
        }

        this.newFile = oList.get_rootFolder().get_files().add(fileCreateInfo);

        clientContext.load(this.newFile);
        
        clientContext.executeQueryAsync(
            successHandler, errorHandler
        );

        function successHandler() {
            TMCWPUtils.Log("info", "CreateFile: "  + filename + " has been created");
            return callback(null);
        }

        function errorHandler() {
            callback.innerHTML = "Request failed: " + arguments[1].get_message();
            return callback
        }
    }
}();

window.TMCWPUtils = TMCWPUtils;

$(document).ready(function () {

   // TMCWPUtils.init();

    /*$("input[id='TMCSearchEngine']").keypress(function(e) {
        if (e.which == 13) {
            TMCWPUtils.search(e.target);
        }
    });
    */

    /* Fix for Chrome Key Enter */
    var disableFormSubmitDueToBug = false;
    var bugSubmitHandlerAttached = false;

    $("input[role='textbox']").on('keypress', function (e) {

        console.log(e.keyCode)

        if (e.keyCode == 13) {
            disableFormSubmitDueToBug = true;
            bindBugSubmitHandler();
        } else {
            unbindBugSubmitHandler();
        }
    }).focusout(function () {
        unbindBugSubmitHandler();
    });

    $("#TMCSearchEngine").on('keypress', function (e) {

        console.log(e.keyCode)

        if (e.keyCode == 13) {
            disableFormSubmitDueToBug = true;
            bindBugSubmitHandler();
            TMCWPUtils.search(e.target);
        } else {
            unbindBugSubmitHandler();
        }
    }).focusout(function () {
        unbindBugSubmitHandler();
    });

    function bindBugSubmitHandler() {
        $("form").bind("submit", function (e) {
            if (disableFormSubmitDueToBug) {
                e.preventDefault();
                console.log('Blocked submit by SP bug handler');
            }
            bugSubmitHandlerAttached = true;
        });
    }

    function unbindBugSubmitHandler() {
        if (bugSubmitHandlerAttached) {
            $("form").unbind("submit");
            bugSubmitHandlerAttached = false;
            console.log('SP bug submit handler unbind occurred');
        }
    }
});
function waitForElm(selector) {
    return new Promise(resolve => {
        if (document.querySelector(selector)) {
            return resolve(document.querySelector(selector));
        }

        const observer = new MutationObserver(mutations => {
            if (document.querySelector(selector)) {
                resolve(document.querySelector(selector));
                observer.disconnect();
            }
        });

        observer.observe(document.body, {
            childList: true,
            subtree: true
        });
    });
}