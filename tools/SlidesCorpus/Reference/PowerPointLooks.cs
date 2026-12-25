namespace SlidesCorpus
{
    // Lets PowerPoint write one of everything, to see its XML. Slides carry the key of what they show as their name.
    public sealed partial class PowerPoint
    {
        static readonly string[] EffectNames = ("custom appear fly blinds box checkerboard circle crawl diamond dissolve fade flashOnce peek plus randomBars spiral split stretch strips swivel wedge wheel wipe zoom randomEffects boomerang bounce colorReveal credits easeIn float growAndTurn lightSpeed pinwheel "
            + "riseUp swish thinLine unfold whip ascend centerRevolve fadedSwivel descend sling spinner stretchy zip arcUp fadedZoom glide expand flip shimmer fold changeFillColor changeFont changeFontColor changeFontSize changeFontStyle growShrink changeLineColor spin transparency boldFlash blast boldReveal brushOnColor brushOnUnderline "
            + "colorBlend colorWave complementaryColor complementaryColor2 contrastingColor darken desaturate flashBulb flicker growWithColor lighten styleEmphasis teeter verticalGrow wave mediaPlay mediaPause mediaStop").Split(' ');

        static string EffectName(int id) { return id < EffectNames.Length ? EffectNames[id] : "path" + id; }

        // The names of commands whose labels are asked for.
        const string Controls = "TabHome TabInsert TabDrawInk TabDesign TabTransitions TabAnimations TabSlideShow TabReview TabView TabRecording TabSlideMaster TabDrawingToolsFormat TabPictureToolsFormat TabTableToolsDesign TabTableToolsLayout TabChartToolsDesignNew TabChartToolsFormatNew TabEquationToolsDesign TabAudioToolsFormat TabAudioToolsPlayback TabVideoToolsFormat TabVideoToolsPlayback TabSmartArtToolsDesign "
            + "GroupClipboard GroupSlides GroupFont GroupParagraph GroupDrawing GroupEditing GroupTables GroupInsertTables GroupImages GroupInsertIllustrations GroupInsertLinks GroupInsertComments GroupInsertText GroupInsertSymbols GroupInsertMedia GroupThemes GroupDesignVariants GroupSlideThemes GroupPageSetup GroupCustomize GroupTransitionPreview GroupTransitionToThisSlide GroupTransitionTiming GroupAnimationPreview GroupAnimation GroupAnimationCustom GroupAnimationTiming "
            + "GroupSlideShowStart GroupSlideShowSetup GroupMonitors GroupProofing GroupLanguage GroupComments GroupPresentationViews GroupMasterViews GroupViewShowHide GroupZoom GroupColorGrayscale GroupWindow GroupMacros GroupSlideMasterEditMaster GroupMasterLayout GroupMasterEditTheme GroupBackground GroupMasterClose GroupShapes GroupShapeStyles GroupWordArtStyles GroupArrange GroupSize GroupPictureTools GroupPictureStyles GroupPictureSize GroupTableStyleOptions GroupTableStyles GroupTableDrawBorders GroupTable GroupTableRowsColumns GroupTableMerge GroupTableCellSize GroupTableAlignment GroupTableSize "
            + "Undo Redo SlideShowFromBeginning SlideShowFromCurrent Paste PasteMenu PasteSpecialDialog PasteAsPicture PasteTextOnly PasteUsingDestinationTheme PasteDestinationTheme PasteSourceFormatting Cut Copy CopyMenu Duplicate FormatPainter SlideNew SlideNewGallery SlideLayoutGallery SlideReset SlideDuplicate SlideDelete SlidesReuseSlides SlidesFromOutline SectionMenu SectionAdd SectionRename SectionRemove SectionRemoveAll SectionCollapseAll SectionExpandAll "
            + "Font FontSize FontSizeIncrease FontSizeDecrease FontSizeIncreaseWord FontSizeDecreaseWord ClearFormatting Bold Italic Underline Strikethrough Shadow CharacterSpacingGallery FontDialog ChangeCaseGallery TextHighlightColorPicker FontColorPicker Superscript Subscript BulletsGallery NumberingGallery BulletsAndNumberingBulletsDialog BulletsAndNumberingNumberingDialog IndentDecrease IndentIncrease LineSpacingGallery LineSpacingMenu ParagraphDialog PowerPointParagraphDialog AlignLeft AlignCenter AlignRight AlignJustify ColumnsGallery TableColumnsGallery ColumnsDialog TextDirectionGallery TextAlignGallery TextAlignMenu AlignTop AlignMiddle AlignBottom TextAlignTop TextAlignMiddle TextAlignBottom SmartArtInsertConvertGallery ConvertToSmartArt "
            + "ShapesInsertGallery ShapesMoreShapes ObjectArrangeMenu ShapeQuickStylesHome ShapeStylesGallery ShapeFillColorPicker ShapeFillColorPickerClassic ShapeOutlineColorPicker ShapeEffectsMenu ShapeEffectsPresetGallery ShapeEffectsShadowGallery ShapeEffectsReflectionGallery ShapeEffectsGlowGallery ShapeEffectsSoftEdgesGallery ShapeEffectsBevelGallery ShapeEffects3DRotationGallery ShapeFillGradientGallery ShapeFillTextureGallery ShapeFillPatternGallery GradientGallery TextureGallery PictureFillInsert OutlineWeightGallery OutlineDashesGallery ArrowStyleGallery ArrowsMore ShapeChangeShapeGallery ObjectEditPoints ShapeRerouteConnectors ObjectFormatDialog FormatShape "
            + "FindDialog Find ReplaceDialog Replace ReplaceFonts SelectAll SelectMenu ObjectsSelect SelectionPane FilePrint FilePrintPreview FilePrintQuick FileSaveAsPdfOrXps FileNew FileOpen FileSave FileSaveAs FileClose FileExit FileProperties "
            + "ObjectBringForward ObjectSendBackward ObjectBringToFront ObjectSendToBack ObjectBringForwardMenu ObjectSendBackwardMenu ObjectsGroup ObjectsUngroup ObjectsRegroup ObjectsGroupMenu ObjectAlignMenu ObjectsAlignLeftSmart ObjectsAlignCenterHorizontalSmart ObjectsAlignRightSmart ObjectsAlignTopSmart ObjectsAlignMiddleVerticalSmart ObjectsAlignBottomSmart ObjectsAlignLeft ObjectsAlignCenterHorizontal ObjectsAlignRight ObjectsAlignTop ObjectsAlignMiddleVertical ObjectsAlignBottom AlignDistributeHorizontally AlignDistributeVertically AlignDistributeHorizontallyClassic AlignDistributeVerticallyClassic ObjectsAlignRelativeToContainerSmart ObjectsAlignSelectedSmart ObjectRotateGallery ObjectRotateRight90 ObjectRotateLeft90 ObjectFlipVertical ObjectFlipHorizontal ObjectRotationOptionsDialog ObjectSizeAndPositionDialog ShapeHeight ShapeWidth ObjectAltText AltTextPaneRibbon "
            + "TableInsertGallery TableInsertDialog TableInsert TableDraw TableInsertExcel PictureInsertFromFile PictureInsertFromFilePowerPoint ScreenshotInsertGallery PhotoAlbumInsert PhotoGalleryBrowse IllustrationsInsert Insert3DModel InsertIcons ChartInsert SmartArtInsert HyperlinkInsert LinksInsert ActionInsert ZoomInsert InsertNewComment ReviewNewComment TextBoxInsert TextBoxInsertMenu TextBoxInsertHorizontal TextBoxInsertVertical HeaderFooterInsert HeaderFooterInsertDialog WordArtInsertGallery DateAndTimeInsert SlideNumberInsert NumberInsert OleObjectctInsert OleObjectInsertMenu EquationInsertGallery EquationInsertNew SymbolInsert SymbolInsertGallery MovieFromFileInsert VideoInsert VideoInsertMenu SoundInsertMenu AudioInsert AudioInsertMenu SoundInsertFromFile ScreenRecording "
            + "ThemesGallery SlideThemesGallery ThemeBrowseForThemes ThemeSaveCurrent VariantsGallery ThemeColorsGallery ThemeFontsGallery ThemeEffectsGallery ThemeColorsCreateNew ThemeFontsCreateNew SlideBackgroundStylesGallery BackgroundStylesGallery SlideBackgroundFormatDialog BackgroundFormat SlideBackgroundHideGraphics BackgroundHideGraphics SlideBackgroundReset SlideSizeGallery PageSetupDialog SlideSizeDialog PageOrientationGallery DesignIdeas "
            + "TransitionPreview TransitionGallery TransitionsGallery TransitionStylesGallery SlideTransitionGallery TransitionEffectOptionsGallery TransitionSoundGallery TransitionDuration TransitionSpeed TransitionApplyToAll SlideTransitionApplyToAll TransitionAdvanceOnMouseClick SlideTransitionOnMouseClick TransitionAdvanceAfter SlideTransitionAutomaticallyAfter "
            + "AnimationPreview AnimationPreviewMenu AnimationAutoPreview AnimationGallery AnimationStylesGallery AnimationAddGallery AddAnimationGallery AnimationAddMenu AnimationEffectOptionsGallery AnimationCustom AnimationPane AnimationCustomPane AnimationPainter AnimationTriggerGallery AnimationTriggerMenu AnimationStart AnimationDuration AnimationDelay AnimationMoveEarlier AnimationMoveLater AnimationReorderEarlier AnimationReorderLater "
            + "SlideShowCustom SlideShowCustomMenu SlideShowPresentOnline SlideShowSetUpDialog SlideHide SlideHideSlide SlideShowRehearseTimings SlideShowRecordNarration SlideShowRecordNarrationMenu SlideShowPlayNarrations SlideShowUseRehearsedTimings SlideShowUseTimings SlideShowShowMediaControls SlideShowMediaControls SlideShowShowPresentationOnGallery SlideShowUsePresenterView SlideShowMonitor UsePresenterView SubtitleSettings SubtitlesAlwaysUse "
            + "Spelling SpellingAndGrammar Thesaurus Research AccessibilityChecker CheckAccessibility Translate TranslateMenu LanguageMenu SetLanguage ReviewShowComments ReviewShowMarkupMenu ReviewDeleteComment ReviewDeleteCommentsMenu ReviewDeleteAllMarkupOnSlide ReviewDeleteAllMarkupInPresentation ReviewPreviousComment ReviewPreviousCommentPowerPoint ReviewNextComment ReviewNextCommentPowerPoint ReviewCompare ReviewAcceptChange InkingStart "
            + "ViewNormalViewPowerPoint ViewOutlineView ViewSlideSorterView ViewNotesPageView ViewSlideShowReadingView ViewReadingView ViewSlideMasterView ViewHandoutMasterView ViewNotesMasterView ViewRulerPowerPoint ViewGridlinesPowerPoint GuidesShow ViewGuides ViewNotes ShowNotes GridSettings GridAndGuidesDialog ZoomDialog ZoomFitToWindow ZoomSliderFit ViewDirectlyInColor ViewDirectlyInGrayscale ViewDirectlyInPureBlackAndWhite WindowNew WindowsArrangeAll WindowsCascade WindowMoveSplit WindowsSwitch "
            + "MasterSlideInsert SlideMasterInsertSlideMaster SlideMasterInsertLayout SlideMasterDeleteSlide MasterDelete SlideMasterRename SlideMasterRenameSlide SlideMasterPreserve SlideMasterMasterLayout SlideMasterInsertPlaceholderMenu SlideMasterContentPlaceholderInsert SlideMasterContentPlaceholderInsertVertical SlideMasterTextPlaceholderInsert SlideMasterPicturePlaceholderInsert SlideMasterChartPlaceholderInsert SlideMasterTablePlaceholderInsert SlideMasterMediaPlaceholderInsert SlideMasterShowTitle SlideMasterShowFooters MasterViewClose "
            + "TextStylesGallery WordArtFormatGallery WordArtClear TextFillColorPicker TextOutlineColorPicker TextEffectsMenu TextEffectShadowGallery TextEffectReflectionGallery TextEffectGlowGallery TextEffectTransformGallery TextEffectsBevelGallery WordArtFormatDialog "
            + "PictureBackgroundRemoval PictureCorrectionsMenu PictureColorMenu PictureArtisticEffectsGallery PictureTransparencyGallery PicturesCompress PictureChange PictureChangeMenu PictureReset PictureResetAndSize PictureResetMenu PictureStylesGallery PictureBorderColorPicker PictureEffectsMenu PictureConvertToSmartArt PictureLayoutGallery PictureCrop PictureCropMenu PictureCropToShapeGallery PictureCropAspectRatioMenu PictureFillCrop PictureFitCrop PictureFormatDialog "
            + "TableStyleOptionsMenu TableStyleHeaderRow TableStyleTotalRow TableStyleBandedRows TableStyleFirstColumn TableStyleLastColumn TableStyleBandedColumns TableStylesGallery TableStyleClear TableShadingColorPicker ShadingColorPicker TableBordersMenu BordersMenu BordersNone BordersAll BorderOutside BordersOutside BorderInside BordersInside BorderTop BorderBottom BorderLeft BorderRight BorderInsideHorizontal BorderInsideVertical BorderDiagonalDown BorderDiagonalUp TableEffectsMenu TablePenStyleGallery TableBorderPenColorPicker TablePenColorPicker TableBorderPenWeightGallery TableEraser TableSelectMenu TableSelect TableViewGridlines TableDeleteRowsAndColumnsMenu TableDelete TableColumnsDelete TableRowsDelete TableRowsInsertAbove TableRowsInsertBelow TableRowsInsertAbovePowerPoint TableRowsInsertBelowPowerPoint TableColumnsInsertLeft TableColumnsInsertRight MergeCells TableCellsMerge SplitCells TableCellsSplit TableRowHeight TableColumnWidth TableRowsDistribute TableColumnsDistribute TableCellMarginsGallery CellMarginsGallery TableHeight TableWidth TableLockAspectRatio "
            + "ChartChangeType ChartTypeAllInsertDialog ChartEditData ChartEditDataSource ChartSwitchRowColumn ChartRefresh ChartSelectData ChartLayoutGallery ChartStylesGallery ChartElementsMenu ChartTitle ChartLegend ChartDataLabel EquationProfessional EquationLinearFormat EquationNormalText EquationStructuresFraction EquationSymbolsInsertGallery "
            + "MediaPlay MoviePlay SoundPlayPreview MediaVolumeMenu SlideShowVolume MediaStart SoundStart VideoStart MediaLoopUntilStopped SoundLoopUntilStopped VideoLoopUntilStopped SoundPlayAcrossSlides VideoFullScreen SoundHideDuringShow VideoHideWhileNotPlaying MediaRewindAfterPlaying VideoTrim AudioTrim MediaBookmarkAdd VideoPosterFrameMenu";

        static string Json(string s) { var sb = new StringBuilder(); Quote(sb, s ?? ""); return sb.ToString(); }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteLooks(dynamic app, string file, string target)
        {
            Directory.CreateDirectory(target);
            var notes = new List<string>();
            WriteLabels(app, target);
            WriteAnimations(app, file, target, notes);
            WriteTransitions(app, file, target, notes);
            WriteStyles(app, file, target, notes);
            // SmartArt is left out: without a window PowerPoint does not hand out its layouts. So are charts: a new one would start Excel.
            // What a new presentation is made of.
            dynamic fresh = app.Presentations.Add(0);
            try
            {
                fresh.Slides.AddSlide(1, fresh.SlideMaster.CustomLayouts.Item(1));
                fresh.SaveCopyAs(Path.Combine(target, "new.pptx"), 24);
            }
            finally { fresh.Saved = -1; fresh.Close(); }
            File.WriteAllText(Path.Combine(target, "looks.json"), "[\n" + string.Join(",\n", notes) + "\n]", new UTF8Encoding(false));
            Console.WriteLine("looks: " + notes.Count + " entries");
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        static void WriteLabels(dynamic app, string target)
        {
            dynamic bars = app.CommandBars;
            var known = new List<string>();
            var unknown = new List<string>();
            foreach (var id in Controls.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Distinct())
            {
                string label;
                try { label = bars.GetLabelMso(id); } catch (Exception) { unknown.Add(Json(id)); continue; }
                string tip = "", more = "";
                try { tip = bars.GetScreentipMso(id); } catch (Exception) { }
                try { more = bars.GetSupertipMso(id); } catch (Exception) { }
                known.Add(Json(id) + ":{\"label\":" + Json(label) + ",\"screentip\":" + Json(tip) + ",\"supertip\":" + Json(more) + "}");
            }
            int language = app.LanguageSettings.LanguageID(2);
            File.WriteAllText(Path.Combine(target, "ui-labels.json"), "{\"language\":" + language + ",\n\"labels\":{\n" + string.Join(",\n", known) + "\n},\n\"unknown\":[" + string.Join(",", unknown) + "]}", new UTF8Encoding(false));
            Console.WriteLine("labels: " + known.Count + " known, " + unknown.Count + " unknown");
        }

        // A copy of the first slide under a name, at the end.
        static dynamic Copy(dynamic deck, string name)
        {
            dynamic slide = deck.Slides.Item(1).Duplicate().Item(1);
            slide.MoveTo((int)deck.Slides.Count);
            slide.Name = name;
            return slide;
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteAnimations(dynamic app, string file, string target, List<string> notes)
        {
            dynamic deck = app.Presentations.Open(file, -1, 0, 0);
            try
            {
                var count = 0;
                for (var id = 1; id <= 150 && !_late; id++)
                    foreach (var exit in new[] { false, true })
                    {
                        var key = "anim." + EffectName(id) + (exit ? ".exit" : "");
                        dynamic slide = Copy(deck, key);
                        try
                        {
                            dynamic effect = slide.TimeLine.MainSequence.AddEffect(slide.Shapes.Item(1), id, 0, 1, -1);
                            // Emphasis and paths have no exit.
                            if (exit) { effect.Exit = -1; if ((int)effect.Exit == 0) { slide.Delete(); continue; } }
                            notes.Add("{\"slide\":" + Json(key) + ",\"kind\":\"animation\",\"effect\":" + Json(EffectName(id)) + ",\"id\":" + id + ",\"exit\":" + (exit ? "true" : "false") + ",\"duration\":" + N(effect.Timing.Duration) + "}");
                            count++;
                        }
                        catch (Exception e) { slide.Delete(); if (!exit) notes.Add("{\"kind\":\"animation\",\"effect\":" + Json(EffectName(id)) + ",\"id\":" + id + ",\"error\":" + Json(e.Message) + "}"); continue; }
                        if (id >= 86) continue;
                        // Which directions does it take? Each gets a slide.
                        for (var d = 1; d <= 45; d++)
                        {
                            dynamic turned = null;
                            try
                            {
                                turned = slide.TimeLine.MainSequence.Item(1);
                                turned.EffectParameters.Direction = d;
                                if ((int)turned.EffectParameters.Direction != d) continue;
                            }
                            catch (Exception) { continue; }
                            var name = key + ".dir" + d;
                            dynamic other = Copy(deck, name);
                            dynamic fx = other.TimeLine.MainSequence.AddEffect(other.Shapes.Item(1), id, 0, 1, -1);
                            if (exit) fx.Exit = -1;
                            fx.EffectParameters.Direction = d;
                            notes.Add("{\"slide\":" + Json(name) + ",\"kind\":\"direction\",\"effect\":" + Json(EffectName(id)) + ",\"id\":" + id + ",\"exit\":" + (exit ? "true" : "false") + ",\"direction\":" + d + ",\"duration\":" + N(fx.Timing.Duration) + "}");
                        }
                        // The tries left the last direction behind: put a fresh effect in place.
                        slide.TimeLine.MainSequence.Item(1).Delete();
                        dynamic again = slide.TimeLine.MainSequence.AddEffect(slide.Shapes.Item(1), id, 0, 1, -1);
                        if (exit) again.Exit = -1;
                    }

                // Starts, times, builds, triggers.
                Option((object)deck, notes, "start.click-with-after", (s, seq) => { seq.AddEffect(s.Shapes.Item(1), 10, 0, 1, -1); seq.AddEffect(s.Shapes.Item(2), 10, 0, 2, -1); seq.AddEffect(s.Shapes.Item(3), 10, 0, 3, -1); seq.AddEffect(s.Shapes.Item(2), 59, 0, 1, -1); });
                Option((object)deck, notes, "start.first-after", (s, seq) => { seq.AddEffect(s.Shapes.Item(1), 10, 0, 3, -1); seq.AddEffect(s.Shapes.Item(2), 2, 0, 3, -1); });
                Option((object)deck, notes, "start.first-with", (s, seq) => seq.AddEffect(s.Shapes.Item(1), 10, 0, 2, -1));
                Option((object)deck, notes, "time.duration2-delay1", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 2, 0, 1, -1); e.Timing.Duration = 2; e.Timing.TriggerDelayTime = 1; });
                Option((object)deck, notes, "time.repeat3-reverse", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 61, 0, 1, -1); e.Timing.RepeatCount = 3; e.Timing.AutoReverse = -1; });
                Option((object)deck, notes, "time.smooth-bounce", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 2, 0, 1, -1); e.Timing.Accelerate = 0.3; e.Timing.Decelerate = 0.3; });
                Option((object)deck, notes, "time.rewind", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 10, 0, 1, -1); e.Timing.RewindAtEnd = -1; });
                for (var level = 1; level <= 6; level++) { var l = level; Option((object)deck, notes, "text.level" + l, (s, seq) => seq.AddEffect(s.Shapes.Item(1), 10, l, 1, -1)); }
                Option((object)deck, notes, "text.paragraph-exit", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 22, 2, 1, -1); foreach (dynamic x in seq) x.Exit = -1; });
                for (var unit = 1; unit <= 2; unit++) { var u = unit; Option((object)deck, notes, u == 1 ? "text.by-letter" : "text.by-word", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 10, 0, 1, -1); seq.ConvertToTextUnitEffect(e, u); }); }
                Option((object)deck, notes, "after.hide", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 10, 0, 1, -1); seq.ConvertToAfterEffect(e, 2); });
                Option((object)deck, notes, "after.dim", (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 10, 0, 1, -1); seq.ConvertToAfterEffect(e, 1, 0x808080); });
                Option((object)deck, notes, "trigger.shape", (s, seq) => { dynamic e = s.TimeLine.InteractiveSequences.Add().AddEffect(s.Shapes.Item(1), 10, 0, 4, -1); e.Timing.TriggerShape = s.Shapes.Item(2); });
                foreach (var size in new[] { 25, 50, 150, 400 }) { var z = size; Option((object)deck, notes, "emph.size" + z, (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 59, 0, 1, -1); e.EffectParameters.Size = z; }); }
                foreach (var amount in new[] { 90, 180, 360, 720, -90 }) { var z = amount; Option((object)deck, notes, "emph.spin" + z, (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 61, 0, 1, -1); e.EffectParameters.Amount = z; }); }
                foreach (var part in new[] { 0.25, 0.5, 0.75, 1 }) { var z = part; Option((object)deck, notes, "emph.transparency" + (int)(z * 100), (s, seq) => { dynamic e = seq.AddEffect(s.Shapes.Item(1), 62, 0, 1, -1); e.EffectParameters.Amount = z; }); }
                deck.Slides.Item(1).Name = "base";
                deck.SaveCopyAs(Path.Combine(target, "animations.pptx"), 24);
                Console.WriteLine("animations: " + count + " effects, " + deck.Slides.Count + " slides");
            }
            finally { deck.Saved = -1; deck.Close(); }
        }

        static void Option(object of, List<string> notes, string name, Action<dynamic, dynamic> make)
        {
            dynamic slide = Copy(of, "option." + name);
            try { make(slide, slide.TimeLine.MainSequence); notes.Add("{\"slide\":" + Json("option." + name) + ",\"kind\":\"option\"}"); }
            catch (Exception e) { slide.Delete(); notes.Add("{\"kind\":\"option\",\"name\":" + Json(name) + ",\"error\":" + Json(e.Message) + "}"); }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteTransitions(dynamic app, string file, string target, List<string> notes)
        {
            dynamic deck = app.Presentations.Open(file, -1, 0, 0);
            try
            {
                dynamic test = Copy(deck, "test");
                var count = 0;
                for (var value = 257; value <= 4200 && !_late; value++)
                {
                    try { test.SlideShowTransition.EntryEffect = value; if ((int)test.SlideShowTransition.EntryEffect != value) continue; }
                    catch (Exception) { continue; }
                    dynamic slide = Copy(deck, "transition." + value);
                    slide.SlideShowTransition.EntryEffect = value;
                    notes.Add("{\"slide\":\"transition." + value + "\",\"kind\":\"transition\",\"value\":" + value + ",\"duration\":" + N(slide.SlideShowTransition.Duration) + ",\"speed\":" + (int)slide.SlideShowTransition.Speed + "}");
                    count++;
                }
                test.Delete();
                dynamic timed = Copy(deck, "transition.timed");
                timed.SlideShowTransition.EntryEffect = 3844;
                timed.SlideShowTransition.Duration = 1.25;
                timed.SlideShowTransition.AdvanceOnClick = 0;
                timed.SlideShowTransition.AdvanceOnTime = -1;
                timed.SlideShowTransition.AdvanceTime = 7;
                notes.Add("{\"slide\":\"transition.timed\",\"kind\":\"transition\",\"note\":\"3844 with 1.25 s, no click, after 7 s\"}");
                deck.SaveCopyAs(Path.Combine(target, "transitions.pptx"), 24);
                Console.WriteLine("transitions: " + count);
            }
            finally { deck.Saved = -1; deck.Close(); }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteStyles(dynamic app, string file, string target, List<string> notes)
        {
            dynamic deck = app.Presentations.Open(file, -1, 0, 0);
            try
            {
                foreach (var line in new[] { false, true })
                {
                    dynamic slide = Copy(deck, line ? "line-styles" : "shape-styles");
                    for (var style = 1; style <= 77; style++)
                    {
                        double x = 10 + (style - 1) % 11 * 85, y = 10 + (style - 1) / 11 * 70;
                        dynamic shape = line ? slide.Shapes.AddLine(x, y, x + 70, y + 40) : slide.Shapes.AddShape(1, x, y, 70, 40);
                        shape.Name = (line ? "line-style." : "shape-style.") + style;
                        try { shape.ShapeStyle = style; } catch (Exception) { shape.Delete(); notes.Add("{\"kind\":\"style\",\"line\":" + (line ? "true" : "false") + ",\"style\":" + style + ",\"error\":true}"); }
                    }
                }
                dynamic inserted = Copy(deck, "inserted");
                Insert((object)inserted, notes, "rectangle", s => s.AddShape(1, 20, 20, 100, 60));
                Insert((object)inserted, notes, "ellipse", s => s.AddShape(9, 140, 20, 100, 60));
                Insert((object)inserted, notes, "arc", s => s.AddShape(25, 260, 20, 100, 60));
                Insert((object)inserted, notes, "textbox", s => { dynamic t = s.AddTextbox(1, 380, 20, 100, 30); t.TextFrame2.TextRange.Text = "Text"; return t; });
                Insert((object)inserted, notes, "textbox-vertical", s => { dynamic t = s.AddTextbox(5, 500, 20, 40, 100); t.TextFrame2.TextRange.Text = "Text"; return t; });
                Insert((object)inserted, notes, "line", s => s.AddLine(20, 100, 120, 130));
                Insert((object)inserted, notes, "connector-straight", s => s.AddConnector(1, 140, 100, 240, 130));
                Insert((object)inserted, notes, "connector-elbow", s => s.AddConnector(2, 260, 100, 360, 130));
                Insert((object)inserted, notes, "connector-curve", s => s.AddConnector(3, 380, 100, 480, 130));
                Insert((object)inserted, notes, "table", s => s.AddTable(3, 3, 20, 150, 400, 90));
                for (var preset = 0; preset < 20; preset++) { var p = preset; Insert((object)inserted, notes, "wordart" + p, s => s.AddTextEffect(p, "WordArt", "", 24, 0, 0, 440 + p % 5 * 100, 150 + p / 5 * 40)); }
                deck.SaveCopyAs(Path.Combine(target, "styles.pptx"), 24);
                Console.WriteLine("styles: done");
            }
            finally { deck.Saved = -1; deck.Close(); }
        }

        static void Insert(object on, List<string> notes, string name, Func<dynamic, dynamic> make)
        {
            try { dynamic slide = on; dynamic shape = make(slide.Shapes); shape.Name = name; notes.Add("{\"kind\":\"inserted\",\"name\":" + Json(name) + "}"); }
            catch (Exception e) { notes.Add("{\"kind\":\"inserted\",\"name\":" + Json(name) + ",\"error\":" + Json(e.Message) + "}"); }
        }
    }
}
